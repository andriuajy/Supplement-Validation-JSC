#!/usr/bin/env python3
"""
tahap4_uji_semantik.py - Semantic tests, event clustering and screened risk instances (Sections 2.5-2.6)
=============================================================================================
Adapts the ontology-based concept similarity of Han (2021) (distance + hierarchy + overlap) to test
the candidate records before screening.

Commands:
  uji         Automatic semantic tests, suggested decisions and event clusters, with a screening template
  kappa       Agreement between screeners (Cohen's kappa for 2 screeners, Fleiss' kappa for >= 3)
  finalisasi  Apply the screening decisions and corrections -> screened risk instances (o1_validated.csv)

Tests per candidate (columns U1-U7 of uji_semantik.csv):
  U1 Domain-range conformity of the relations   (domain and range of the object properties, Table 1)
  U2 Completeness of the Source -> Event -> Impact structure
  U3 Strength of the relation evidence           (causal > co-occurrence > across sentences)
  U4 Context                                     (actors, locations, dates and where they were found)
  U5 Semantic coherence of the event concepts    (Han 2021 similarity between the event concepts of a candidate)
  U6 Cross-source support                        (case similarity >= threshold and matching context, from
                                                  other documents, weighted by source category)
  U7 Text quality of the source                  (OCR confidence)
  + competing claims (resident vs agency vs CSO claim) and suggested impact status
    (Potential -> Observed_Corroborated)

The decisions computed here are SUGGESTIONS only. The final decision (Pass / Conditional Pass / Rework)
is made by the screeners (Section 2.6).

Usage:
  python tahap4_uji_semantik.py uji
  python tahap4_uji_semantik.py kappa --lembar output/tahap4/lembar_pakar_A.xlsx output/tahap4/lembar_pakar_B.xlsx
  python tahap4_uji_semantik.py finalisasi --lembar output/tahap4/lembar_KONSENSUS.xlsx
"""
import argparse
import itertools
import re
import sys
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

import pandas as pd

from sim_ontologi import Ontologi, kasus_dari_baris, parse_konsep
from tahap3_ekstraksi_kandidat import VERBA_LAPOR, pecah_kalimat

BASE = Path(__file__).resolve().parent
IN_DEFAULT = BASE / "output" / "tahap3" / "kandidat_risiko.csv"
OUT_DEFAULT = BASE / "output" / "tahap4"

# ----------------------------------------------------------------------------- parameters
AMBANG_SIM_KASUS = 0.75       # minimum case similarity for two candidates to be treated as the same risk instance
JENDELA_HARI = 45             # maximum date difference for two candidates to be treated as the same occurrence
AMBANG_KOHERENSI = 0.60       # minimum similarity between the event concepts of one candidate; below it -> suggest splitting
OCR_RENDAH = 60
BOBOT_SKOR = {"U2": 0.25, "U3": 0.20, "U4": 0.15, "U5": 0.10, "U6": 0.30}
AMBANG_PASS, AMBANG_COND = 0.70, 0.45
NILAI_BUKTI = {"kausal": 1.0, "kookurensi": 0.6, "lintas_kalimat": 0.4}
KEPUTUSAN_SAH = ("Valid", "Valid_dengan_Revisi", "Tidak_Valid")
RX_REL = re.compile(r"(\w+)\((\w+)->(\w+)\)\[(\w+)\]")


# ----------------------------------------------------------------------------- tests per candidate
def u1_domain_range(o, r):
    """Every relation must satisfy the ontology domain and range, and every concept must be defined."""
    salah = []
    for col in ("Risk_Source_Konsep", "Risk_Event_Konsep", "Risk_Impact_Konsep", "Aktor_Konsep", "Respons_Konsep"):
        for c in parse_konsep(r.get(col)):
            if c not in o.kelas:
                salah.append(f"{c} tidak ada di ontologi")
    harap = {"Risk_Source_Konsep": "Sumber_Risiko", "Risk_Event_Konsep": "Peristiwa_Risiko",
             "Risk_Impact_Konsep": "Dampak_Risiko", "Aktor_Konsep": "Aktor", "Respons_Konsep": "Respons_Mitigasi"}
    for col, cab in harap.items():
        for c in parse_konsep(r.get(col)):
            if c in o.kelas and not o.adalah_turunan(c, cab):
                salah.append(f"{c} di kolom {col} bukan turunan {cab}")
    for m in RX_REL.finditer(str(r.get("Relasi", ""))):
        rel, a, b, _j = m.groups()
        d = o.relasi.get(rel)
        if not d:
            salah.append(f"relasi {rel} tidak didefinisikan")
        elif a in o.kelas and b in o.kelas and not (o.adalah_turunan(a, d["domain"]) and o.adalah_turunan(b, d["range"])):
            salah.append(f"{rel}({a}->{b}) melanggar domain {d['domain']} / range {d['range']}")
    return (len(salah) == 0), "; ".join(salah)


def u2_kelengkapan(r):
    ada = [bool(parse_konsep(r.get(c))) for c in ("Risk_Source_Konsep", "Risk_Event_Konsep", "Risk_Impact_Konsep")]
    return sum(ada) / 3, ",".join(n for n, a in zip(("Source", "Event", "Impact"), ada) if not a)


def u3_bukti_relasi(r):
    jenis = [m.group(4) for m in RX_REL.finditer(str(r.get("Relasi", "")))]
    if not jenis:
        return 0.0, "tanpa relasi"
    return max(NILAI_BUKTI.get(j, 0) for j in jenis), Counter(jenis).most_common(1)[0][0]


def u4_konteks(r):
    s = 0.0
    s += 1 / 3 if str(r.get("Aktor_Konsep", "")).strip() else 0
    s += (1 / 3 if r.get("Lokasi_Sumber") == "kalimat" else 1 / 6) if str(r.get("Lokasi", "")).strip() else 0
    ws = r.get("Waktu_Sumber", "")
    s += {"kalimat": 1 / 3, "kalimat_tetangga": 0.25, "tanggal_dokumen": 1 / 6}.get(ws, 0) if str(r.get("Waktu", "")).strip() else 0
    return round(s, 3)


def u5_koherensi(o, r):
    ev = parse_konsep(r.get("Risk_Event_Konsep"))
    if len(ev) < 2:
        return 1.0, ""
    m = min(o.sim(a, b) for a, b in itertools.combinations(ev, 2))
    return round(m, 3), ("Event beragam (Sim<%.2f): pertimbangkan dipecah" % AMBANG_KOHERENSI) if m < AMBANG_KOHERENSI else ""


def u7_ocr(r):
    try:
        v = float(r.get("OCR_Conf"))
        return v >= OCR_RENDAH, v
    except (TypeError, ValueError):
        return True, None            # digital text


# ----------------------------------------------------------------------------- cross-source support
def parse_tgl(s):
    s = str(s or "").split(";")[0].strip()
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def token_lokasi(s):
    stop = {"desa", "dusun", "kelurahan", "kecamatan", "kabupaten", "kab", "kota", "provinsi"}
    return {w for w in re.findall(r"[a-z]+", str(s).lower()) if w not in stop and len(w) > 2}


BOBOT_KONTEKS = {"cocok_lokasi_waktu": 1.0, "cocok_lokasi": 0.8, "cocok_waktu": 0.6, "tidak_diketahui": 0.4}


def konteks_dari(la, lb, ta, tb):
    """Compare the context of two candidates from their location tokens (la, lb) and dates (ta, tb). Locations match
    when their tokens overlap; dates match when they differ by <= JENDELA_HARI days. A dimension that clearly DIFFERS
    (with no other dimension matching) -> 'beda' (different; not support). Returns one of the keys of BOBOT_KONTEKS
    or 'beda'."""
    lok = bool(la & lb) if (la and lb) else None
    wkt = (abs((ta - tb).days) <= JENDELA_HARI) if (ta and tb) else None
    if lok is False or wkt is False:
        if lok and wkt is False:
            return "beda"            # same location but distant dates: a different occurrence
        if wkt and lok is False:
            return "beda"
        if not lok and not wkt:
            return "beda"
    if lok and wkt:
        return "cocok_lokasi_waktu"
    if lok:
        return "cocok_lokasi"
    if wkt:
        return "cocok_waktu"
    return "tidak_diketahui"


def kategori_sumber(r):
    """Source category: media, primer_institusional (primary institutional record), putusan (court judgment),
    laporan_cso (civil-society report) or lainnya (other)."""
    corp, ef, st = str(r.get("Corpus_ID", "")).lower(), str(r.get("Evidence_Function", "")).lower(), str(r.get("Source_Type", ""))
    if st == "Primer":
        return "primer_institusional"
    if "putusan" in corp or ef.startswith("legal evidence"):
        return "putusan"
    if re.search(r"\bberita\b(?!\s+acara)", corp):
        return "media"
    if "laporan" in corp:
        return "laporan_cso"
    return "lainnya"


MAKS_PENDUKUNG_DISIMPAN = 10      # best supporting item per candidate, written to the CSV and the screening sheet
MAKS_HITUNG_EVIDENCE = 500        # supporting documents are counted up to this limit (written as '500+')


def iter_pasangan(rows):
    """Blocking without holding all pairs in memory (generator; each pair is produced exactly once).
    A pair is produced when (a) both are dated and differ by <= JENDELA_HARI days, (b) they share a location token
    and at least one is undated, or (c) neither location nor date can be compared.
    Pairs outside the blocks always have context 'beda', so the result equals comparing all pairs."""
    from bisect import bisect_right
    n = len(rows)
    lok = [token_lokasi(r["Lokasi"]) for r in rows]
    tg = [parse_tgl(r["Waktu"]) for r in rows]
    # (a) date window
    urut = sorted((t.toordinal(), i) for i, t in enumerate(tg) if t)
    kunci = [u[0] for u in urut]
    for p, (d, i) in enumerate(urut):
        q = bisect_right(kunci, d + JENDELA_HARI)
        for _d2, j in urut[p + 1:q]:
            yield (i, j) if i < j else (j, i)
    # (b) same location, at least one undated
    idx = defaultdict(list)
    for i, ts in enumerate(lok):
        for t in ts:
            idx[t].append(i)
    for i in range(n):
        if tg[i] or not lok[i]:
            continue
        tetangga = set()
        for t in lok[i]:
            tetangga.update(idx[t])
        for j in tetangga:
            if j == i or (not tg[j] and j < i):
                continue                                   # pairs in which both are undated: produce once
            yield (i, j) if i < j else (j, i)
    # (c) context cannot be compared
    L = [i for i in range(n) if lok[i] and not tg[i]]
    D = [i for i in range(n) if tg[i] and not lok[i]]
    N = [i for i in range(n) if not lok[i] and not tg[i]]
    LD = [i for i in range(n) if lok[i] and tg[i]]
    for xs, ys in ((L, D), (L, N), (D, N), (LD, N)):
        for i in xs:
            for j in ys:
                yield (i, j) if i < j else (j, i)
    for a, b in itertools.combinations(N, 2):
        yield (a, b)


def tanda_kasus(k):
    return tuple(tuple(sorted(k.get(a, []))) for a in ("Sumber_Risiko", "Peristiwa_Risiko", "Dampak_Risiko", "Aktor"))


def dukungan_lintas_sumber(o, df, laporan_setiap=2_000_000):
    """Compute cross-source support in a streaming pass (memory-efficient for a large corpus).
    Returns (aggregate per candidate, DataFrame of the best pair per candidate)."""
    import heapq
    rows = df.to_dict("records")
    n = len(rows)
    kasus = [kasus_dari_baris(r) for r in rows]
    tanda = [tanda_kasus(k) for k in kasus]
    lok = [token_lokasi(r["Lokasi"]) for r in rows]
    tg = [parse_tgl(r["Waktu"]) for r in rows]
    cache = {}
    kat = [kategori_sumber(r) for r in rows]
    ag = [{"kat_w": {}, "ev_semua": set(), "ev_penuh": False, "primer": False, "klaim": set(), "observed_dukung": False,
           "top": []} for _ in range(n)]
    potensial = [("Potential" in r["Impact_Status"]) for r in rows]
    observed = [("Observed" in r["Impact_Status"]) for r in rows]
    dampak = [set(parse_konsep(r["Risk_Impact_Konsep"])) for r in rows]

    def catat(a, b, s, k, rinci):
        g = ag[a]
        rb = rows[b]
        w = BOBOT_KONTEKS.get(k, 0)
        ev = rb["Evidence_ID"]
        if not g["ev_penuh"]:
            g["ev_semua"].add(ev)
            if len(g["ev_semua"]) >= MAKS_HITUNG_EVIDENCE:
                g["ev_penuh"] = True
        if w > g["kat_w"].get(kat[b], -1):
            g["kat_w"][kat[b]] = w                           # best context weight per source CATEGORY
        if rb["Source_Type"] == "Primer":
            g["primer"] = True
        g["klaim"].add(rb["Claim_Type"])
        if potensial[a] and observed[b] and (dampak[a] & dampak[b]):
            g["observed_dukung"] = True
        item = (s, rb["Candidate_ID"], ev, rb["Source_Type"], k, rb["Claim_Type"], rinci)
        if len(g["top"]) < MAKS_PENDUKUNG_DISIMPAN:
            heapq.heappush(g["top"], item)
        elif s > g["top"][0][0]:
            heapq.heapreplace(g["top"], item)

    diperiksa = 0
    for ia, ib in iter_pasangan(rows):
        diperiksa += 1
        if diperiksa % laporan_setiap == 0:
            print(f"  ... {diperiksa:,} pairs checked")
        a, b = rows[ia], rows[ib]
        if a["Evidence_ID"] == b["Evidence_ID"]:
            continue
        k = konteks_dari(lok[ia], lok[ib], tg[ia], tg[ib])
        if k == "beda":
            continue
        kunci = (tanda[ia], tanda[ib])
        hasil = cache.get(kunci)
        if hasil is None:
            hasil = o.sim_kasus(kasus[ia], kasus[ib])
            cache[kunci] = hasil
        s, rinci = hasil
        if s < AMBANG_SIM_KASUS:
            continue
        catat(ia, ib, s, k, rinci)
        catat(ib, ia, s, k, rinci)
    print(f"  pairs checked: {diperiksa:,} | unique concept combinations cached: {len(cache):,}")
    pas = []
    for ia, g in enumerate(ag):
        for s, cid_b, ev_b, st_b, k, cl_b, rinci in sorted(g["top"], reverse=True):
            pas.append({"Kandidat_A": rows[ia]["Candidate_ID"], "Kandidat_B": cid_b, "Evidence_A": rows[ia]["Evidence_ID"],
                        "Evidence_B": ev_b, "Source_Type_B": st_b, "Sim_Kasus": round(s, 4), "Konteks": k,
                        **{f"Sim_{k_}": v for k_, v in rinci.items()}, "Claim_A": rows[ia]["Claim_Type"], "Claim_B": cl_b})
    return ag, pd.DataFrame(pas)


def klaim_tandingan_konteks(o, r):
    """Find sentences near a candidate that hold a statement by an actor of another claim type
    (e.g. candidate = resident claim, adjacent sentence = statement by BBWS). A flag for the screeners only."""
    kal, ktx = str(r.get("Kalimat", "")), str(r.get("Konteks_Luas") or r.get("Konteks", ""))
    sisa = ktx.replace(kal, " ")
    out = []
    for sk in pecah_kalimat(sisa):
        t = sk[2]
        if not VERBA_LAPOR.search(t):
            continue
        for cid, _s, _e, teks in o.cari_konsep(t, cabang="Aktor"):
            jenis = o.kelas[cid].get("klaim")
            if jenis and jenis != r.get("Claim_Type"):
                out.append(f"[{jenis}:{teks}] {t[:160]}")
                break
    return " || ".join(out)


# ----------------------------------------------------------------------------- command: uji
def cmd_uji(args):
    o = Ontologi(args.ontologi)
    df = pd.read_csv(args.kandidat, dtype=str, encoding="utf-8-sig").fillna("")
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    print(f"Candidates tested: {len(df)} | ontology {o.meta.get('versi')} | case-similarity threshold {AMBANG_SIM_KASUS}")

    ag, pas = dukungan_lintas_sumber(o, df)
    pas.to_csv(out / "dukungan_lintas_sumber.csv", index=False, encoding="utf-8-sig")

    hasil = []
    for i, (_, r) in enumerate(df.iterrows()):
        u1, u1_ket = u1_domain_range(o, r)
        u2, kurang = u2_kelengkapan(r)
        u3, u3_jenis = u3_bukti_relasi(r)
        u4 = u4_konteks(r)
        u5, u5_ket = u5_koherensi(o, r)
        u7, ocr = u7_ocr(r)
        g = ag[i]
        ada_pendukung = bool(g["ev_semua"])
        n_ev = len(g["ev_semua"])
        primer = g["primer"]
        # U6 triangulation: support from ANOTHER source category counts 0.5 per category; from the same category (e.g. media
        # citing media) only 0.25 - the volume of reporting is not independent corroboration
        kat_sendiri = kategori_sumber(r)
        w_lain = sum(w for k_, w in g["kat_w"].items() if k_ != kat_sendiri)
        w_sama = g["kat_w"].get(kat_sendiri, 0)
        u6 = min(1.0, 0.5 * w_lain + 0.25 * w_sama) if ada_pendukung else 0.0
        tandingan = klaim_tandingan_konteks(o, r)
        klaim_beda = sorted({c for c in g["klaim"]
                             if c in ("Resident_Claim", "Agency_Claim", "CSO_Claim") and r["Claim_Type"] in ("Resident_Claim", "Agency_Claim", "CSO_Claim")
                             and c != r["Claim_Type"]})
        imp_status = r["Impact_Status"]
        if "Potential" in imp_status and g["observed_dukung"]:
            imp_status = imp_status.replace("Potential", "Observed_Corroborated")
        top = sorted(g["top"], reverse=True)
        skor = (BOBOT_SKOR["U2"] * u2 + BOBOT_SKOR["U3"] * u3 + BOBOT_SKOR["U4"] * u4 + BOBOT_SKOR["U5"] * u5 + BOBOT_SKOR["U6"] * u6)
        if not u7:
            skor *= 0.8
        alasan = []
        if not u1:
            g1 = "Rework"
            alasan.append("U1 gagal: " + u1_ket)
        elif skor >= AMBANG_PASS and any(k_ != kat_sendiri for k_ in g["kat_w"]):
            g1 = "Pass"
        elif skor >= AMBANG_COND:
            g1 = "Conditional Pass"
        else:
            g1 = "Rework"
        if kurang: alasan.append(f"elemen kosong: {kurang}")
        if not ada_pendukung: alasan.append("belum ada dukungan lintas sumber")
        elif not any(k_ != kat_sendiri for k_ in g["kat_w"]): alasan.append("hanya didukung sumber sejenis")
        if u5_ket: alasan.append(u5_ket)
        if not u7: alasan.append(f"OCR rendah ({ocr})")
        if klaim_beda: alasan.append("ada klaim berbeda: " + ",".join(klaim_beda))
        if tandingan: alasan.append("ada klaim tandingan di kalimat sekitar")
        if "Potential" in imp_status: alasan.append("dampak masih Potential")
        hasil.append({**r.to_dict(),
                      "U1_Domain_Range_OK": u1, "U1_Catatan": u1_ket, "U2_Kelengkapan": round(u2, 3),
                      "U3_Bukti_Relasi": u3, "U3_Jenis_Dominan": u3_jenis, "U4_Konteks": u4, "U5_Koherensi": u5,
                      "U6_Dukungan_Lintas_Sumber": round(u6, 3),
                      "Jumlah_Evidence_Pendukung": (f"{MAKS_HITUNG_EVIDENCE}+" if g["ev_penuh"] else n_ev),
                      "Didukung_Primer": primer, "Kategori_Sumber": kat_sendiri,
                      "Kategori_Pendukung": ";".join(sorted(g["kat_w"])), "Kandidat_Pendukung": ";".join(t[1] for t in top),
                      "Evidence_Pendukung": ";".join(dict.fromkeys(t[2] for t in top)), "Klaim_Berbeda": ";".join(klaim_beda), "Klaim_Tandingan_Konteks": tandingan,
                      "U7_OCR_OK": u7, "Impact_Status_Usulan": imp_status,
                      "Skor_Uji_Semantik": round(skor, 3), "G1_Usulan": g1, "Alasan_Usulan": " | ".join(alasan)})
    res = pd.DataFrame(hasil)
    res.to_csv(out / "uji_semantik.csv", index=False, encoding="utf-8-sig")
    kl, anggota = bentuk_klaster(o, res)
    kl.to_csv(out / "klaster.csv", index=False, encoding="utf-8-sig")
    anggota.to_csv(out / "klaster_anggota.csv", index=False, encoding="utf-8-sig")
    from tahap4_validasi_pakar import _siapkan_klaster, buat_workbook
    buat_workbook(o, _siapkan_klaster(out / "klaster.csv", 1), out / "lembar_validasi_pakar_TEMPLATE.xlsx")
    n_sampel = buat_sampel_akurasi(res, anggota, out / "lembar_sampel_akurasi_TEMPLATE.xlsx")

    ring = [f"Kandidat diuji          : {len(res)}",
            f"Relasi dukungan tersimpan: {len(pas)} (maks {MAKS_PENDUKUNG_DISIMPAN} pendukung terbaik per kandidat; Sim kasus >= {AMBANG_SIM_KASUS})",
            f"U1 domain-range gagal   : {(~res['U1_Domain_Range_OK']).sum()}",
            f"Kandidat berpendukung   : {(res['Evidence_Pendukung'] != '').sum()}",
            f"Dikuatkan evidence primer: {res['Didukung_Primer'].sum()}",
            f"Ada klaim berbeda       : {(res['Klaim_Berbeda'] != '').sum()}",
            "", "G1 usulan (keputusan akhir oleh pakar):"]
    ring += [f"  {k:<18} {v}" for k, v in res["G1_Usulan"].value_counts().items()]
    ring += ["", f"KLASTER PERISTIWA (unit validasi pakar): {len(kl)} klaster dari {len(res)} kandidat",
             f"  >= 2 jenis sumber (triangulasi): {(kl['Jumlah_Jenis_Sumber'] >= 2).sum()}",
             f"  klaim bertentangan            : {(kl['Klaim_Bertentangan'] == 'Ya').sum()}",
             f"  klaster 1 kandidat saja       : {(kl['Jumlah_Kandidat'] == 1).sum()}"]
    ring += [f"  G1 klaster {k:<18} {v}" for k, v in kl["G1_Usulan_Klaster"].value_counts().items()]
    ring += ["", "Klaster terbesar:"]
    ring += [f"  {r.Klaster_ID} {r.Label_Peristiwa[:34]:<34} {r.Periode_Awal}..{r.Periode_Akhir} "
             f"{r.Jumlah_Dokumen} dok, {r.Jumlah_Jenis_Sumber} jenis sumber" for r in kl.head(8).itertuples()]
    ring += ["", "Rata-rata skor per komponen:"]
    ring += [f"  {c:<28} {res[c].astype(float).mean():.3f}" for c in
             ("U2_Kelengkapan", "U3_Bukti_Relasi", "U4_Konteks", "U5_Koherensi", "U6_Dukungan_Lintas_Sumber", "Skor_Uji_Semantik")]
    txt = "\n".join(ring)
    (out / "ringkasan_tahap4.txt").write_text(txt, encoding="utf-8")
    print(txt)
    print(f"\nResults: {out}")
    print(f"  -> lembar_validasi_pakar_TEMPLATE.xlsx : {len(kl)} clusters (template). Create one workbook per screener: "
          f"python tahap4_validasi_pakar.py buat --pakar P1 P2 -> 'rekap' -> 'finalisasi'")
    print(f"  -> lembar_sampel_akurasi_TEMPLATE.xlsx : {n_sampel} sample sentences for extraction precision -> 'akurasi'")


# ----------------------------------------------------------------------------- event clusters
JEDA_HARI_KLASTER = 3          # consecutive candidates more than 3 days apart -> new cluster
RENTANG_MAKS_KLASTER = 14      # a cluster spans at most 14 days
UKURAN_SAMPEL_AKURASI = 300


def _konsep_lintas_dokumen(sub, kol, min_dok=2):
    """Concepts found in >= min_dok different documents (reduces single-sentence noise). Returns 'A(5);B(3)'."""
    dok = defaultdict(set)
    for v, ev in zip(sub[kol], sub["Evidence_ID"]):
        for c in parse_konsep(v):
            dok[c].add(ev)
    pilih = sorted(((c, len(d)) for c, d in dok.items() if len(d) >= min_dok), key=lambda t: -t[1])
    if not pilih and dok:
        pilih = sorted(((c, len(d)) for c, d in dok.items()), key=lambda t: -t[1])[:1]
    return pilih


def bentuk_klaster(o, res):
    """Group candidates into event clusters: same main event type + close dates
    (gap <= JEDA_HARI_KLASTER, span <= RENTANG_MAKS_KLASTER) + overlapping locations. Undated candidates
    are grouped by (event, location)."""
    df = res.copy()
    df["_ev"] = [parse_konsep(v)[0] if parse_konsep(v) else "" for v in df["Risk_Event_Konsep"]]
    df["_tg"] = [parse_tgl(v) for v in df["Waktu"]]
    df["_lok"] = [token_lokasi(v) for v in df["Lokasi"]]
    label = [""] * len(df)
    nomor = [0]

    def baru():
        nomor[0] += 1
        return nomor[0]

    def pecah_lokasi(idx):
        """Components by overlapping location tokens; candidates without a location join the largest component."""
        par = {i: i for i in idx}

        def f(x):
            while par[x] != x:
                par[x] = par[par[x]]
                x = par[x]
            return x
        tok = defaultdict(list)
        for i in idx:
            for t in df.at[i, "_lok"]:
                tok[t].append(i)
        for anggota in tok.values():
            for j in anggota[1:]:
                par[f(j)] = f(anggota[0])
        komp = defaultdict(list)
        for i in idx:
            if df.at[i, "_lok"]:
                komp[f(i)].append(i)
        tanpa = [i for i in idx if not df.at[i, "_lok"]]
        if not komp:
            return [tanpa]
        grup = sorted(komp.values(), key=len, reverse=True)
        grup[0] = grup[0] + tanpa
        return grup

    for ev, g in df.groupby("_ev", sort=True):
        ber = sorted((i for i in g.index if df.at[i, "_tg"]), key=lambda i: df.at[i, "_tg"])
        potong, cur = [], []
        for i in ber:
            if cur and ((df.at[i, "_tg"] - df.at[cur[-1], "_tg"]).days > JEDA_HARI_KLASTER
                        or (df.at[i, "_tg"] - df.at[cur[0], "_tg"]).days > RENTANG_MAKS_KLASTER):
                potong.append(cur)
                cur = []
            cur.append(i)
        if cur:
            potong.append(cur)
        for blok in potong:
            for komp in pecah_lokasi(blok):
                k = baru()
                for i in komp:
                    label[df.index.get_loc(i)] = k
        tanpa = [i for i in g.index if not df.at[i, "_tg"]]
        if tanpa:
            for komp in pecah_lokasi(tanpa):
                k = baru()
                for i in komp:
                    label[df.index.get_loc(i)] = k
    df["_k"] = label

    rows, anggota = [], []
    for k, sub in df.groupby("_k"):
        tg = [t for t in sub["_tg"] if t]
        kat = Counter(sub["Kategori_Sumber"])
        n_kat = len(kat)
        n_dok = sub["Evidence_ID"].nunique()
        src = _konsep_lintas_dokumen(sub, "Risk_Source_Konsep")
        imp = _konsep_lintas_dokumen(sub, "Risk_Impact_Konsep")
        akt = _konsep_lintas_dokumen(sub, "Aktor_Konsep")
        rsp = _konsep_lintas_dokumen(sub, "Respons_Konsep")
        klaim = Counter(c for c in sub["Claim_Type"] if c)
        jenis_klaim = {c for c in klaim if c in ("Resident_Claim", "Agency_Claim", "CSO_Claim")}
        tandingan = [t for t in sub["Klaim_Tandingan_Konteks"] if str(t).strip()]
        # representative sentence: highest score from each source category (primary records and judgments first)
        urut_kat = {"primer_institusional": 0, "putusan": 1, "laporan_cso": 2, "media": 3, "lainnya": 4}
        wakil = []
        for kt in sorted(kat, key=lambda x: urut_kat.get(x, 9)):
            r = sub[sub["Kategori_Sumber"] == kt].sort_values("Skor_Uji_Semantik", ascending=False).iloc[0]
            wakil.append(f"[{kt} | {r['Evidence_ID']}] {r['Kalimat']}")
        u6k = min(1.0, 0.5 * (n_kat - 1) + (0.25 if n_dok >= 2 else 0))
        lengkap = (1 + bool(src) + bool(imp)) / 3
        if n_kat >= 2 and lengkap >= 2 / 3:
            g1 = "Pass"
        elif n_kat >= 2 or n_dok >= 3:
            g1 = "Conditional Pass"
        else:
            g1 = "Rework"
        ev = sub["_ev"].iloc[0]
        kid = f"KL-{len(rows) + 1:05d}"
        fmt = lambda lst: ";".join(f"{c}({n})" for c, n in lst)
        rows.append({
            "Klaster_ID": kid, "Risk_Event_Konsep": ev, "Label_Peristiwa": o.label(ev),
            "Periode_Awal": min(tg).isoformat() if tg else "", "Periode_Akhir": max(tg).isoformat() if tg else "",
            "Lokasi": ";".join(t for t, _n in Counter(t for s_ in sub["_lok"] for t in s_).most_common(3)),
            "Jumlah_Kandidat": len(sub), "Jumlah_Dokumen": n_dok, "Jumlah_Jenis_Sumber": n_kat,
            "Jenis_Sumber": ";".join(f"{a}({b})" for a, b in kat.most_common()),
            "Risk_Source_Konsep": fmt(src), "Risk_Impact_Konsep": fmt(imp), "Aktor_Konsep": fmt(akt), "Respons_Konsep": fmt(rsp),
            "Impact_Status": ";".join(sorted({s_ for v in sub["Impact_Status_Usulan"] for s_ in parse_konsep(v)})),
            "Klaim": ";".join(f"{a}({b})" for a, b in klaim.most_common()),
            "Klaim_Bertentangan": "Ya" if (len(jenis_klaim) > 1 or tandingan) else "Tidak",
            "Contoh_Klaim_Tandingan": " || ".join(tandingan[:2]),
            "Kalimat_Perwakilan": "\n".join(wakil[:4]),
            "U6_Triangulasi_Klaster": round(u6k, 2), "Kelengkapan_Klaster": round(lengkap, 2), "G1_Usulan_Klaster": g1,
        })
        for _, r in sub.iterrows():
            anggota.append({"Klaster_ID": kid, "Candidate_ID": r["Candidate_ID"], "Evidence_ID": r["Evidence_ID"],
                            "Segment_ID": r["Segment_ID"], "Kategori_Sumber": r["Kategori_Sumber"]})
    kl = pd.DataFrame(rows).sort_values(["Jumlah_Dokumen", "Jumlah_Kandidat"], ascending=False)
    return kl, pd.DataFrame(anggota)


def buat_sampel_akurasi(res, anggota, path, n=UKURAN_SAMPEL_AKURASI, seed=42):
    """Stratified random sample (by event type) for measuring sentence-level extraction precision."""
    df = res.merge(anggota[["Candidate_ID", "Klaster_ID"]], on="Candidate_ID", how="left")
    df["_ev"] = [parse_konsep(v)[0] if parse_konsep(v) else "" for v in df["Risk_Event_Konsep"]]
    bag = []
    for ev, g in df.groupby("_ev"):
        k = max(5, round(n * len(g) / len(df)))
        bag.append(g.sample(min(k, len(g)), random_state=seed))
    sp = pd.concat(bag)
    sp = sp[["Candidate_ID", "Klaster_ID", "Corpus_ID", "Kalimat", "Konteks", "Risk_Event_Konsep", "Risk_Source_Konsep",
             "Risk_Impact_Konsep", "Claim_Type", "G1_Usulan"]].copy()
    sp["Peristiwa_Benar"] = ""
    sp["Source_Benar"] = ""
    sp["Impact_Benar"] = ""
    sp["Catatan"] = ""
    pet = pd.DataFrame({"Petunjuk": [
        "Isi Peristiwa_Benar / Source_Benar / Impact_Benar dengan Ya atau Tidak (kosongkan Source/Impact bila sistem tidak mengusulkan apa pun).",
        "Ya = konsep usulan sistem sesuai dengan isi kalimat & konteksnya. Sampel ini dipakai untuk melaporkan presisi ekstraksi (perintah: akurasi).",
    ]})
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        sp.to_excel(xw, sheet_name="Sampel", index=False)
        pet.to_excel(xw, sheet_name="Petunjuk", index=False)
    return len(sp)


# ----------------------------------------------------------------------------- command: kappa
def cohen_kappa(a, b):
    kat = sorted(set(a) | set(b))
    n = len(a)
    po = sum(x == y for x, y in zip(a, b)) / n
    ca, cb = Counter(a), Counter(b)
    pe = sum(ca[k] * cb[k] for k in kat) / (n * n)
    return (po - pe) / (1 - pe) if pe < 1 else 1.0, po


def fleiss_kappa(mat, kat):
    """mat: one list per item, holding the decisions of all screeners."""
    N, n = len(mat), len(mat[0])
    p_j = {k: sum(row.count(k) for row in mat) / (N * n) for k in kat}
    P_i = [(sum(row.count(k) ** 2 for k in kat) - n) / (n * (n - 1)) for row in mat]
    Pbar = sum(P_i) / N
    Pe = sum(v * v for v in p_j.values())
    return (Pbar - Pe) / (1 - Pe) if Pe < 1 else 1.0


def tafsir_kappa(k):
    # Landis & Koch (1977)
    for batas, t in ((0.0, "poor"), (0.20, "slight"), (0.40, "fair"), (0.60, "moderate"), (0.80, "substantial"), (1.01, "almost perfect")):
        if k <= batas:
            return t
    return "almost perfect"


def cmd_kappa(args):
    if "K1_Akurasi_Semantik" in pd.read_excel(args.lembar[0], sheet_name="Validasi", nrows=0).columns:
        sys.exit("Workbooks with K1-K5 scores: use  python tahap4_validasi_pakar.py rekap --lembar <file...>")
    tabel = []
    for p in args.lembar:
        d = pd.read_excel(p, sheet_name="Validasi", dtype=str).fillna("")
        kunci = "Klaster_ID" if "Klaster_ID" in d.columns else "Candidate_ID"
        d = d[[kunci, "Keputusan_Pakar"]].rename(columns={"Keputusan_Pakar": Path(p).stem, kunci: "Candidate_ID"})
        tabel.append(d)
    m = tabel[0]
    for d in tabel[1:]:
        m = m.merge(d, on="Candidate_ID", how="inner")
    pakar = [c for c in m.columns if c != "Candidate_ID"]
    m = m[(m[pakar] != "").all(axis=1)]
    if len(m) == 0:
        sys.exit("No candidate was assessed by all screeners.")
    salah = {v for c in pakar for v in m[c] if v not in KEPUTUSAN_SAH}
    if salah:
        print(f"[WARNING] values outside the valid options: {salah}")
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    lines = [f"Item dinilai semua pakar: {len(m)} | pakar: {', '.join(pakar)}"]
    for a, b in itertools.combinations(pakar, 2):
        k, po = cohen_kappa(list(m[a]), list(m[b]))
        lines.append(f"Cohen's kappa {a} vs {b}: {k:.3f} ({tafsir_kappa(k)}), persetujuan {po * 100:.1f}%")
    if len(pakar) >= 3:
        kat = sorted({v for c in pakar for v in m[c]})
        fk = fleiss_kappa([list(r) for r in m[pakar].values], kat)
        lines.append(f"Fleiss' kappa ({len(pakar)} pakar): {fk:.3f} ({tafsir_kappa(fk)})")
    beda = m[m[pakar].nunique(axis=1) > 1]
    beda.to_csv(out / "kappa_ketidaksepakatan.csv", index=False, encoding="utf-8-sig")
    lines.append(f"Item tidak sepakat: {len(beda)} -> kappa_ketidaksepakatan.csv (selesaikan lewat diskusi/adjudikasi, "
                 f"lalu simpan hasilnya sebagai lembar_KONSENSUS.xlsx)")
    txt = "\n".join(lines)
    (out / "kappa.txt").write_text(txt, encoding="utf-8")
    print(txt)


# ----------------------------------------------------------------------------- command: finalisasi
def _finalisasi_klaster(o, out, lb):
    kl = pd.read_csv(out / "klaster.csv", dtype=str, encoding="utf-8-sig").fillna("")
    agt = pd.read_csv(out / "klaster_anggota.csv", dtype=str, encoding="utf-8-sig").fillna("")
    uji = pd.read_csv(out / "uji_semantik.csv", dtype=str, encoding="utf-8-sig").fillna("")
    kol = ["Klaster_ID", "Keputusan_Pakar", "Koreksi_Source_Konsep", "Koreksi_Event_Konsep", "Koreksi_Impact_Konsep",
           "Koreksi_Impact_Status", "Gabung_Dengan_Klaster", "Nama_Pakar", "Catatan_Pakar"]
    df = kl.merge(lb[kol], on="Klaster_ID", how="left").fillna("")
    belum = (df["Keputusan_Pakar"] == "").sum()
    if belum:
        print(f"[INFO] {belum} clusters without a screening decision -> not included")
    ok = df[df["Keputusan_Pakar"].isin(("Valid", "Valid_dengan_Revisi"))].copy()
    bersih = lambda v: ";".join(re.sub(r"\(\d+\)$", "", c) for c in parse_konsep(v))     # 'A(5);B(3)' -> 'A;B'
    for el in ("Source", "Event", "Impact"):
        kolk = f"Risk_{el}_Konsep"
        ok[kolk] = [k if k.strip() else bersih(a) for a, k in zip(ok[kolk], ok[f"Koreksi_{el}_Konsep"])]
    for c in ("Aktor_Konsep", "Respons_Konsep"):
        ok[c] = ok[c].map(bersih)
    gagal = []
    for _, r in ok.iterrows():
        good, ket = u1_domain_range(o, {**r.to_dict(), "Relasi": ""})
        if not good:
            gagal.append((r["Klaster_ID"], ket))
    if gagal:
        print("[STOPPED] Screener corrections violate the ontology:")
        for c, k in gagal:
            print(f"  {c}: {k}")
        sys.exit("Correct the concept IDs in the screening workbook, then run again.")
    # merge clusters that the screeners marked as the same occurrence
    par = {k: k for k in ok["Klaster_ID"]}

    def f(x):
        while par[x] != x:
            par[x] = par[par[x]]
            x = par[x]
        return x
    for _, r in ok.iterrows():
        for lain in parse_konsep(r["Gabung_Dengan_Klaster"].replace(",", ";")):
            if lain in par:
                par[f(r["Klaster_ID"])] = f(lain)
    grup = defaultdict(list)
    for k in ok["Klaster_ID"]:
        grup[f(k)].append(k)
    by_k = ok.set_index("Klaster_ID")
    uji_i = uji.set_index("Candidate_ID")
    rows, anggota_o1 = [], []
    for n, (_akar, ks) in enumerate(sorted(grup.items(), key=lambda kv: min(kv[1])), start=1):
        sub = by_k.loc[ks]
        u = lambda col: ";".join(sorted({c for v in sub[col] for c in parse_konsep(v)}))
        mem = agt[agt["Klaster_ID"].isin(ks)]
        mem_u = uji_i.loc[mem["Candidate_ID"]]
        tgl = sorted({t for v in sub["Periode_Awal"] for t in [v] if t} | {t for v in sub["Periode_Akhir"] for t in [v] if t})
        utama = mem_u.assign(_p=mem_u["Kategori_Sumber"].map({"primer_institusional": 0, "putusan": 1, "laporan_cso": 2, "media": 3}).fillna(4)) \
                     .sort_values(["_p", "Skor_Uji_Semantik"], ascending=[True, False]).iloc[0]
        ri = f"RI-{'-'.join(ks[:1])}"
        rows.append({
            "Risk_Instance_ID": ri, "Klaster_Asal": ";".join(ks),
            "Risk_Source_Konsep": u("Risk_Source_Konsep"), "Risk_Event_Konsep": u("Risk_Event_Konsep"),
            "Risk_Impact_Konsep": u("Risk_Impact_Konsep"),
            "Impact_Status": ";".join(sorted({x for v, k in zip(sub["Impact_Status"], sub["Koreksi_Impact_Status"]) for x in parse_konsep(k or v)})),
            "Respons_Konsep": u("Respons_Konsep"), "Aktor_Konsep": u("Aktor_Konsep"), "Lokasi": u("Lokasi"),
            "Waktu_Awal": tgl[0] if tgl else "", "Waktu_Semua": ";".join(tgl), "Regulasi": "",
            "Kalimat_Representatif": utama["Kalimat"], "Evidence_Utama": utama["Evidence_ID"],
            "Jumlah_Evidence": mem["Evidence_ID"].nunique(), "Jumlah_Kandidat": len(mem),
            "Supporting_Evidence": ";".join(sorted(set(mem["Evidence_ID"]))),
            "Source_Types": ";".join(sorted(set(mem_u["Source_Type"]))),
            "Jenis_Sumber": ";".join(sorted(set(mem["Kategori_Sumber"]))),
            "Claims_Provenance": " | ".join(sub["Klaim"]),
            "Conflicting_Claims": "Ya" if (sub["Klaim_Bertentangan"] == "Ya").any() else "Tidak",
            "Klaim_Tandingan": " || ".join(t for t in sub["Contoh_Klaim_Tandingan"] if t),
            "Kandidat_Anggota": f"{len(mem)} kandidat (lihat o1_anggota_kandidat.csv)",
            "Segmen_Provenance": ";".join(sorted(set(mem["Segment_ID"]))[:50]),
            "Validated_By": ";".join(sorted({p for p in sub["Nama_Pakar"] if p})),
            "Tanggal_Validasi": date.today().isoformat(), "Validation_Status": "Validated",
            "Catatan_Pakar": " | ".join(c for c in sub["Catatan_Pakar"] if c),
        })
        for _, m in mem.iterrows():
            anggota_o1.append({"Risk_Instance_ID": ri, "Klaster_ID": m["Klaster_ID"], "Candidate_ID": m["Candidate_ID"],
                               "Evidence_ID": m["Evidence_ID"], "Segment_ID": m["Segment_ID"], "Keputusan_Pakar": "Valid(klaster)"})
    o1 = pd.DataFrame(rows)
    o1.to_csv(out / "o1_validated.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(anggota_o1).to_csv(out / "o1_anggota_kandidat.csv", index=False, encoding="utf-8-sig")
    rekap = df.assign(Keputusan_Pakar=df["Keputusan_Pakar"].replace("", "Belum_dinilai")).groupby(
        ["G1_Usulan_Klaster", "Keputusan_Pakar"]).size().unstack(fill_value=0)
    rekap.to_csv(out / "rekap_g1_vs_pakar.csv", encoding="utf-8-sig")
    print(f"Screened risk instances: {len(o1)} from {len(ok)} accepted clusters "
          f"({sum(len(v) for v in grup.values()) - len(grup)} clusters merged)")
    print("\nRule-based suggestion vs screening decision (per cluster):")
    print(rekap.to_string())
    print(f"\nSaved: {out / 'o1_validated.csv'}, o1_anggota_kandidat.csv, rekap_g1_vs_pakar.csv")


def cmd_akurasi(args):
    """Sentence-level extraction precision from the sample sheet (with a 95% Wilson interval)."""
    import math
    d = pd.read_excel(args.lembar, sheet_name="Sampel", dtype=str).fillna("")

    def wilson(k, n, z=1.96):
        if n == 0:
            return (float("nan"),) * 3
        p = k / n
        den = 1 + z * z / n
        c = (p + z * z / (2 * n)) / den
        h = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n)) / den
        return p, c - h, c + h
    rows = []
    for el, kol in (("Peristiwa", "Peristiwa_Benar"), ("Source", "Source_Benar"), ("Impact", "Impact_Benar")):
        v = d[kol].str.strip().str.lower()
        v = v[v.isin(("ya", "tidak"))]
        k, n = (v == "ya").sum(), len(v)
        p, lo, hi = wilson(k, n)
        rows.append({"Elemen": el, "Dinilai": n, "Benar": k, "Presisi": round(p, 3), "CI95_bawah": round(lo, 3), "CI95_atas": round(hi, 3)})
    per_ev = []
    d["_ev"] = [parse_konsep(v)[0] if parse_konsep(v) else "" for v in d["Risk_Event_Konsep"]]
    for ev, g in d.groupby("_ev"):
        v = g["Peristiwa_Benar"].str.strip().str.lower()
        v = v[v.isin(("ya", "tidak"))]
        if len(v):
            p, lo, hi = wilson((v == "ya").sum(), len(v))
            per_ev.append({"Risk_Event": ev, "Dinilai": len(v), "Presisi": round(p, 3), "CI95_bawah": round(lo, 3), "CI95_atas": round(hi, 3)})
    out = Path(args.output)
    pd.DataFrame(rows).to_csv(out / "akurasi_ekstraksi.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(per_ev).to_csv(out / "akurasi_per_peristiwa.csv", index=False, encoding="utf-8-sig")
    print(pd.DataFrame(rows).to_string(index=False))
    print("\nBy event type:\n" + pd.DataFrame(per_ev).to_string(index=False))


def cmd_finalisasi(args):
    o = Ontologi(args.ontologi)
    out = Path(args.output)
    lb0 = pd.read_excel(args.lembar, sheet_name="Validasi", dtype=str).fillna("")
    if "Klaster_ID" in lb0.columns:
        return _finalisasi_klaster(o, out, lb0)
    uji = pd.read_csv(out / "uji_semantik.csv", dtype=str, encoding="utf-8-sig").fillna("")
    lb = pd.read_excel(args.lembar, sheet_name="Validasi", dtype=str).fillna("")
    kol_pakar = ["Candidate_ID", "Keputusan_Pakar", "Koreksi_Source_Konsep", "Koreksi_Event_Konsep", "Koreksi_Impact_Konsep",
                 "Koreksi_Impact_Status", "Instance_Sama_Dengan", "Nama_Pakar", "Catatan_Pakar"]
    df = uji.merge(lb[kol_pakar], on="Candidate_ID", how="left").fillna("")
    belum = df[df["Keputusan_Pakar"] == ""]
    if len(belum):
        print(f"[INFO] {len(belum)} candidates without a screening decision -> kept as candidates (not included)")
    ok = df[df["Keputusan_Pakar"].isin(("Valid", "Valid_dengan_Revisi"))].copy()
    for el in ("Source", "Event", "Impact"):
        kol = f"Risk_{el}_Konsep"
        ok[kol] = [k if k.strip() else a for a, k in zip(ok[kol], ok[f"Koreksi_{el}_Konsep"])]
    ok["Impact_Status_Final"] = [k if k.strip() else u for u, k in zip(ok["Impact_Status_Usulan"], ok["Koreksi_Impact_Status"])]
    # re-test conformity after the screeners' corrections
    gagal = []
    for i, r in ok.iterrows():
        r2 = r.copy()
        r2["Relasi"] = ""                      # earlier relations may no longer apply after correction
        good, ket = u1_domain_range(o, r2)
        if not good:
            gagal.append((r["Candidate_ID"], ket))
    if gagal:
        print("[STOPPED] Screener corrections violate the ontology:")
        for c, k in gagal:
            print(f"  {c}: {k}")
        sys.exit("Correct the concept IDs in the screening workbook, then run again.")

    # ---- merge candidates about the same risk instance (union-find, accepted candidates only)
    ids = list(ok["Candidate_ID"])
    par = {i: i for i in ids}

    def f(x):
        while par[x] != x:
            par[x] = par[par[x]]
            x = par[x]
        return x
    for _, r in ok.iterrows():
        for other in parse_konsep(r["Instance_Sama_Dengan"]):
            if other in par:
                par[f(r["Candidate_ID"])] = f(other)
    klaster = defaultdict(list)
    for i in ids:
        klaster[f(i)].append(i)

    rows, anggota = [], []
    by_id = ok.set_index("Candidate_ID")
    prioritas = {"Primer": 0, "Sekunder": 1}
    for n, (_root, mem) in enumerate(sorted(klaster.items(), key=lambda kv: min(kv[1])), start=1):
        sub = by_id.loc[mem]
        utama = sub.assign(_p=sub["Source_Type"].map(prioritas).fillna(2)).sort_values(["_p", "Skor_Uji_Semantik"], ascending=[True, False]).iloc[0]
        u = lambda col: ";".join(sorted({c for v in sub[col] for c in parse_konsep(v)}))
        tanggal = sorted({t for v in sub["Waktu"] for t in parse_konsep(v)})
        claims = sorted({f"{c}:{h}" if h else c for c, h in zip(sub["Claim_Type"], sub["Claim_Holder"]) if c})
        ri = f"RI-{utama['Evidence_ID']}-{n:04d}"
        rows.append({
            "Risk_Instance_ID": ri, "Risk_Source_Konsep": u("Risk_Source_Konsep"), "Risk_Event_Konsep": u("Risk_Event_Konsep"),
            "Risk_Impact_Konsep": u("Risk_Impact_Konsep"), "Impact_Status": ";".join(sorted({s for v in sub["Impact_Status_Final"] for s in parse_konsep(v)})),
            "Respons_Konsep": u("Respons_Konsep"), "Aktor_Konsep": u("Aktor_Konsep"), "Lokasi": u("Lokasi"),
            "Waktu_Awal": tanggal[0] if tanggal else "", "Waktu_Semua": ";".join(tanggal), "Regulasi": u("Regulasi"),
            "Kalimat_Representatif": utama["Kalimat"], "Evidence_Utama": utama["Evidence_ID"],
            "Supporting_Evidence": ";".join(sorted(set(sub["Evidence_ID"]))),
            "Source_Types": ";".join(sorted(set(sub["Source_Type"]))),
            "Claims_Provenance": " | ".join(claims),
            "Conflicting_Claims": "Ya" if (len({c for c in sub["Claim_Type"] if c in ("Resident_Claim", "Agency_Claim", "CSO_Claim")}) > 1
                                           or any(sub["Klaim_Tandingan_Konteks"].astype(str).str.strip() != "")) else "Tidak",
            "Klaim_Tandingan": " || ".join(t for t in sub["Klaim_Tandingan_Konteks"] if str(t).strip()),
            "Kandidat_Anggota": ";".join(mem), "Segmen_Provenance": ";".join(sorted(set(sub["Segment_ID"]))),
            "Validated_By": ";".join(sorted({p for p in sub["Nama_Pakar"] if p})),
            "Tanggal_Validasi": date.today().isoformat(), "Validation_Status": "Validated",
            "Catatan_Pakar": " | ".join(c for c in sub["Catatan_Pakar"] if c),
        })
        for c in mem:
            anggota.append({"Risk_Instance_ID": ri, "Candidate_ID": c, "Evidence_ID": by_id.loc[c, "Evidence_ID"],
                            "Segment_ID": by_id.loc[c, "Segment_ID"], "Keputusan_Pakar": by_id.loc[c, "Keputusan_Pakar"]})
    o1 = pd.DataFrame(rows)
    o1.to_csv(out / "o1_validated.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(anggota).to_csv(out / "o1_anggota_kandidat.csv", index=False, encoding="utf-8-sig")
    rekap = df.assign(Keputusan_Pakar=df["Keputusan_Pakar"].replace("", "Belum_dinilai")).groupby(
        ["G1_Usulan", "Keputusan_Pakar"]).size().unstack(fill_value=0)
    rekap.to_csv(out / "rekap_g1_vs_pakar.csv", encoding="utf-8-sig")
    print(f"Screened risk instances: {len(o1)} from {len(ok)} accepted candidates")
    print("\nRule-based suggestion vs screening decision:")
    print(rekap.to_string())
    print(f"\nSaved: {out / 'o1_validated.csv'}, o1_anggota_kandidat.csv, rekap_g1_vs_pakar.csv")


def main():
    ap = argparse.ArgumentParser(description="Semantic tests, event clustering and screening (Sections 2.5-2.6)")
    ap.add_argument("--ontologi", default=str(BASE / "config" / "ontologi_risiko.yaml"))
    ap.add_argument("--output", default=str(OUT_DEFAULT))
    sub = ap.add_subparsers(dest="cmd", required=True)
    u = sub.add_parser("uji")
    u.add_argument("--kandidat", default=str(IN_DEFAULT))
    k = sub.add_parser("kappa")
    k.add_argument("--lembar", nargs="+", required=True, help="two or more completed screening workbooks")
    a = sub.add_parser("akurasi")
    a.add_argument("--lembar", required=True, help="completed lembar_sampel_akurasi sheet")
    f = sub.add_parser("finalisasi")
    f.add_argument("--lembar", required=True, help="completed consensus sheet")
    args = ap.parse_args()
    {"uji": cmd_uji, "kappa": cmd_kappa, "finalisasi": cmd_finalisasi, "akurasi": cmd_akurasi}[args.cmd](args)


if __name__ == "__main__":
    main()
