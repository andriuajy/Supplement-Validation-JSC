"""
tahap5_literatur.py - Literature support of the ontology concepts (Sections 2.3 and 3.4).

Uses the segments of SCHOLARLY PUBLICATIONS (Evidence_Function = Scientific/Domain Knowledge), which are
excluded from the case evidence in candidate extraction and serve only for ontology construction.

Does NOT change the ontology in use (config/ontologi_risiko.yaml). Accepted changes are written to a
NEW file: config/ontologi_risiko_v0.3_literatur.yaml

Commands:
  python tahap5_literatur.py analisis --segmen path/to/segmen.csv --dokumen path/to/dokumen.csv
     -> output/tahap5/literatur/: cakupan_konsep.csv (concept coverage), relasi_literatur.csv (relations),
        usulan_konsep.csv (proposed concepts), kandidat_definisi.csv (candidate definitions),
        review_literatur.xlsx (review sheet with drop-down lists), ringkasan_literatur.txt (summary)
  python tahap5_literatur.py terapkan --review output/tahap5/literatur/review_literatur.xlsx
     -> config/ontologi_risiko_v0.3_literatur.yaml + output/tahap5/literatur/log_perubahan_ontologi.csv
"""
import argparse
import bisect
import heapq
import re
import sys
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

import pandas as pd
import yaml
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from sim_ontologi import Ontologi

BASE = Path(__file__).resolve().parent
ONTO = BASE / "config" / "ontologi_risiko.yaml"
ONTO_BARU = BASE / "config" / "ontologi_risiko_v0.3_literatur.yaml"
SIN_EN = BASE / "config" / "sinonim_literatur_en.yaml"
OUT = BASE / "output" / "tahap5" / "literatur"

CABANG_RISIKO = ("Sumber_Risiko", "Peristiwa_Risiko", "Dampak_Risiko", "Respons_Mitigasi", "Aktor")
PREFIX = {"Sumber_Risiko": "SR", "Peristiwa_Risiko": "PR", "Dampak_Risiko": "DR", "Respons_Mitigasi": "RM",
          "Aktor": "AK", "Regulasi": "RG"}

RX_KALIMAT = re.compile(r"(?<=[.!?])\s+(?=[A-Z0-9\"“(])|\n{2,}")
RX_KAUSAL = re.compile(r"(?i)\b(menyebabkan|mengakibatkan|memicu|berakibat|akibat(nya)?|karena|disebabkan|berdampak|"
                       r"cause[sd]?|causing|lead(s|ing)? to|led to|result(s|ed|ing)? in|trigger(s|ed|ing)?|"
                       r"due to|because of|contribut\w* to|driv(e|es|en|ing))\b")
RX_DEFINISI = re.compile(r"(?i)\b(adalah|merupakan|didefinisikan( sebagai)?|diartikan( sebagai)?|yang dimaksud dengan|"
                         r"pengertian|is defined as|defined as|refers? to|is understood as|denotes?|"
                         r"can be defined|is a (form|type|process|condition|situation))\b")
RX_PEMICU_ISTILAH = re.compile(
    r"(?i)\b(risk|risiko|resiko|conflict|konflik|dispute|sengketa|resist\w*|tolak|penolakan|protest|grievance|"
    r"compensation|ganti (rugi|kerugian)|displace\w*|resettle\w*|relocat\w*|relokasi|evict\w*|penggusuran|"
    r"expropriat\w*|land acquisition|pengadaan tanah|pembebasan lahan|livelihood|penghidupan|impact|dampak|"
    r"delay|keterlambatan|trust|kepercayaan|participation|partisipasi|tenure|kepemilikan)\b")

STOP_ID = set("""yang dan di ke dari pada untuk dengan dalam ini itu atau juga tidak akan telah sudah oleh sebagai
adalah merupakan dapat bisa ada karena serta bahwa para lebih secara tersebut maka jika agar hal antara terhadap
saat masih hanya namun tetapi seperti sehingga kepada bagi setiap suatu sebuah pula pun lain lainnya hingga
mereka kita kami kami saya ia dia nya beberapa banyak semua telah yaitu yakni tanpa sangat lagi baik
dilakukan melakukan menjadi memiliki mempunyai terjadi berbagai salah satu dua tiga tahun bulan hari atas terlalu
jarang sering selalu kurang cukup paling sangat agak hampir""".split())
STOP_EN = set("""the a an and or of to in on for with by from at as is are was were be been being this that these those
it its their they them we our us he she his her not no but if than then so such which who whom whose what
when where why how also can could may might will would shall should into over under between among about
more most less other others some any each all both many much very same own only just there here have has had
do does did done et al study studies paper research results result findings using used use based however thus
therefore while within without through during per one two three first second new non because due often several
various often usually generally particularly especially well even still yet already trigger triggers triggered""".split())
STOP = STOP_ID | STOP_EN
RX_TOKEN = re.compile(r"[a-zA-Z][a-zA-Z\-]{1,}")


# ----------------------------------------------------------------------------- utilities
def bahasa(teks):
    tok = RX_TOKEN.findall(teks.lower()[:3000])
    if not tok:
        return "?"
    en = sum(t in STOP_EN for t in tok)
    idn = sum(t in STOP_ID for t in tok)
    return "en" if en > idn else "id"


def pecah(teks):
    out, mulai = [], 0
    for m in RX_KALIMAT.finditer(teks):
        out.append((mulai, m.start()))
        mulai = m.end()
    out.append((mulai, len(teks)))
    return [(s, e) for s, e in out if e - s > 20]


RX_VERBA_ID = re.compile(r"^(mem|men|meng|meny|me|di|ber|ter)[a-z]{3,}(kan|nya)$|^(mem|men|meng|meny)[a-z]{3,}$")
VERBA_EN = set("""was were is are has have had leads lead led causes caused causing results resulted resulting shows showed
shown reported reports found finds suggest suggests suggested indicate indicates indicated argue argues argued
increase increases increased reduce reduces reduced make makes made become becomes became provide provides
provided include includes included given take takes taken occur occurs occurred""".split())


def kata_isi(t, posisi, n):
    """True if a token can be part of a term (noun-phrase heuristic without a POS tagger)."""
    if t in STOP or t in VERBA_EN or len(t) < 3 or RX_VERBA_ID.match(t):
        return False
    if t.endswith("ed") and len(t) > 4:
        return False
    if t.endswith("ing") and posisi < n - 1:          # -ing only at the end (resettlement planning, land grabbing)
        return False
    return True


def ngram(kal):
    tok = [t.lower().strip("-") for t in RX_TOKEN.findall(kal)]
    hasil = set()
    for n in (2, 3):
        for k in range(len(tok) - n + 1):
            g = tok[k:k + n]
            if not all(kata_isi(t, p, n) or (0 < p < n - 1 and t == "of") for p, t in enumerate(g)):
                continue
            hasil.add(" ".join(g))
    return hasil


def pola_konsep(o, sin_en):
    """concept -> combined regex (Indonesian synonyms of the ontology + English equivalents)."""
    pola = {}
    for cid, k in o.kelas.items():
        alt = list(k["sinonim"]) + list(sin_en.get(cid, []) or [])
        if alt:
            pola[cid] = re.compile(r"(?<![\w])(" + "|".join(f"(?:{a})" for a in alt) + r")(?![\w])", re.I)
    return pola


def baca_ilmiah(segmen, dokumen, chunksize=50_000):
    kol = list(pd.read_csv(segmen, nrows=0, encoding="utf-8-sig").columns)
    teks_kol = "Text_NER" if "Text_NER" in kol else "Text_Raw"
    pakai = [c for c in ("Segment_ID", "Doc_ID", "Document_Title", "Document_Year", "Page_Start", "NLP_Status", teks_kol)
             if c in kol]
    doc = pd.read_csv(dokumen, dtype=str, encoding="utf-8-sig").fillna("")
    if "Evidence_Function" not in doc.columns:
        sys.exit("dokumen.csv has no Evidence_Function column.")
    id_ilmiah = set(doc.loc[doc["Evidence_Function"].str.contains("Scientific", case=False, na=False), "Doc_ID"])
    if not id_ilmiah:
        sys.exit("No document has Evidence_Function 'Scientific...'.")
    bag = []
    for ch in pd.read_csv(segmen, dtype=str, encoding="utf-8-sig", usecols=pakai, chunksize=chunksize):
        ch = ch[ch["Doc_ID"].isin(id_ilmiah)].fillna("")
        if "NLP_Status" in ch.columns:
            ch = ch[~ch["NLP_Status"].str.contains("gagal|kosong|skip", case=False, na=False)]
        bag.append(ch)
    seg = pd.concat(bag, ignore_index=True).rename(columns={teks_kol: "Teks"})
    for c in ("Document_Title", "Document_Year", "Page_Start"):
        if c not in seg.columns:
            seg[c] = ""
    return seg, len(id_ilmiah)


def sumber(r):
    th = f" ({r['Document_Year']})" if r["Document_Year"] else ""
    hal = f", hlm. {r['Page_Start']}" if r["Page_Start"] else ""
    return f"{r['Document_Title'][:90]}{th}{hal} [{r['Doc_ID']}]"


# ----------------------------------------------------------------------------- command: analisis
def cmd_analisis(args):
    o = Ontologi(args.ontologi)
    sin_en = yaml.safe_load(Path(args.sinonim_en).read_text(encoding="utf-8")) if Path(args.sinonim_en).exists() else {}
    pola = pola_konsep(o, sin_en)
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    seg, n_doc = baca_ilmiah(args.segmen, args.dokumen)
    print(f"Scholarly publications: {n_doc} documents, {len(seg)} segments")

    cak_kal = Counter()
    cak_doc = defaultdict(set)
    contoh = defaultdict(list)                       # concept -> heap of (score, sentence, source)
    definisi = defaultdict(list)
    pas = Counter()
    pas_kausal = Counter()
    pas_doc = defaultdict(set)
    pas_contoh = {}
    ng_df = Counter()
    ng_tf = Counter()
    ng_last = {}
    ng_en = Counter()
    doc_bhs = {}
    n_kal = 0
    for i, r in enumerate(seg.itertuples(index=False)):
        r = r._asdict()
        teks = r["Teks"]
        if not teks:
            continue
        did = r["Doc_ID"]
        if did not in doc_bhs:
            doc_bhs[did] = bahasa(teks)
        hit = defaultdict(set)                       # sentence index -> concepts
        spans = pecah(teks)
        starts = [s for s, _ in spans]
        for cid, rx in pola.items():
            for m in rx.finditer(teks):
                j = max(0, bisect.bisect_right(starts, m.start()) - 1)
                hit[j].add(cid)
        n_kal += len(spans)
        src = None
        for j, (s, e) in enumerate(spans):
            kal = re.sub(r"\s+", " ", teks[s:e]).strip()
            ks = hit.get(j, set())
            if ks:
                src = src or sumber(r)
                for c in ks:
                    cak_kal[c] += 1
                    cak_doc[c].add(did)
                    skor = (1.0 if 60 <= len(kal) <= 350 else 0.3) + 0.1 * len(ks)
                    item = (skor, kal[:500], src)
                    h = contoh[c]
                    (heapq.heappush if len(h) < 3 else heapq.heappushpop)(h, item)
                    if 40 <= len(kal) <= 500 and RX_DEFINISI.search(kal):
                        # the concept must be the SUBJECT being defined: at the start of the sentence, right before the marker
                        mk = pola[c].search(kal)
                        md = RX_DEFINISI.search(kal, mk.end()) if mk else None
                        if mk and md and mk.start() <= 80 and md.start() - mk.end() <= 40:
                            h2 = definisi[c]
                            if all(kal[:500] != x[1] for x in h2):
                                dskor = 3.0 - mk.start() / 80 - abs(len(kal) - 180) / 400
                                (heapq.heappush if len(h2) < 3 else heapq.heappushpop)(h2, (dskor, kal[:500], src))
                cab = defaultdict(set)
                for c in ks:
                    cab[o.cabang(c)].add(c)
                for a_cab, b_cab, rel in (("Sumber_Risiko", "Peristiwa_Risiko", "menyebabkan"),
                                          ("Peristiwa_Risiko", "Dampak_Risiko", "berdampak_pada"),
                                          ("Sumber_Risiko", "Dampak_Risiko", "menyebabkan(langsung)"),
                                          ("Peristiwa_Risiko", "Respons_Mitigasi", "direspons_dengan")):
                    for a in cab.get(a_cab, ()):
                        for b in cab.get(b_cab, ()):
                            key = (a, b, rel)
                            pas[key] += 1
                            pas_doc[key].add(did)
                            if RX_KAUSAL.search(kal):
                                pas_kausal[key] += 1
                                if key not in pas_contoh:
                                    pas_contoh[key] = (kal[:400], src)
                            elif key not in pas_contoh:
                                pas_contoh[key] = (kal[:400], src)
            # proposed terms: 2-3-word n-grams from risk-related sentences
            if RX_PEMICU_ISTILAH.search(kal):
                for term in ngram(kal):
                    ng_tf[term] += 1
                    if ng_last.get(term) != did:
                        ng_last[term] = did
                        ng_df[term] += 1
                        if doc_bhs[did] == "en":
                            ng_en[term] += 1
        if (i + 1) % 10000 == 0:
            print(f"  {i + 1}/{len(seg)} segments")
            if len(ng_df) > 3_000_000:                # save memory: drop terms seen in only one publication
                for t in [t for t, v in ng_df.items() if v < 2]:
                    del ng_df[t], ng_tf[t], ng_last[t]
                    ng_en.pop(t, None)

    # --- concept coverage
    rows = []
    for cid in o.kelas:
        cab = o.cabang(cid) or ""
        if cid not in pola:                           # grouping nodes without patterns (e.g. SR_Hukum) are skipped
            continue
        cs = sorted(contoh.get(cid, []), reverse=True)
        rows.append({"Konsep_ID": cid, "Label": o.label(cid), "Cabang": cab,
                     "Jumlah_Publikasi": len(cak_doc.get(cid, ())), "Jumlah_Kalimat": cak_kal.get(cid, 0),
                     "Status_Dukungan": ("Kuat" if len(cak_doc.get(cid, ())) >= 5 else
                                         "Ada" if len(cak_doc.get(cid, ())) >= 1 else "Tidak_ada"),
                     **{f"Contoh_{k + 1}": (f"{cs[k][1]} — {cs[k][2]}" if k < len(cs) else "") for k in range(3)}})
    cak = pd.DataFrame(rows).sort_values(["Cabang", "Jumlah_Publikasi"], ascending=[True, False])

    # --- relations
    rel = pd.DataFrame([{"Dari": a, "Ke": b, "Relasi": rl, "Kalimat_kookurensi": n,
                         "Kalimat_dengan_penanda_kausal": pas_kausal.get((a, b, rl), 0),
                         "Jumlah_Publikasi": len(pas_doc[(a, b, rl)]),
                         "Contoh": f"{pas_contoh[(a, b, rl)][0]} — {pas_contoh[(a, b, rl)][1]}"}
                        for (a, b, rl), n in pas.items()])
    if not rel.empty:
        rel = rel.sort_values(["Jumlah_Publikasi", "Kalimat_dengan_penanda_kausal"], ascending=False)

    # --- proposed new concepts: frequent terms not matched by any concept pattern
    kand = sorted((t for t, v in ng_df.items() if v >= args.min_publikasi), key=lambda t: (-ng_df[t], -ng_tf[t]))
    del ng_last
    pilih = []
    for t in kand:
        if any(rx.search(t) for rx in pola.values()):
            continue                                  # already covered by an existing concept
        if o.rx_domain is not None and o.rx_domain.fullmatch(t):
            continue                                  # generic domain markers (land acquisition, dam, ...)
        if any(t in p or p in t for p in pilih):      # remove overlaps (keep the more frequent term)
            continue
        pilih.append(t)
        if len(pilih) >= args.maks_usulan:
            break
    # second pass: example sentences and the branches that co-occur most often with each term
    ps = set(pilih)
    ng_contoh, ng_cab = {}, defaultdict(Counter)
    if ps:
        for r in seg.itertuples(index=False):
            r = r._asdict()
            teks = r["Teks"]
            for s_, e_ in pecah(teks):
                kal = re.sub(r"\s+", " ", teks[s_:e_]).strip()
                if not RX_PEMICU_ISTILAH.search(kal):
                    continue
                ada = ps.intersection(ngram(kal))
                if not ada:
                    continue
                cabs = {o.cabang(c) for c, rx in pola.items() if o.cabang(c) in CABANG_RISIKO and rx.search(kal)}
                for t in ada:
                    for cb in cabs:
                        ng_cab[t][cb] += 1
                    if t not in ng_contoh or (not (60 <= len(ng_contoh[t][0]) <= 350) and 60 <= len(kal) <= 350):
                        ng_contoh[t] = (kal[:400], sumber(r))
    usul = pd.DataFrame([{"Istilah": t, "Bahasa": "en" if ng_en[t] * 2 >= ng_df[t] else "id",
                          "Jumlah_Publikasi": ng_df[t], "Frekuensi": ng_tf[t],
                          "Cabang_Usulan": ng_cab[t].most_common(1)[0][0] if ng_cab[t] else "",
                          "Contoh_Kalimat": ng_contoh.get(t, ("", ""))[0], "Sumber": ng_contoh.get(t, ("", ""))[1]}
                         for t in pilih],
                        columns=["Istilah", "Bahasa", "Jumlah_Publikasi", "Frekuensi", "Cabang_Usulan", "Contoh_Kalimat", "Sumber"])

    # --- candidate definitions
    dfn = []
    for cid, h in definisi.items():
        for k, (sk, kal, src) in enumerate(sorted(h, reverse=True), start=1):
            dfn.append({"Konsep_ID": cid, "Label": o.label(cid), "Peringkat": k, "Kandidat_Definisi": kal, "Sumber": src})
    dfn = pd.DataFrame(dfn, columns=["Konsep_ID", "Label", "Peringkat", "Kandidat_Definisi", "Sumber"])

    for nama, d in (("cakupan_konsep", cak), ("relasi_literatur", rel), ("usulan_konsep", usul), ("kandidat_definisi", dfn)):
        d.to_csv(out / f"{nama}.csv", index=False, encoding="utf-8-sig")
    tulis_review(o, out / "review_literatur.xlsx", cak, rel, usul, dfn)

    st = Counter(cak["Status_Dukungan"])
    bhs = Counter(doc_bhs.values())
    lines = [f"DUKUNGAN LITERATUR TAHAP 5 | {date.today()}",
             f"Publikasi ilmiah: {n_doc} dokumen ({bhs.get('en', 0)} Inggris, {bhs.get('id', 0)} Indonesia), "
             f"{len(seg)} segmen, {n_kal} kalimat",
             f"Konsep ontologi: {len(cak)} | didukung kuat (>=5 publikasi): {st['Kuat']} | ada (1-4): {st['Ada']} | "
             f"tidak ada: {st['Tidak_ada']}",
             f"Pasangan relasi ditemukan di literatur: {len(rel)} "
             f"(dengan penanda kausal: {int((rel['Kalimat_dengan_penanda_kausal'] > 0).sum()) if len(rel) else 0})",
             f"Usulan istilah baru: {len(usul)} | konsep dengan kandidat definisi: {dfn['Konsep_ID'].nunique()}",
             "", "Konsep TANPA dukungan literatur (perlu dasar lain: evidence kasus / pakar):",
             *[f"  - {r.Konsep_ID} ({r.Label})" for r in cak[cak["Status_Dukungan"] == "Tidak_ada"].itertuples()],
             "", f"Review: {out / 'review_literatur.xlsx'} -> isi dropdown -> python tahap5_literatur.py terapkan"]
    txt = "\n".join(lines)
    (out / "ringkasan_literatur.txt").write_text(txt, encoding="utf-8")
    print(txt)


def tulis_review(o, path, cak, rel, usul, dfn):
    u = usul.copy()
    for c in ("Keputusan", "Konsep_Terkait_atau_Induk", "ID_Baru", "Label_Baru"):
        u[c] = ""
    d = dfn.copy()
    d["Pilih"] = ""
    semua = [c for c in o.kelas if c != "Konsep_Risiko"]
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        pd.DataFrame({"Petunjuk": [
            "REVIEW DUKUNGAN LITERATUR - TAHAP 5 (Risk Ontology & Taxonomy Development, Gate G2)",
            "",
            "Sheet Usulan_Konsep (opsional, isi baris yang relevan saja; baris kosong diabaikan):",
            "  Keputusan = Sinonim      -> istilah ditambahkan sebagai sinonim konsep di Konsep_Terkait_atau_Induk.",
            "  Keputusan = Konsep_Baru  -> kelas baru di bawah induk Konsep_Terkait_atau_Induk (ID & label dibuat otomatis bila kosong).",
            "  Keputusan = Tolak        -> diabaikan (tercatat di log sebagai keputusan).",
            "Sheet Definisi: pilih 'Ya' pada SATU kandidat definisi per konsep (opsional).",
            "Sheet Cakupan & Relasi: hanya dibaca - bukti keterlacakan konsep & relasi ke literatur untuk G2.",
            "",
            "Setelah selesai: python tahap5_literatur.py terapkan --review <file ini>",
            "Ontologi yang dipakai validasi pakar TIDAK diubah; hasil ditulis ke config/ontologi_risiko_v0.3_literatur.yaml",
        ]}).to_excel(xw, sheet_name="Petunjuk", index=False)
        u.to_excel(xw, sheet_name="Usulan_Konsep", index=False)
        d.to_excel(xw, sheet_name="Definisi", index=False)
        cak.to_excel(xw, sheet_name="Cakupan", index=False)
        rel.to_excel(xw, sheet_name="Relasi", index=False)
        pd.DataFrame({"Konsep_ID": semua, "Label": [o.label(c) for c in semua],
                      "Cabang": [o.cabang(c) or "" for c in semua]}).to_excel(xw, sheet_name="Daftar_Konsep", index=False)
        n_k = len(semua) + 1
        for nama, df_, kolom_dv in (("Usulan_Konsep", u, {"Keputusan": '"Sinonim,Konsep_Baru,Tolak"',
                                                           "Konsep_Terkait_atau_Induk": f"Daftar_Konsep!$A$2:$A${n_k}"}),
                                    ("Definisi", d, {"Pilih": '"Ya"'})):
            ws = xw.sheets[nama]
            cols = list(df_.columns)
            for kol, f in kolom_dv.items():
                L = get_column_letter(cols.index(kol) + 1)
                dv = DataValidation(type="list", formula1=f, allow_blank=True)
                ws.add_data_validation(dv)
                dv.add(f"{L}2:{L}{max(2, len(df_) + 1)}")
            for j, c in enumerate(cols, start=1):
                ws.column_dimensions[get_column_letter(j)].width = (
                    80 if c in ("Contoh_Kalimat", "Kandidat_Definisi") else 40 if c == "Sumber" else
                    28 if c in ("Istilah", "Konsep_Terkait_atau_Induk") else 15)
                isian = c in ("Keputusan", "Konsep_Terkait_atau_Induk", "ID_Baru", "Label_Baru", "Pilih")
                ws.cell(row=1, column=j).fill = PatternFill("solid", fgColor="FFF2CC" if isian else "D9E1F2")
                ws.cell(row=1, column=j).font = Font(bold=True)
            for i in range(2, len(df_) + 2):
                for c in ("Contoh_Kalimat", "Kandidat_Definisi"):
                    if c in cols:
                        ws.cell(row=i, column=cols.index(c) + 1).alignment = Alignment(wrap_text=True, vertical="top")
            ws.freeze_panes = "B2"
        for nama in ("Cakupan", "Relasi"):
            ws = xw.sheets[nama]
            for j in range(1, ws.max_column + 1):
                ws.column_dimensions[get_column_letter(j)].width = 22
        xw.sheets["Petunjuk"].column_dimensions["A"].width = 130


# ----------------------------------------------------------------------------- command: terapkan
def id_dari(term, prefix, ada):
    dasar = f"{prefix}_" + "_".join(w.capitalize() for w in re.findall(r"[a-zA-Z]+", term))[:40]
    cid, k = dasar, 2
    while cid in ada:
        cid, k = f"{dasar}_{k}", k + 1
    return cid


def cmd_terapkan(args):
    data = yaml.safe_load(Path(args.ontologi).read_text(encoding="utf-8"))
    o = Ontologi(args.ontologi)
    kelas = {k["id"]: k for k in data["kelas"]}
    log = []
    u = pd.read_excel(args.review, sheet_name="Usulan_Konsep", dtype=str).fillna("")
    for r in u.itertuples(index=False):
        kep, tgt, term = r.Keputusan.strip(), r.Konsep_Terkait_atau_Induk.strip(), r.Istilah.strip().lower()
        if not kep:
            continue
        if kep == "Tolak":
            log.append({"Aksi": "Tolak", "Istilah": term, "Konsep": "", "Sumber": r.Sumber})
            continue
        if tgt not in kelas:
            print(f"[SKIP] '{term}': Konsep_Terkait_atau_Induk '{tgt}' is unknown")
            continue
        pola = re.escape(term).replace(r"\ ", " ")
        if kep == "Sinonim":
            kelas[tgt].setdefault("sinonim", [])
            kelas[tgt]["sinonim"] = list(kelas[tgt]["sinonim"] or [])
            if pola not in kelas[tgt]["sinonim"]:
                kelas[tgt]["sinonim"].append(pola)
            log.append({"Aksi": "Tambah_Sinonim", "Istilah": term, "Konsep": tgt, "Sumber": r.Sumber})
        elif kep == "Konsep_Baru":
            cab = o.cabang(tgt) or tgt
            cid = (r.ID_Baru.strip() or id_dari(term, PREFIX.get(cab, "KB"), kelas))
            if cid in kelas:
                print(f"[SKIP] ID '{cid}' already exists")
                continue
            baru = {"id": cid, "label": r.Label_Baru.strip() or term.capitalize(), "induk": tgt, "sinonim": [pola],
                    "sumber_literatur": r.Sumber}
            data["kelas"].append(baru)
            kelas[cid] = baru
            log.append({"Aksi": "Konsep_Baru", "Istilah": term, "Konsep": f"{cid} (induk {tgt})", "Sumber": r.Sumber})
    d = pd.read_excel(args.review, sheet_name="Definisi", dtype=str).fillna("")
    for r in d[d["Pilih"].str.strip().str.lower() == "ya"].itertuples(index=False):
        if r.Konsep_ID in kelas:
            kelas[r.Konsep_ID]["definisi"] = r.Kandidat_Definisi
            kelas[r.Konsep_ID]["sumber_definisi"] = r.Sumber
            log.append({"Aksi": "Definisi", "Istilah": "", "Konsep": r.Konsep_ID, "Sumber": r.Sumber})
    data.setdefault("meta", {})
    data["meta"]["versi"] = "0.3-literatur"
    data["meta"]["catatan"] = (f"Diturunkan dari {Path(args.ontologi).name} + review literatur ({date.today()}). "
                               "Divalidasi pakar pada Gate G2 sebelum dipakai sebagai Validated Taxonomy.")
    hasil = Path(args.hasil)
    hasil.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False, width=200), encoding="utf-8")
    Ontologi(hasil)                                   # check the structure (parents defined, valid regexes)
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    pd.DataFrame(log, columns=["Aksi", "Istilah", "Konsep", "Sumber"]).to_csv(
        out / "log_perubahan_ontologi.csv", index=False, encoding="utf-8-sig")
    c = Counter(x["Aksi"] for x in log)
    print(f"New ontology: {hasil}\n  synonyms +{c['Tambah_Sinonim']} | new concepts +{c['Konsep_Baru']} | "
          f"definitions {c['Definisi']} | rejected {c['Tolak']}\n  log: {out / 'log_perubahan_ontologi.csv'}")
    print("The ontology in use is not changed.")


def main():
    ap = argparse.ArgumentParser(description="Literature support of the ontology concepts (Sections 2.3, 3.4)")
    ap.add_argument("--ontologi", default=str(ONTO))
    ap.add_argument("--output", default=str(OUT))
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("analisis")
    a.add_argument("--segmen", required=True)
    a.add_argument("--dokumen", required=True)
    a.add_argument("--sinonim-en", default=str(SIN_EN))
    a.add_argument("--min-publikasi", type=int, default=3, help="minimum number of publications in which a proposed term must appear")
    a.add_argument("--maks-usulan", type=int, default=300)
    t = sub.add_parser("terapkan")
    t.add_argument("--review", default=str(OUT / "review_literatur.xlsx"))
    t.add_argument("--hasil", default=str(ONTO_BARU))
    args = ap.parse_args()
    {"analisis": cmd_analisis, "terapkan": cmd_terapkan}[args.cmd](args)


if __name__ == "__main__":
    main()
