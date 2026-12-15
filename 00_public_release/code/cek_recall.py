"""
cek_recall.py - Sentence-level recall and precision of candidate extraction (Section 3.2).

Place this file in the same folder as tahap3_ekstraksi_kandidat.py and run two steps:

  1) Draw the annotation sheet (200 sentences in random order, with no mark of which are candidates):
     python cek_recall.py sampel --segmen path/to/segmen.csv --dokumen path/to/dokumen.csv \\
         --g0 output/tahap2/g0_kualifikasi.xlsx --kandidat path/to/candidate_semantic_tests_12052.csv

     -> output/cek_recall/lembar_recall.xlsx   (to be labelled: column Label, 1/0)
     -> output/cek_recall/kunci_recall.csv     (hidden key; do not open before labelling is finished)
     -> output/cek_recall/ukuran_strata.json

  2) After the sheet has been labelled and saved:
     python cek_recall.py hitung

     -> output/cek_recall/hasil_recall.txt     (precision, recall, keyword baseline, 95% intervals)
     -> output/cek_recall/keyword_baseline.json

Sampling design (four strata; Section 3.2):
  C  = candidate sentences (sentence-level precision)                          ->  80 sentences
  U1 = non-candidate sentences with an event trigger (RX_EVT)                    ->  60 sentences
  U2 = non-candidate sentences with a domain keyword only (RX_DOMAIN)            ->  30 sentences
  U3 = other non-candidate sentences                                             ->  30 sentences
Recall = TP / (TP + FN), with TP = N_C x p_C and FN = sum of N_s x p_s over s = U1, U2, U3.
95% interval of recall: Monte Carlo draws from the Jeffreys posterior Beta(k+0.5, n-k+0.5) of each stratum.
Precision of candidate sentences: 95% Wilson interval.

Keyword baseline (command hitung): every sentence that matches RX_DOMAIN counts as detected. The number
of matching sentences per stratum (N_dom) is recorded when the sample is drawn; baseline precision and
recall are estimated from the share of label 1 among sampled matching sentences, with 95% Monte Carlo
intervals (Jeffreys posterior per cell of stratum x match/no match).
"""
import argparse
import json
import random
import re
import sys
from pathlib import Path

import pandas as pd

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))
OUT = BASE / "output" / "cek_recall"

RX_DOMAIN = re.compile(
    r"\b(warga|masyarakat|aparat|polisi|brimob|tni|demo|demonstrasi|unjuk rasa|aksi|tolak|menolak|penolakan|"
    r"keberatan|gugat|gugatan|menggugat|sengketa|bentrok|bentrokan|ricuh|kericuhan|ditangkap|penangkapan|diamankan|"
    r"intimidasi|kekerasan|protes|konflik|ganti rugi|ganti kerugian|kompensasi|uang ganti|musyawarah|pengukuran|"
    r"inventarisasi|tambang|penambangan|quarry|andesit|bendungan|wadas|konsinyasi|penitipan|pembebasan lahan|"
    r"pengadaan tanah|lahan|pemilik tanah|pihak yang berhak|ditunda|tertunda|gagal)\b", re.I)

RX_EVT = re.compile(
    r"\b(menolak|tolak|penolakan|keberatan|gugat\w*|menggugat|digugat|sengketa|bentrok\w*|ricuh|kericuhan|"
    r"ditangkap|penangkapan|diamankan|mengamankan|demo|demonstrasi|unjuk rasa|aksi|protes|intimidasi|kekerasan|represif|"
    r"mengadang|menghadang|dihadang|blokade|konsinyasi|penitipan ganti|ditunda|tertunda|batal|dibatalkan|deadlock|"
    r"tidak setuju|belum setuju|tak setuju|walk ?out|mogok|dikepung|pengepungan|dianiaya|dipukul|luka|trauma|terpecah|"
    r"laporan polisi|melaporkan|dilaporkan|praperadilan|kasasi|banding)\b", re.I)

PETUNJUK = [
    ("Tugas", "Untuk setiap kalimat, isi kolom 'Label' dengan 1 atau 0."),
    ("Label = 1", "Kalimat MELAPORKAN peristiwa risiko dalam kasus pengadaan tanah Bendungan Bener/Wadas: "
                  "penolakan (proyek, pengukuran, ganti rugi, pelepasan tanah), keberatan/gugatan/sengketa, "
                  "konflik (bentrokan, penangkapan, intimidasi, demo/unjuk rasa), atau gangguan proses "
                  "(musyawarah gagal, pengukuran ditunda, penjadwalan ulang). Termasuk bila disampaikan sebagai klaim pihak tertentu."),
    ("Label = 0", "Kalimat umum/teori, bunyi pasal peraturan, kasus di luar Bener-Wadas, judul/menu/iklan web, "
                  "kalimat tentang hal lain (cuaca, profil desa, dll.), atau hanya menyebut proyek tanpa peristiwa."),
    ("Ragu?", "Isi sesuai penilaian terbaik Anda, lalu tulis alasannya di kolom 'Catatan'. Jangan dikosongkan."),
    ("Konteks", "Kolom 'Konteks' berisi kalimat sebelum dan sesudahnya, hanya untuk membantu memahami. "
                "Yang dinilai hanya kalimat di kolom 'Kalimat'."),
    ("Penting", "Jangan membuka kunci_recall.csv sebelum selesai mengisi, supaya penilaian tidak bias."),
]


def bagi_strata(seg, kunci_kand, pecah_kalimat):
    """Split case-evidence segment sentences (>= 15 characters) into strata C, U1, U2 and U3."""
    rows = {"C": [], "U1": [], "U2": [], "U3": []}
    for _, r in seg.iterrows():
        teks = str(r.get("Text_NER") or r.get("Text_Raw") or "")
        kal = pecah_kalimat(teks)
        for i, (_s, _e, k) in enumerate(kal):
            if len(k) < 15:
                continue
            ke = str(i + 1)
            sebelum = kal[i - 1][2] if i > 0 else ""
            sesudah = kal[i + 1][2] if i + 1 < len(kal) else ""
            item = (r["Segment_ID"], ke, k, sebelum, sesudah, r.get("Document_Title", ""), r.get("Corpus_ID", ""))
            if (r["Segment_ID"], ke) in kunci_kand:
                rows["C"].append(item)
            elif RX_EVT.search(k):
                rows["U1"].append(item)
            elif RX_DOMAIN.search(k):
                rows["U2"].append(item)
            else:
                rows["U3"].append(item)
    return rows


def ambil_sampel(rows, kuota, seed):
    """Random sample per stratum (in the order C, U1, U2, U3), then shuffled."""
    rnd = random.Random(seed)
    pilih = []
    for s, v in rows.items():
        for it in rnd.sample(v, min(kuota[s], len(v))):
            pilih.append((s,) + it)
    rnd.shuffle(pilih)
    return pilih


def cmd_sampel(a):
    import tahap3_ekstraksi_kandidat as t3

    OUT.mkdir(parents=True, exist_ok=True)
    ns = argparse.Namespace(segmen=a.segmen, dokumen=a.dokumen, g0=a.g0, g0_izinkan=a.g0_izinkan,
                            output=str(OUT / "_tmp"), sertakan_ilmiah=False, sertakan_normatif=False)
    Path(ns.output).mkdir(parents=True, exist_ok=True)
    seg = t3.muat_segmen(ns)
    print(f"Case-evidence segments that passed qualification: {len(seg)}")

    kand = pd.read_csv(a.kandidat, dtype=str, encoding="utf-8-sig", usecols=["Segment_ID", "Kalimat_Ke"]).fillna("")
    kunci_kand = set(zip(kand["Segment_ID"], kand["Kalimat_Ke"].astype(str)))
    print(f"Unique candidate sentences: {len(kunci_kand)}")

    rows = bagi_strata(seg, kunci_kand, t3.pecah_kalimat)
    ukuran = {s: len(v) for s, v in rows.items()}
    n_dom = {s: sum(bool(RX_DOMAIN.search(it[2])) for it in v) for s, v in rows.items()}
    print("Ukuran strata:", ukuran)

    kuota = {"C": a.n_kandidat, "U1": a.n_u1, "U2": a.n_u2, "U3": a.n_u3}
    pilih = ambil_sampel(rows, kuota, a.seed)

    lembar = pd.DataFrame([{"No": n + 1, "Kalimat": p[3], "Konteks": f"[sebelum] {p[4]}  [sesudah] {p[5]}",
                            "Dokumen": p[6], "Label": "", "Catatan": ""} for n, p in enumerate(pilih)])
    kunci = pd.DataFrame([{"No": n + 1, "Strata": p[0], "Segment_ID": p[1], "Kalimat_Ke": p[2], "Corpus_ID": p[7]}
                          for n, p in enumerate(pilih)])

    xlsx = OUT / "lembar_recall.xlsx"
    with pd.ExcelWriter(xlsx, engine="openpyxl") as w:
        lembar.to_excel(w, sheet_name="Lembar", index=False)
        pd.DataFrame(PETUNJUK, columns=["Bagian", "Isi"]).to_excel(w, sheet_name="Petunjuk", index=False)
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Alignment, PatternFill
        from openpyxl.worksheet.datavalidation import DataValidation
        wb = load_workbook(xlsx)
        ws = wb["Lembar"]
        for col, lebar in zip("ABCDEF", (6, 70, 70, 30, 8, 30)):
            ws.column_dimensions[col].width = lebar
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        dv = DataValidation(type="list", formula1='"1,0"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"E2:E{len(lembar) + 1}")
        kuning = PatternFill("solid", fgColor="FFF2CC")
        for r in range(2, len(lembar) + 2):
            ws[f"E{r}"].fill = kuning
        ws.freeze_panes = "B2"
        wp = wb["Petunjuk"]
        wp.column_dimensions["A"].width = 12
        wp.column_dimensions["B"].width = 110
        for row in wp.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        wb.move_sheet("Petunjuk", offset=-1)
        wb.active = 0
        wb.save(xlsx)
    except Exception as e:
        print("Note: Excel formatting was not applied:", e)

    kunci.to_csv(OUT / "kunci_recall.csv", index=False, encoding="utf-8-sig")
    (OUT / "ukuran_strata.json").write_text(json.dumps({"ukuran": ukuran, "seed": a.seed, "kuota": kuota,
                                                       "n_cocok_domain": n_dom}, indent=2), encoding="utf-8")
    print(f"\nDone. Fill in the 'Label' column (1/0) in: {xlsx}")


def wilson(k, n, z=1.96):
    if n == 0:
        return (float("nan"), float("nan"))
    p = k / n
    d = 1 + z * z / n
    c = (p + z * z / (2 * n)) / d
    h = z * ((p * (1 - p) / n + z * z / (4 * n * n)) ** 0.5) / d
    return (c - h, c + h)


def baseline_kata_kunci(d, ukuran, n_dom, ulangan, seed):
    """Precision and recall of the domain-keyword baseline (RX_DOMAIN) from the stratified sample."""
    import numpy as np
    d = d.copy()
    d["dom"] = d["Kalimat"].astype(str).map(lambda k: bool(RX_DOMAIN.search(k)))
    ev_tot = sum(ukuran[s] * d.loc[d["Strata"] == s, "y"].mean() for s in ukuran)
    ev_b, size_b = 0.0, 0
    for s in ukuran:
        sd = d[(d["Strata"] == s) & d["dom"]]
        if len(sd):
            ev_b += n_dom[s] * sd["y"].mean()
        size_b += n_dom[s]
    rng = np.random.default_rng(seed)
    tot, evb = np.zeros(ulangan), np.zeros(ulangan)
    for s in ukuran:
        for dm in (True, False):
            sd = d[(d["Strata"] == s) & (d["dom"] == dm)]
            n, k = len(sd), int(sd["y"].sum())
            nc = n_dom[s] if dm else ukuran[s] - n_dom[s]
            if nc == 0 or n == 0:
                continue
            p = rng.beta(k + 0.5, n - k + 0.5, ulangan)
            tot += nc * p
            if dm:
                evb += nc * p
    pr_lo, pr_hi = np.percentile(evb / size_b, [2.5, 97.5])
    rc_lo, rc_hi = np.percentile(evb / tot, [2.5, 97.5])
    hasil = {"N": ukuran, "Ndom": n_dom, "size_B": size_b, "ev_B": ev_b, "ev_tot": ev_tot,
             "prec_B": ev_b / size_b, "rec_B": ev_b / ev_tot,
             "prec_B_ci": [float(pr_lo), float(pr_hi)], "rec_B_ci": [float(rc_lo), float(rc_hi)]}
    (OUT / "keyword_baseline.json").write_text(json.dumps(hasil, indent=1, default=float), encoding="utf-8")
    return [f"BASELINE KATA KUNCI DOMAIN: {size_b:,} kalimat terdeteksi",
            f"  Presisi = {ev_b / size_b:.1%} (95% interval {pr_lo:.1%}-{pr_hi:.1%})",
            f"  Recall  = {ev_b / ev_tot:.1%} (95% interval {rc_lo:.1%}-{rc_hi:.1%}; Monte Carlo Jeffreys, {ulangan} ulangan)"]


def cmd_hitung(a):
    global OUT
    if getattr(a, "folder", None):
        OUT = Path(a.folder)
    lembar = pd.read_excel(OUT / "lembar_recall.xlsx", sheet_name="Lembar", dtype=str).fillna("")
    kunci = pd.read_csv(OUT / "kunci_recall.csv", dtype=str, encoding="utf-8-sig")
    info = json.loads((OUT / "ukuran_strata.json").read_text(encoding="utf-8"))
    ukuran = info["ukuran"]
    d = kunci.merge(lembar[["No", "Kalimat", "Label"]], on="No")
    d["Label"] = d["Label"].str.strip()
    kosong = d[~d["Label"].isin(["0", "1"])]
    if len(kosong):
        print(f"{len(kosong)} rows are still unlabelled (No: {', '.join(kosong['No'].head(20))}...). Complete them first.")
        return
    d["y"] = d["Label"].astype(int)
    strata = sorted(d["Strata"].unique(), key=lambda x: (x != "C", x))
    lab = {s: d.loc[d["Strata"] == s, "y"].tolist() for s in strata}
    us = [s for s in strata if s != "C"]

    def rec_dari(p):
        tp = ukuran["C"] * p["C"]
        fn = sum(ukuran[s] * p[s] for s in us)
        return (tp / (tp + fn) if tp + fn else float("nan")), tp, fn

    p = {s: sum(v) / len(v) for s, v in lab.items()}
    rec, tp, fn = rec_dari(p)
    # 95% interval: Monte Carlo draws from the Jeffreys posterior Beta(k+0.5, n-k+0.5) of each stratum
    import random as _r
    rnd = _r.Random(a.seed)
    sim = sorted(rec_dari({s: rnd.betavariate(sum(v) + 0.5, len(v) - sum(v) + 0.5) for s, v in lab.items()})[0]
                 for _ in range(a.bootstrap))
    lo, hi = sim[int(0.025 * len(sim))], sim[int(0.975 * len(sim)) - 1]
    kc, nc = sum(lab["C"]), len(lab["C"])
    plo, phi = wilson(kc, nc)
    teks = []
    teks.append("HASIL CEK RECALL DAN PRESISI (tingkat kalimat)")
    teks.append("Ukuran strata: " + ", ".join(f"{s}={ukuran[s]:,}" for s in strata))
    for s in strata:
        teks.append(f"  {s}: {sum(lab[s])} dari {len(lab[s])} kalimat berlabel 1 (p = {p[s]:.3f})")
    teks.append(f"Presisi kalimat kandidat: {kc}/{nc} = {kc / nc:.1%} (95% CI Wilson {plo:.1%}-{phi:.1%})")
    teks.append(f"Perkiraan TP = {tp:,.0f}; perkiraan FN = {fn:,.0f}")
    teks.append(f"Perkiraan RECALL = {rec:.1%} (95% interval {lo:.1%}-{hi:.1%}; Monte Carlo Jeffreys, {a.bootstrap} ulangan)")
    if "n_cocok_domain" in info:
        teks.append("")
        teks.extend(baseline_kata_kunci(d, ukuran, info["n_cocok_domain"], a.bootstrap, a.seed))
    hasil = "\n".join(teks)
    (OUT / "hasil_recall.txt").write_text(hasil, encoding="utf-8")
    print(hasil)


def main():
    ap = argparse.ArgumentParser(description="Recall and precision of candidate extraction from a sentence sample")
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("sampel")
    s.add_argument("--segmen", required=True)
    s.add_argument("--dokumen", default=None)
    s.add_argument("--g0", default=None)
    s.add_argument("--g0-izinkan", default="Pass,Conditional Pass")
    s.add_argument("--kandidat", default=str(BASE / "output" / "tahap3" / "kandidat_risiko.csv"))
    s.add_argument("--n-kandidat", type=int, default=80)
    s.add_argument("--n-u1", type=int, default=60)
    s.add_argument("--n-u2", type=int, default=30)
    s.add_argument("--n-u3", type=int, default=30)
    s.add_argument("--seed", type=int, default=2026)
    h = sub.add_parser("hitung")
    h.add_argument("--bootstrap", type=int, default=20000)
    h.add_argument("--seed", type=int, default=2026)
    h.add_argument("--folder", default=None)
    a = ap.parse_args()
    cmd_sampel(a) if a.cmd == "sampel" else cmd_hitung(a)


if __name__ == "__main__":
    main()
