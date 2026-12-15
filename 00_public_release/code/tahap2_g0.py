#!/usr/bin/env python3
"""
tahap2_g0.py - Evidence qualification of each document (Section 2.2; Table 2)
=============================================================================
Scores every document in dokumen.csv (output of tahap1_extract_corpus_v25.py).

SCORE
-----
  Skor_G0 = 0.30*D1 + 0.30*D2 + 0.25*D3 + 0.15*D4          (0 - 1)

  D1 Source identity                             = mean(a, b, c)
       a  identifiable source/publisher: valid Publisher, or a valid Source_Name that is not merely the corpus name
       b  valid document title: Document_Title filled in (>= 5 characters) = 1; file name only = 0.5
       c  identity marker typical of the source type:
            news                              -> Media filled in
            primary/legal/normative document  -> Doc_Number or Issuer filled in
            scholarly publication             -> author or Publisher filled in
  D2 Text quality
       siap (ready) = 1 | siap_ocr = 1 (OCR >= 75) or 0.8 | perlu_review_ocr (OCR needs review) = 0.5; 0 if no segments
  D3 Provenance and date                         = 0.7*W + 0.3*I
       W  date: entered/verified manually = 1; publication year of a scholarly publication = 1;
                read from the document text = 0.9;
                guessed automatically (news dateline / page stamp) = 0.75; year only = 0.5; none = 0
       I  integrity: Hash_Raw_File and Source_File recorded = 1, otherwise 0
  D4 Consistency                                 = mean(k1, k2, k3)
       k1 no duplicate candidate (Dup_Candidate empty) = 1, otherwise 0.5
       k2 year of the date = Document_Year (when both exist) = 1, different = 0
       k3 plausible year (1990 - current year) = 1, unknown = 0.5, impossible = 0

  Critical conditions (without them a document is at most Conditional Pass): a = 1, W > 0, I = 1

  Status:
    Pass              score >= 0.80 and all critical conditions met
    Conditional Pass  score >= 0.60
    Rework            score <  0.60
  Not scored:
    Dikeluarkan_Duplikat   exact duplicate (NLP_Status = duplikat)
    Tidak_Masuk_NLP        not processable as text (tanpa_teks / gagal_ekstraksi / dikeluarkan_format /
                           perlu_konversi_doc / tabular_bukan_nlp)

MANUAL DECISIONS
----------------
  g0_kualifikasi.xlsx has the columns G0_Manual and Alasan_Manual (reason) for overriding the automatic
  status. G0_Final = G0_Manual when filled in, otherwise G0_Otomatis. Manual entries are keyed by
  Hash_Raw_File, so they are kept when the extraction is run again (even if Doc_ID changes).

Usage:
  python tahap2_g0.py --dokumen path/to/dokumen.csv
  -> output/tahap2/g0_kualifikasi.xlsx  (fill in G0_Manual where needed, save, run the same command again)
  Candidate extraction then uses only Pass and Conditional Pass documents:
  python tahap3_ekstraksi_kandidat.py ekstrak --segmen ... --dokumen ... --g0 output/tahap2/g0_kualifikasi.xlsx
"""
import argparse
import re
import time
from pathlib import Path

import pandas as pd

BASE = Path(__file__).resolve().parent
OUT_DEFAULT = BASE / "output" / "tahap2"

BOBOT = {"D1": 0.30, "D2": 0.30, "D3": 0.25, "D4": 0.15}
AMBANG_PASS, AMBANG_COND = 0.80, 0.60
OCR_BAIK = 75
KOSONG = {"", "-", "(isi manual)", "tidak tercantum", "bukan berita", "nan", "none", "n/a (teks digital)"}
DIPAKAI = ("siap", "siap_ocr", "perlu_review_ocr")
STATUS_SAH = ("Pass", "Conditional Pass", "Rework")


def ada(v):
    return str(v).strip().lower() not in KOSONG


def tahun_dari(s):
    m = re.match(r"^((?:19|20)\d{2})", str(s).strip())
    return int(m.group(1)) if m else None


def tanggal_penuh(s):
    return bool(re.match(r"^(19|20)\d{2}-\d{2}-\d{2}$", str(s).strip()))


def jenis_sumber(r):
    ef, corp = str(r.get("Evidence_Function", "")).lower(), str(r.get("Corpus_ID", "")).lower()
    if re.search(r"\bberita\b(?!\s+acara)", corp) or "contextual" in ef and ada(r.get("Media")):
        return "berita"
    if "scientific" in ef or "publikasi" in corp or "ilmiah" in corp:
        return "ilmiah"
    if str(r.get("Source_Type", "")).lower() == "primer" or any(k in ef for k in ("legal", "normative", "administrative", "empirical")):
        return "institusional"
    return "lainnya"


def nilai_g0(r, tahun_kini):
    # ---------------- D1 source identity
    a = 1 if (ada(r.get("Publisher")) or (ada(r.get("Source_Name")) and str(r.get("Source_Name")).strip() != str(r.get("Corpus_ID")).strip())) else 0
    judul = str(r.get("Document_Title", "")).strip()
    stem = re.sub(r"^\d+\.\s*", "", Path(str(r.get("Source_File", "")).replace("\\", "/")).stem).strip()
    if not (ada(judul) and len(judul) >= 5):
        b = 0
    elif judul.lower() == stem.lower() and "diisi manual" not in str(r.get("Catatan", "")).lower():
        b = 0.5                                   # title derived from the file name only
    else:
        b = 1
    js = jenis_sumber(r)
    if js == "berita":
        c = 1 if ada(r.get("Media")) else 0
    elif js == "institusional":
        c = 1 if (ada(r.get("Doc_Number")) or ada(r.get("Issuer"))) else 0
    elif js == "ilmiah":
        c = 1 if (ada(r.get("Penulis")) or ada(r.get("Publisher"))) else 0
    else:
        c = 1 if (ada(r.get("Issuer")) or ada(r.get("Publisher"))) else 0
    d1 = (a + b + c) / 3

    # ---------------- D2 text quality
    st = str(r.get("NLP_Status", "")).strip()
    try:
        ocr = float(r.get("OCR_Confidence"))
    except (TypeError, ValueError):
        ocr = None
    d2 = {"siap": 1.0, "perlu_review_ocr": 0.5}.get(st, 0.0)
    if st == "siap_ocr":
        d2 = 1.0 if (ocr is not None and ocr >= OCR_BAIK) else 0.8
    try:
        if int(float(r.get("Jumlah_Segmen") or 0)) <= 0:
            d2 = 0.0
    except ValueError:
        pass

    # ---------------- D3 provenance and date
    cat = str(r.get("Catatan", "")).lower()
    tp, dd = str(r.get("Tanggal_Publikasi", "")).strip(), str(r.get("Doc_Date", "")).strip()
    if tanggal_penuh(tp) and "diisi manual" in cat:
        w, w_ket = 1.0, "tanggal diisi manual"
    elif tanggal_penuh(tp) and ("tebakan otomatis" in cat or "pojok" in cat):
        w, w_ket = 0.75, "tanggal tebakan otomatis (perlu verifikasi)"
    elif tanggal_penuh(tp):
        w, w_ket = 0.9, "tanggal dari isi dokumen"
    elif tanggal_penuh(dd):
        w, w_ket = 0.9, "tanggal dari isi dokumen"
    elif tahun_dari(r.get("Document_Year")) and js == "ilmiah":
        w, w_ket = 1.0, "tahun terbit (memadai untuk publikasi ilmiah)"
    elif tahun_dari(r.get("Document_Year")):
        w, w_ket = 0.5, "hanya tahun"
    else:
        w, w_ket = 0.0, "tanpa waktu"
    i = 1 if (ada(r.get("Hash_Raw_File")) and ada(r.get("Source_File"))) else 0
    d3 = 0.7 * w + 0.3 * i

    # ---------------- D4 consistency
    k1 = 0.5 if ada(r.get("Dup_Candidate")) else 1.0
    th_tgl = tahun_dari(tp) or tahun_dari(dd)
    th_doc = tahun_dari(r.get("Document_Year"))
    k2 = (1.0 if th_tgl == th_doc else 0.0) if (th_tgl and th_doc) else 1.0
    th = th_doc or th_tgl
    k3 = 0.5 if th is None else (1.0 if 1990 <= th <= tahun_kini else 0.0)
    d4 = (k1 + k2 + k3) / 3

    skor = BOBOT["D1"] * d1 + BOBOT["D2"] * d2 + BOBOT["D3"] * d3 + BOBOT["D4"] * d4
    kritis = []
    if a == 0: kritis.append("sumber/penerbit tidak jelas")
    if w == 0: kritis.append("tanpa tanggal/tahun")
    if i == 0: kritis.append("hash/lokasi file tidak tercatat")
    if skor >= AMBANG_PASS and not kritis:
        g0 = "Pass"
    elif skor >= AMBANG_COND:
        g0 = "Conditional Pass"
    else:
        g0 = "Rework"
    perbaiki = []
    if a == 0: perbaiki.append("isi Publisher/Source_Name (penerbit, media, instansi, atau nama jurnal)")
    if b < 1: perbaiki.append("isi Document_Title yang sebenarnya")
    if c == 0: perbaiki.append({"berita": "isi Media", "institusional": "isi Doc_Number/Issuer",
                                "ilmiah": "isi Penulis/Publisher"}.get(js, "isi Issuer/Publisher"))
    if 0 < w <= 0.75: perbaiki.append("verifikasi/isi Tanggal_Publikasi di metadata_override.xlsx")
    if w == 0: perbaiki.append("isi Tanggal_Publikasi di metadata_override.xlsx")
    if d2 < 1: perbaiki.append("cek kualitas OCR")
    if k1 < 1: perbaiki.append(f"cek duplikat dengan {r.get('Dup_Candidate')}")
    if k2 == 0: perbaiki.append("tahun dokumen tidak konsisten dengan tanggal")
    return {"Jenis_Sumber": js, "a_Sumber": a, "b_Judul": b, "c_Penanda": c, "D1_Identitas": round(d1, 3),
            "D2_Kualitas_Teks": round(d2, 3), "W_Waktu": w, "Keterangan_Waktu": w_ket, "I_Integritas": i,
            "D3_Provenance": round(d3, 3), "k1_Duplikat": k1, "k2_Konsistensi_Tahun": k2, "k3_Tahun_Wajar": k3,
            "D4_Konsistensi": round(d4, 3), "Skor_G0": round(skor, 3), "Syarat_Kritis_Gagal": "; ".join(kritis),
            "G0_Otomatis": g0, "Saran_Perbaikan": "; ".join(perbaiki)}


def main():
    ap = argparse.ArgumentParser(description="Evidence qualification per document (Section 2.2)")
    ap.add_argument("--dokumen", required=True, help="dokumen.csv from tahap1_extract_corpus_v25.py")
    ap.add_argument("--output", default=str(OUT_DEFAULT))
    args = ap.parse_args()
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    f_out = out / "g0_kualifikasi.xlsx"
    tahun_kini = time.localtime().tm_year

    doc = pd.read_csv(args.dokumen, dtype=str, encoding="utf-8-sig").fillna("")
    manual = {}
    if f_out.exists():
        lama = pd.read_excel(f_out, sheet_name="G0", dtype=str).fillna("")
        for _, r in lama.iterrows():
            if r.get("G0_Manual", "").strip():
                manual[r["Hash_Raw_File"]] = (r["G0_Manual"].strip(), r.get("Alasan_Manual", ""), r.get("Penilai", ""))
    salah = {v[0] for v in manual.values() if v[0] not in STATUS_SAH}
    if salah:
        print(f"[WARNING] invalid G0_Manual entries ignored: {salah} (use: {', '.join(STATUS_SAH)})")

    rows = []
    for _, r in doc.iterrows():
        st = r.get("NLP_Status", "")
        dasar = {c: r.get(c, "") for c in ("Doc_ID", "Final_Doc_ID", "Corpus_ID", "Source_Type", "Evidence_Function",
                                            "Document_Title", "Source_Name", "Publisher", "Media", "Doc_Number", "Issuer",
                                            "Tanggal_Publikasi", "Document_Year", "NLP_Status", "OCR_Confidence",
                                            "Dup_Of", "Dup_Candidate", "Source_File", "Hash_Raw_File")}
        if st == "duplikat":
            hasil = {"G0_Otomatis": "Dikeluarkan_Duplikat", "Saran_Perbaikan": f"duplikat dari {r.get('Dup_Of')}"}
        elif st not in DIPAKAI:
            hasil = {"G0_Otomatis": "Tidak_Masuk_NLP", "Saran_Perbaikan": f"NLP_Status={st}"}
        else:
            hasil = nilai_g0(r, tahun_kini)
        m = manual.get(r.get("Hash_Raw_File", ""))
        g_man = m[0] if (m and m[0] in STATUS_SAH) else ""
        rows.append({**dasar, **hasil, "G0_Manual": g_man, "Alasan_Manual": m[1] if m else "", "Penilai": m[2] if m else "",
                     "G0_Final": g_man or hasil["G0_Otomatis"]})
    res = pd.DataFrame(rows)

    rumus = pd.DataFrame({"Komponen": [
        "Skor_G0 = 0,30*D1 + 0,30*D2 + 0,25*D3 + 0,15*D4",
        "D1 Identitas = rata-rata(a sumber jelas, b judul valid [nama file saja=0,5], c penanda khas: Media/No.Dokumen/Penulis)",
        "D2 Kualitas teks: siap=1; siap_ocr=1 (OCR>=75) atau 0,8; perlu_review_ocr=0,5; tanpa segmen=0",
        "D3 Provenance = 0,7*W + 0,3*I; W: manual=1, tahun terbit publikasi ilmiah=1, dari isi dokumen=0,9, tebakan otomatis=0,75, tahun saja=0,5, tidak ada=0; I: hash & file tercatat",
        "D4 Konsistensi = rata-rata(k1 bukan kandidat duplikat, k2 tahun konsisten, k3 tahun wajar 1990-sekarang)",
        "Syarat kritis: sumber jelas (a=1), ada waktu (W>0), integritas (I=1); bila gagal -> maksimal Conditional Pass",
        "Pass: Skor>=0,80 & syarat kritis terpenuhi | Conditional Pass: Skor>=0,60 | Rework: Skor<0,60",
        "G0_Final = G0_Manual (bila diisi) selain itu G0_Otomatis. Isi Alasan_Manual setiap kali menimpa.",
    ]})
    rekap = res["G0_Final"].value_counts().rename_axis("G0_Final").reset_index(name="Jumlah_Dokumen")
    rekap_korpus = res.pivot_table(index="Corpus_ID", columns="G0_Final", values="Doc_ID", aggfunc="count", fill_value=0)
    with pd.ExcelWriter(f_out, engine="openpyxl") as xw:
        res.to_excel(xw, sheet_name="G0", index=False)
        rekap.to_excel(xw, sheet_name="Rekap", index=False)
        rekap_korpus.to_excel(xw, sheet_name="Rekap_per_Korpus")
        rumus.to_excel(xw, sheet_name="Rumus", index=False)
        ws = xw.sheets["G0"]
        from openpyxl.styles import PatternFill
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.datavalidation import DataValidation
        cols = list(res.columns)
        cm = cols.index("G0_Manual") + 1
        L = get_column_letter(cm)
        dv = DataValidation(type="list", formula1='"' + ",".join(STATUS_SAH) + '"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{L}2:{L}{len(res) + 1}")
        kuning = PatternFill("solid", fgColor="FFF2CC")
        for j in (cm, cm + 1, cm + 2):
            ws.cell(row=1, column=j).fill = kuning
        warna = {"Pass": "C6EFCE", "Conditional Pass": "FFEB9C", "Rework": "FFC7CE"}
        cf = cols.index("G0_Final") + 1
        for i, v in enumerate(res["G0_Final"], start=2):
            if v in warna:
                ws.cell(row=i, column=cf).fill = PatternFill("solid", fgColor=warna[v])
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions
    print(f"Documents: {len(res)} | manual entries kept: {sum(1 for v in res['G0_Manual'] if v)}")
    print(rekap.to_string(index=False))
    print(f"\nSaved: {f_out}")
    print("Fill in G0_Manual (+ Alasan_Manual, Penilai) where you disagree, save, then run this command again.")


if __name__ == "__main__":
    main()
