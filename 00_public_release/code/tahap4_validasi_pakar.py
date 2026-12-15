"""
tahap4_validasi_pakar.py - Screening workbooks and screening agreement (Sections 2.6 and 3.2).

Each screener scores the eligible clusters from 1 (not appropriate) to 4 (highly appropriate) on five
criteria: semantic accuracy (K1), adequacy of source support (K2), domain relevance (K3), contextual
consistency (K4) and traceability (K5). The decision is derived from the scores by Excel formulas:
  Rework            any criterion scored 1
  Conditional Pass  no criterion scored 1 and at least one scored 2
  Pass              all criteria scored 3 or 4
Screeners only choose the scores from drop-down lists; the correction column is filled in only when a
criterion scored 2. Claims of residents, agencies and civil-society organisations are kept apart, by
provenance (column Klaim).

Commands:
  python tahap4_validasi_pakar.py buat  --pakar P1 --min-dok 2
  python tahap4_validasi_pakar.py buat  --pakar P2 --min-dok 2 --sampel 80
  python tahap4_validasi_pakar.py rekap --lembar output/tahap4/validasi_pakar/lembar_pakar_*.xlsx
  python tahap4_uji_semantik.py finalisasi --lembar output/tahap4/validasi_pakar/lembar_KONSENSUS.xlsx
"""
import argparse
import glob
import re
import sys
from collections import Counter
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.protection import SheetProtection

from sim_ontologi import Ontologi, parse_konsep

BASE = Path(__file__).resolve().parent
OUT_T4 = BASE / "output" / "tahap4"
OUT_DEFAULT = OUT_T4 / "validasi_pakar"

# ----------------------------------------------------------------------------- screening instrument
KRITERIA = [
    ("K1_Akurasi_Semantik", "Akurasi semantik",
     "Konsep Event / Source / Impact usulan sistem tepat menggambarkan Kalimat_Perwakilan.",
     ["Konsep salah / tidak menggambarkan peristiwa",
      "Sebagian konsep keliru -> isi kolom Koreksi_*",
      "Konsep tepat",
      "Konsep sangat tepat dan spesifik"]),
    ("K2_Dukungan_Sumber", "Dukungan sumber (source & cross-source)",
     "Bukti (jumlah dokumen, jenis sumber, kalimat) cukup mendukung bahwa peristiwa ini terjadi/diklaim.",
     ["Tidak didukung / bukti tidak relevan",
      "Bukti lemah (satu sumber, tidak langsung)",
      "Bukti memadai",
      "Bukti kuat / terkonfirmasi lintas jenis sumber"]),
    ("K3_Kesesuaian_Domain", "Kesesuaian domain",
     "Relevan sebagai risiko sosio-legal pengadaan tanah PSN (Bendungan Bener / Wadas).",
     ["Di luar domain",
      "Relevansi lemah / tidak langsung",
      "Relevan",
      "Sangat relevan / inti domain"]),
    ("K4_Konteks", "Kesesuaian konteks",
     "Waktu, lokasi, dan aktor konsisten; klaim warga/instansi/LSM tidak dicampur (provenance terjaga).",
     ["Konteks salah (waktu/lokasi/aktor keliru)",
      "Konteks sebagian keliru / klaim tercampur",
      "Konteks sesuai",
      "Konteks sangat jelas dan lengkap"]),
    ("K5_Konsistensi_Keterlacakan", "Konsistensi & keterlacakan",
     "Rantai Source -> Event -> Impact logis terhadap ontologi dan dapat ditelusuri ke dokumen sumber.",
     ["Tidak logis / tidak dapat ditelusuri",
      "Ada inkonsistensi minor / jejak kurang jelas",
      "Konsisten dan dapat ditelusuri",
      "Sangat konsisten, jejak bukti lengkap"]),
]
K_IDS = [k[0] for k in KRITERIA]
SKALA = (1, 2, 3, 4)
STATUS = ("Pass", "Conditional Pass", "Rework")
STATUS_KE_KEPUTUSAN = {"Pass": "Valid", "Conditional Pass": "Valid_dengan_Revisi", "Rework": "Tidak_Valid"}
BIDANG = ["Hukum agraria / pengadaan tanah", "Sosiologi / konflik agraria", "Teknik SDA / bendungan",
          "Manajemen risiko", "Pemerintahan / kebijakan publik", "Ontologi / rekayasa pengetahuan", "Lainnya"]

KOL_SISTEM = ["Klaster_ID", "Prioritas", "Label_Peristiwa", "Risk_Event_Konsep", "Periode", "Lokasi",
              "Jumlah_Dokumen", "Jenis_Sumber", "Risk_Source_Konsep", "Risk_Impact_Konsep", "Aktor_Konsep",
              "Respons_Konsep", "Impact_Status", "Klaim", "Contoh_Klaim_Tandingan", "Kalimat_Perwakilan"]
KOL_OTOMATIS = ["Status_G1", "Keputusan_Pakar", "Cek"]
KOL_KOREKSI = ["Koreksi_Event_Konsep", "Koreksi_Source_Konsep", "Koreksi_Impact_Konsep",
               "Koreksi_Impact_Status", "Gabung_Dengan_Klaster", "Catatan_Pakar"]

F_SISTEM = PatternFill("solid", fgColor="D9E1F2")
F_INPUT = PatternFill("solid", fgColor="FFF2CC")
F_AUTO = PatternFill("solid", fgColor="E2EFDA")
F_KOR = PatternFill("solid", fgColor="FCE4D6")
F_HIJAU = PatternFill("solid", fgColor="C6EFCE")
F_KUNING = PatternFill("solid", fgColor="FFEB9C")
F_MERAH = PatternFill("solid", fgColor="FFC7CE")
TEBAL = Font(bold=True)
GARIS = Border(*(Side(style="thin", color="BFBFBF"),) * 4)


def prioritas(r):
    dok = int(float(r.get("Jumlah_Dokumen") or 0))
    tri = int(float(r.get("Jumlah_Jenis_Sumber") or 0)) >= 2
    if dok >= 3 or tri:
        return "A"
    return "B" if dok == 2 else "C"


def status_dari_skor(sk):
    """Same rule as the Excel formulas. sk = list of 5 scores (int), possibly containing None."""
    if any(s is None for s in sk):
        return ""
    if any(s == 1 for s in sk):
        return "Rework"
    if any(s == 2 for s in sk):
        return "Conditional Pass"
    return "Pass"


# ----------------------------------------------------------------------------- command: buat
def _siapkan_klaster(path, min_dok):
    kl = pd.read_csv(path, dtype=str, encoding="utf-8-sig").fillna("")
    kl["Prioritas"] = [prioritas(r) for _, r in kl.iterrows()]
    kl["Periode"] = [a if a == b else f"{a} s.d. {b}" for a, b in zip(kl["Periode_Awal"], kl["Periode_Akhir"])]
    kl["_dok"] = pd.to_numeric(kl["Jumlah_Dokumen"], errors="coerce").fillna(0).astype(int)
    kl = kl[kl["_dok"] >= min_dok]
    kl = kl.sort_values(["Prioritas", "_dok"], ascending=[True, False])
    for c in KOL_SISTEM:
        if c not in kl.columns:
            kl[c] = ""
    return kl


def _sheet_daftar(wb, o, kl):
    ws = wb.create_sheet("Daftar")
    cab = {"Peristiwa_Risiko": "Event", "Sumber_Risiko": "Source", "Dampak_Risiko": "Impact"}
    kolom = {"Skor": list(SKALA), "Event": [], "Source": [], "Impact": [],
             "Impact_Status": ["Observed", "Potential"], "Klaster": list(kl["Klaster_ID"]), "Bidang": BIDANG}
    for c in o.kelas:
        k = cab.get(o.cabang(c))
        if k and c != o.cabang(c):
            kolom[k].append(c)
    ref = {}
    for j, (nama, isi) in enumerate(kolom.items(), start=1):
        L = get_column_letter(j)
        ws.cell(row=1, column=j, value=nama).font = TEBAL
        for i, v in enumerate(isi, start=2):
            ws.cell(row=i, column=j, value=v)
        ref[nama] = f"Daftar!${L}$2:${L}${max(2, len(isi) + 1)}"
    # table of concepts with their labels, for the screeners
    j0 = len(kolom) + 2
    for j, h in enumerate(("Konsep_ID", "Label", "Cabang"), start=j0):
        ws.cell(row=1, column=j, value=h).font = TEBAL
    for i, c in enumerate(o.kelas, start=2):
        ws.cell(row=i, column=j0, value=c)
        ws.cell(row=i, column=j0 + 1, value=o.label(c))
        ws.cell(row=i, column=j0 + 2, value=o.cabang(c) or "")
    for j in range(1, j0 + 3):
        ws.column_dimensions[get_column_letter(j)].width = 30
    ws.protection.sheet = True
    return ref


def _sheet_identitas(wb, nama, n, ref):
    ws = wb.active
    ws.title = "Identitas"
    baris = [("IDENTITAS VALIDATOR (diisi sekali)", None),
             ("Nama", nama or ""), ("Instansi", ""), ("Bidang keahlian", ""), ("Pengalaman (tahun)", ""),
             ("Tanggal penilaian", date.today().isoformat()), ("", None),
             ("PROGRES (otomatis)", None),
             ("Klaster dinilai", None), ("Total klaster", n), ("Persen selesai", None),
             ("Pass", None), ("Conditional Pass", None), ("Rework", None), ("Perlu dicek (kolom Cek)", None)]
    for i, (k, v) in enumerate(baris, start=1):
        ws.cell(row=i, column=1, value=k)
        if v is not None:
            ws.cell(row=i, column=2, value=v)
    for r in (1, 8):
        ws.cell(row=r, column=1).font = Font(bold=True, size=12)
    rng = f"Validasi!$Q$2:$Q${n + 1}"  # column Status_G1 (reset in _sheet_validasi if it differs)
    ws["B9"] = f'=COUNTIF({rng},"?*")'
    ws["B11"] = "=IF(B10=0,0,B9/B10)"
    ws["B11"].number_format = "0.0%"
    ws["B12"] = f'=COUNTIF({rng},"Pass")'
    ws["B13"] = f'=COUNTIF({rng},"Conditional Pass")'
    ws["B14"] = f'=COUNTIF({rng},"Rework")'
    for r in range(2, 7):
        ws.cell(row=r, column=2).fill = F_INPUT
        ws.cell(row=r, column=2).border = GARIS
    dv = DataValidation(type="list", formula1=ref["Bidang"], allow_blank=True, showErrorMessage=False)
    ws.add_data_validation(dv)
    dv.add("B4")
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 45
    ws["D2"] = "Isi sel kuning. Lanjut ke sheet 'Petunjuk' lalu 'Validasi'."
    ws["D2"].font = Font(italic=True, color="7F7F7F")
    return ws


def _sheet_validasi(wb, kl, ref):
    ws = wb.create_sheet("Validasi")
    header = KOL_SISTEM + K_IDS + KOL_OTOMATIS + KOL_KOREKSI
    col = {h: j for j, h in enumerate(header, start=1)}
    L = {h: get_column_letter(j) for h, j in col.items()}
    n = len(kl)
    akhir = n + 1
    for h, j in col.items():
        c = ws.cell(row=1, column=j, value=h)
        c.font = TEBAL
        c.alignment = Alignment(wrap_text=True, vertical="center")
        c.fill = F_SISTEM if h in KOL_SISTEM else F_INPUT if h in K_IDS else F_AUTO if h in KOL_OTOMATIS else F_KOR
    k1, k5 = L[K_IDS[0]], L[K_IDS[-1]]
    for i, (_, r) in enumerate(kl.iterrows(), start=2):
        for h in KOL_SISTEM:
            v = r[h]
            if h == "Jumlah_Dokumen":
                v = int(r["_dok"])
            c = ws.cell(row=i, column=col[h], value=v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        rg = f"{k1}{i}:{k5}{i}"
        ws.cell(row=i, column=col["Status_G1"],
                value=f'=IF(COUNT({rg})<5,"",IF(COUNTIF({rg},1)>0,"Rework",'
                      f'IF(COUNTIF({rg},2)>0,"Conditional Pass","Pass")))')
        s = f'{L["Status_G1"]}{i}'
        ws.cell(row=i, column=col["Keputusan_Pakar"],
                value=f'=IF({s}="","",IF({s}="Pass","Valid",IF({s}="Rework","Tidak_Valid","Valid_dengan_Revisi")))')
        kor = "&".join(f"{L[c]}{i}" for c in ("Koreksi_Event_Konsep", "Koreksi_Source_Konsep", "Koreksi_Impact_Konsep"))
        ws.cell(row=i, column=col["Cek"],
                value=f'=IF(AND(COUNT({rg})>0,COUNT({rg})<5),"Skor belum lengkap",'
                      f'IF(AND({L[K_IDS[0]]}{i}<=2,{L[K_IDS[0]]}{i}<>"",LEN({kor})=0),"Isi Koreksi konsep",""))')
        ws.row_dimensions[i].height = 75
        for h in K_IDS + KOL_KOREKSI:
            ws.cell(row=i, column=col[h]).border = GARIS

    # drop-down lists
    def dv_list(ref_, kolom, strict=True, prompt=None):
        dv = DataValidation(type="list", formula1=ref_, allow_blank=True, showErrorMessage=strict)
        if strict:
            dv.error, dv.errorTitle = "Pilih dari daftar.", "Nilai tidak sah"
        if prompt:
            dv.prompt, dv.promptTitle, dv.showInputMessage = prompt[1], prompt[0], True
        ws.add_data_validation(dv)
        dv.add(f"{L[kolom]}2:{L[kolom]}{akhir}")
    for kid, nama, ket, desk in KRITERIA:
        dv_list('"1,2,3,4"', kid, prompt=(nama[:32], (ket + " 1=" + desk[0] + "; 2=" + desk[1] + "; 3=" + desk[2]
                                                        + "; 4=" + desk[3])[:255]))
    dv_list(ref["Event"], "Koreksi_Event_Konsep", strict=False)
    dv_list(ref["Source"], "Koreksi_Source_Konsep", strict=False, prompt=("Koreksi Source", "Pilih, atau ketik beberapa ID dipisah ;"))
    dv_list(ref["Impact"], "Koreksi_Impact_Konsep", strict=False, prompt=("Koreksi Impact", "Pilih, atau ketik beberapa ID dipisah ;"))
    dv_list(ref["Impact_Status"], "Koreksi_Impact_Status")
    dv_list(ref["Klaster"], "Gabung_Dengan_Klaster", strict=False,
            prompt=("Gabung klaster", "Isi bila klaster ini peristiwa yang SAMA dengan klaster lain."))
    # conditional formatting of the status
    rs = f'{L["Status_G1"]}2:{L["Status_G1"]}{akhir}'
    for teks, fill in (("Pass", F_HIJAU), ("Conditional Pass", F_KUNING), ("Rework", F_MERAH)):
        ws.conditional_formatting.add(rs, CellIsRule(operator="equal", formula=[f'"{teks}"'], fill=fill))
    rc = f'{L["Cek"]}2:{L["Cek"]}{akhir}'
    ws.conditional_formatting.add(rc, FormulaRule(formula=[f'LEN({L["Cek"]}2)>0'], fill=F_MERAH))
    rk = f"{k1}2:{k5}{akhir}"
    ws.conditional_formatting.add(rk, CellIsRule(operator="equal", formula=["1"], fill=F_MERAH))
    ws.conditional_formatting.add(rk, CellIsRule(operator="equal", formula=["2"], fill=F_KUNING))
    lebar = {"Kalimat_Perwakilan": 80, "Klaim": 30, "Contoh_Klaim_Tandingan": 40, "Jenis_Sumber": 22,
             "Risk_Source_Konsep": 26, "Risk_Impact_Konsep": 26, "Aktor_Konsep": 22, "Respons_Konsep": 20,
             "Label_Peristiwa": 20, "Risk_Event_Konsep": 24, "Periode": 22, "Catatan_Pakar": 35,
             "Status_G1": 15, "Keputusan_Pakar": 18, "Cek": 18}
    for h, j in col.items():
        ws.column_dimensions[get_column_letter(j)].width = lebar.get(h, 12 if h in K_IDS else 16)
    ws.row_dimensions[1].height = 45
    ws.freeze_panes = ws.cell(row=2, column=col["Label_Peristiwa"] + 1)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(header))}{akhir}"
    # protection: only the input columns can be edited (no password)
    from openpyxl.styles import Protection
    for h in K_IDS + KOL_KOREKSI:
        for i in range(2, akhir + 1):
            ws.cell(row=i, column=col[h]).protection = Protection(locked=False)
    ws.protection = SheetProtection(sheet=True, autoFilter=False, sort=False, formatColumns=False,
                                    formatRows=False, selectLockedCells=False, selectUnlockedCells=False)
    return ws, L


def _sheet_petunjuk(wb, n, n_prior):
    ws = wb.create_sheet("Petunjuk")
    teks = [
        "PETUNJUK VALIDASI PAKAR - GATE G1 (Tahap 4: Semantic Validation & Gate G1)",
        "",
        f"Anda menilai {n} klaster peristiwa risiko hasil ekstraksi NLP. Satu baris = satu klaster (jenis peristiwa sama, waktu berdekatan, lokasi sama).",
        f"Urutan: prioritas A (>= 3 dokumen atau terkonfirmasi lintas jenis sumber) = {n_prior['A']}, B (2 dokumen) = {n_prior['B']}, C (1 dokumen) = {n_prior['C']}.",
        "",
        "YANG ANDA ISI (kolom kuning) - hanya 5 dropdown per baris:",
        "  K1..K5 : pilih skor 1-4 (lihat sheet 'Instrumen' untuk deskripsi tiap skor).",
        "",
        "YANG TERISI OTOMATIS (kolom hijau):",
        "  Status_G1       : Rework bila ada skor 1; Conditional Pass bila ada skor 2; Pass bila semua skor >= 3.",
        "  Keputusan_Pakar : Pass -> Valid; Conditional Pass -> Valid_dengan_Revisi; Rework -> Tidak_Valid.",
        "  Cek             : peringatan bila skor belum lengkap atau K1 <= 2 tanpa koreksi konsep.",
        "",
        "OPSIONAL (kolom oranye) - isi HANYA bila perlu:",
        "  Koreksi_Event/Source/Impact_Konsep : bila K1 = 2, pilih konsep yang benar (dropdown; boleh ketik beberapa ID dipisah ;).",
        "  Koreksi_Impact_Status              : bila status Observed/Potential usulan sistem keliru.",
        "  Gabung_Dengan_Klaster              : bila klaster ini peristiwa yang SAMA dengan klaster lain.",
        "  Catatan_Pakar                      : alasan singkat, terutama untuk skor 1.",
        "",
        "CATATAN METODOLOGIS:",
        "  - Kolom biru adalah usulan sistem (terkunci). Status G1 usulan sistem sengaja TIDAK ditampilkan agar penilaian independen.",
        "  - Klaim warga, instansi, dan LSM dicatat terpisah (kolom Klaim, Contoh_Klaim_Tandingan). Klaim yang saling bertentangan",
        "    BUKAN alasan Rework; nilai apakah klaim tersebut tercatat sesuai sumbernya (K4).",
        "  - Isi lembar secara mandiri (tanpa berdiskusi dengan validator lain) agar kesepakatan antar-pakar dapat dihitung.",
        "  - Seluruh kalimat anggota klaster: klaster_anggota.csv + uji_semantik.csv (kolom Klaster_ID / Candidate_ID).",
        "  - Sheet terkunci tanpa password (Review > Unprotect Sheet) hanya bila benar-benar perlu.",
        "",
        "Setelah selesai: simpan file (Ctrl+S) dan kirim kembali ke peneliti.",
    ]
    for i, t in enumerate(teks, start=1):
        ws.cell(row=i, column=1, value=t)
    ws["A1"].font = Font(bold=True, size=13)
    for r in (6, 9, 14, 20):
        ws.cell(row=r, column=1).font = TEBAL
    ws.column_dimensions["A"].width = 150


def _sheet_instrumen(wb):
    ws = wb.create_sheet("Instrumen")
    hdr = ["Kode", "Kriteria (fokus G1 proposal)", "Pertanyaan penilaian", "Skor 1", "Skor 2", "Skor 3", "Skor 4"]
    for j, h in enumerate(hdr, start=1):
        c = ws.cell(row=1, column=j, value=h)
        c.font, c.fill = TEBAL, F_SISTEM
    for i, (kid, nama, ket, desk) in enumerate(KRITERIA, start=2):
        for j, v in enumerate([kid, nama, ket] + desk, start=1):
            c = ws.cell(row=i, column=j, value=v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = GARIS
        ws.row_dimensions[i].height = 60
    r = len(KRITERIA) + 3
    for k, v in (("Aturan status", "Rework = ada skor 1 | Conditional Pass = tidak ada skor 1, ada skor 2 | Pass = semua skor 3-4"),
                 ("Skor relevan (CVI)", "Skor 3-4 = memenuhi kriteria; skor 1-2 = belum memenuhi")):
        ws.cell(row=r, column=1, value=k).font = TEBAL
        ws.cell(row=r, column=2, value=v)
        r += 1
    for j, w in enumerate((28, 26, 45, 26, 26, 26, 26), start=1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.protection.sheet = True


def buat_workbook(o, kl, path, nama=""):
    wb = Workbook()
    _sheet_identitas(wb, nama, len(kl), {"Bidang": "Daftar!$G$2:$G$8"})
    _sheet_petunjuk(wb, len(kl), Counter(kl["Prioritas"]))
    _sheet_instrumen(wb)
    ref = _sheet_daftar(wb, o, kl)
    _, L = _sheet_validasi(wb, kl, ref)
    # link the progress counter to the actual Status_G1 and Cek columns
    idn = wb["Identitas"]
    n = len(kl)
    rs = f'Validasi!${L["Status_G1"]}$2:${L["Status_G1"]}${n + 1}'
    rc = f'Validasi!${L["Cek"]}$2:${L["Cek"]}${n + 1}'
    idn["B9"] = f'=COUNTIF({rs},"?*")'
    idn["B12"] = f'=COUNTIF({rs},"Pass")'
    idn["B13"] = f'=COUNTIF({rs},"Conditional Pass")'
    idn["B14"] = f'=COUNTIF({rs},"Rework")'
    idn["B15"] = f'=COUNTIF({rc},"?*")'
    idn.data_validations.dataValidation[0].sqref = "B4"
    idn.data_validations.dataValidation[0].formula1 = ref["Bidang"]
    wb._sheets = [wb[n] for n in ("Identitas", "Validasi", "Petunjuk", "Instrumen", "Daftar")]
    wb.active = wb.sheetnames.index("Identitas")
    wb.save(path)


def cmd_buat(args):
    o = Ontologi(args.ontologi)
    kl = _siapkan_klaster(args.klaster, args.min_dok)
    if kl.empty:
        sys.exit("No clusters found. Run first: python tahap4_uji_semantik.py uji")
    if args.sampel and args.sampel < len(kl):
        # stratified random sample by priority (proportional), fixed seed -> reproducible
        frac = args.sampel / len(kl)
        bag = [g.sample(n=max(1, round(len(g) * frac)), random_state=args.seed) for _, g in kl.groupby("Prioritas")]
        kl = pd.concat(bag).sort_values(["Prioritas", "_dok"], ascending=[True, False])
        print(f"Stratified sample: {len(kl)} clusters (seed {args.seed}) for the agreement test")
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    nama = args.pakar or ["TEMPLATE"]
    for i, nm in enumerate(nama, start=1):
        kode = re.sub(r"[^\w]+", "_", nm).strip("_") or f"P{i}"
        p = out / f"lembar_pakar_{kode}.xlsx"
        buat_workbook(o, kl, p, "" if nm == "TEMPLATE" else nm)
        print(f"  -> {p}")
    pr = Counter(kl["Prioritas"])
    print(f"{len(kl)} clusters (A={pr['A']}, B={pr['B']}, C={pr['C']}); screeners fill in 5 drop-down lists per row.")
    print("When all workbooks are back: python tahap4_validasi_pakar.py rekap --lembar "
          f"{out / 'lembar_pakar_*.xlsx'}")


# ----------------------------------------------------------------------------- statistics
def aiken_v(skor, lo=1, c=4):
    s = [x - lo for x in skor]
    return sum(s) / (len(s) * (c - 1))


def aiken_p(skor, lo=1, c=4):
    """Exact right-tailed p: P(V >= V_obs) when n raters give uniformly random scores (Aiken, 1985)."""
    n = len(skor)
    dist = {0: 1}
    for _ in range(n):
        baru = Counter()
        for s, f in dist.items():
            for k in range(c):
                baru[s + k] += f
        dist = baru
    obs = sum(x - lo for x in skor)
    return sum(f for s, f in dist.items() if s >= obs) / c ** n


def cohen_kappa(a, b):
    n = len(a)
    po = sum(x == y for x, y in zip(a, b)) / n
    ca, cb = Counter(a), Counter(b)
    pe = sum(ca[k] * cb[k] for k in set(a) | set(b)) / n ** 2
    return (1.0 if po == 1 else 0.0) if pe == 1 else (po - pe) / (1 - pe), po


def fleiss_kappa(baris, kat):
    n = len(baris[0])
    N = len(baris)
    pj = [sum(r.count(k) for r in baris) / (N * n) for k in kat]
    Pi = [(sum(r.count(k) ** 2 for k in kat) - n) / (n * (n - 1)) for r in baris]
    Pb, Pe = sum(Pi) / N, sum(p * p for p in pj)
    return 1.0 if Pe == 1 else (Pb - Pe) / (1 - Pe)


def tafsir(k):
    for b, t in ((0, "buruk"), (0.2, "lemah"), (0.4, "cukup"), (0.6, "sedang"), (0.8, "kuat")):
        if k <= b:
            return t
    return "hampir sempurna"


def baca_lembar(p):
    wb = load_workbook(p, data_only=False)
    idn = wb["Identitas"]
    nama = str(idn["B2"].value or "").strip() or Path(p).stem.replace("lembar_pakar_", "")
    ws = wb["Validasi"]
    hdr = [c.value for c in ws[1]]
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        d = dict(zip(hdr, r))
        if not d.get("Klaster_ID"):
            continue
        sk = []
        for k in K_IDS:
            v = d.get(k)
            try:
                v = int(float(v)) if v not in (None, "") else None
            except ValueError:
                v = None
            sk.append(v if v in SKALA else None)
        rec = {"Klaster_ID": d["Klaster_ID"], "Pakar": nama, **dict(zip(K_IDS, sk)),
               "Status_G1": status_dari_skor(sk)}
        for c in KOL_KOREKSI:
            rec[c] = str(d.get(c) or "").strip()
        rows.append(rec)
    return nama, pd.DataFrame(rows), {k: str(idn[f"B{i}"].value or "") for k, i in
                                      (("Instansi", 3), ("Bidang", 4), ("Pengalaman", 5), ("Tanggal", 6))}


# ----------------------------------------------------------------------------- command: rekap
def _konsensus_teks(nilai, n_pakar):
    isi = [v for v in nilai if v]
    if not isi:
        return "", ""
    c = Counter(";".join(sorted(parse_konsep(v.replace(",", ";")))) for v in isi)
    top, f = c.most_common(1)[0]
    if f >= max(1, (n_pakar + 1) // 2) or n_pakar == 1:
        return top, ""
    return "", " | ".join(sorted(set(isi)))


def cmd_rekap(args):
    paths = sorted({p for pola in args.lembar for p in glob.glob(pola)})
    paths = [p for p in paths if "KONSENSUS" not in p.upper() and "TEMPLATE" not in p.upper()]
    if not paths:
        sys.exit("No screening workbooks found.")
    data, meta = [], []
    for p in paths:
        nm, df, idt = baca_lembar(p)
        data.append(df)
        meta.append({"Pakar": nm, "File": Path(p).name, **idt,
                     "Klaster_dinilai": int((df["Status_G1"] != "").sum()), "Total": len(df)})
        print(f"  {nm}: {meta[-1]['Klaster_dinilai']}/{len(df)} clusters complete")
    semua = pd.concat(data, ignore_index=True)
    pakar = [m["Pakar"] for m in meta]
    if len(set(pakar)) < len(pakar):
        sys.exit(f"Duplicate screener name in the Identitas sheet: {pakar}. Correct cell B2.")
    n = len(pakar)
    lengkap = semua[semua["Status_G1"] != ""]
    jml = lengkap.groupby("Klaster_ID")["Pakar"].nunique()
    id_ok = set(jml[jml == n].index)          # assessed by ALL screeners -> basis for kappa
    dl = lengkap                              # all clusters assessed by at least one screener -> consensus and screened instances
    dk = lengkap[lengkap["Klaster_ID"].isin(id_ok)]
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    kl = pd.read_csv(args.klaster, dtype=str, encoding="utf-8-sig").fillna("")
    kl_by = kl.set_index("Klaster_ID")

    # --- per cluster: Aiken's V, I-CVI, status
    per = []
    for kid, g in dl.groupby("Klaster_ID"):
        r = {"Klaster_ID": kid, "Label_Peristiwa": kl_by.loc[kid, "Label_Peristiwa"] if kid in kl_by.index else "",
             "Jumlah_Dokumen": kl_by.loc[kid, "Jumlah_Dokumen"] if kid in kl_by.index else "",
             "G1_Usulan_Sistem": kl_by.loc[kid, "G1_Usulan_Klaster"] if kid in kl_by.index else ""}
        for k in K_IDS:
            sk = list(g[k])
            r[f"{k}_V"] = round(aiken_v(sk), 3)
            r[f"{k}_p"] = round(aiken_p(sk), 4)
            r[f"{k}_ICVI"] = round(sum(s >= 3 for s in sk) / len(sk), 3)
        r["Jumlah_Penilai"] = len(g)
        r["V_rata"] = round(sum(r[f"{k}_V"] for k in K_IDS) / len(K_IDS), 3)
        st = dict(zip(g["Pakar"], g["Status_G1"]))
        r.update({f"Status_{p}": st.get(p, "") for p in pakar})
        cnt = Counter(st.values())
        top, f = cnt.most_common(1)[0]
        mayor = top if f > len(st) / 2 else ""
        urut = {"Rework": 0, "Conditional Pass": 1, "Pass": 2}
        r["Status_Konsensus"] = mayor or min(st.values(), key=urut.get)
        alasan = []
        if not mayor and len(st) > 1:
            alasan.append("tidak ada mayoritas")
        if "Pass" in cnt and "Rework" in cnt:
            alasan.append("Pass vs Rework")
        r["Perlu_Adjudikasi"] = "Ya" if alasan else ""
        r["Alasan_Adjudikasi"] = "; ".join(alasan)
        per.append(r)
    per = pd.DataFrame(per)
    if per.empty:
        sys.exit("No cluster has yet been fully assessed by ALL screeners.")

    # --- summary per criterion
    rk = []
    pv = per[per["Jumlah_Penilai"] == n]      # content validity is computed on the clusters assessed by all screeners
    if pv.empty:
        pv = per
    for kid, nama, *_ in KRITERIA:
        icvi = pv[f"{kid}_ICVI"]
        rk.append({"Kriteria": kid, "Nama": nama, "Aiken_V_rata": round(pv[f"{kid}_V"].mean(), 3),
                   "Pct_klaster_V_signifikan(p<.05)": round((pv[f"{kid}_p"] < 0.05).mean() * 100, 1),
                   "S_CVI_Ave": round(icvi.mean(), 3), "S_CVI_UA": round((icvi == 1).mean(), 3),
                   "Pct_klaster_ICVI_memadai": round((icvi >= (1.0 if n <= 5 else 0.78)).mean() * 100, 1)})
    rk = pd.DataFrame(rk)

    # --- agreement between screeners
    kp = []
    if n >= 2 and len(id_ok) < 2:
        print("[WARNING] fewer than 2 clusters assessed by all screeners -> kappa not computed")
    if n >= 2 and len(id_ok) >= 2:
        wide = dk.pivot(index="Klaster_ID", columns="Pakar", values="Status_G1")[pakar]
        for a in range(n):
            for b in range(a + 1, n):
                k, po = cohen_kappa(list(wide[pakar[a]]), list(wide[pakar[b]]))
                kp.append({"Objek": "Status_G1", "Statistik": f"Cohen {pakar[a]} vs {pakar[b]}",
                           "Nilai": round(k, 3), "Tafsir": tafsir(k), "Persetujuan_%": round(po * 100, 1)})
        if n >= 3:
            fk = fleiss_kappa([list(r) for r in wide.values], list(STATUS))
            kp.append({"Objek": "Status_G1", "Statistik": f"Fleiss ({n} pakar)", "Nilai": round(fk, 3),
                       "Tafsir": tafsir(fk), "Persetujuan_%": round((wide.nunique(axis=1) == 1).mean() * 100, 1)})
        for k in K_IDS:
            w = dk.pivot(index="Klaster_ID", columns="Pakar", values=k)[pakar]
            biner = (w >= 3).replace({True: "memenuhi", False: "belum"})
            if n >= 3:
                v = fleiss_kappa([list(r) for r in biner.values], ["memenuhi", "belum"])
                lab = f"Fleiss ({n} pakar), skor>=3"
            else:
                v, _ = cohen_kappa(list(biner[pakar[0]]), list(biner[pakar[1]]))
                lab = "Cohen, skor>=3"
            kp.append({"Objek": k, "Statistik": lab, "Nilai": round(v, 3), "Tafsir": tafsir(v),
                       "Persetujuan_%": round((biner.nunique(axis=1) == 1).mean() * 100, 1)})
    kp = pd.DataFrame(kp)

    # --- rule-based suggestion vs screeners
    sv = pd.crosstab(per["G1_Usulan_Sistem"], per["Status_Konsensus"], margins=True, margins_name="Total")

    # --- consensus sheet (input of tahap4_uji_semantik.py finalisasi)
    kons = []
    for _, r in per.iterrows():
        g = dl[dl["Klaster_ID"] == r["Klaster_ID"]]
        d = {"Klaster_ID": r["Klaster_ID"], "Label_Peristiwa": r["Label_Peristiwa"],
             "Jumlah_Dokumen": r["Jumlah_Dokumen"],
             "Status_per_Pakar": " | ".join(f"{p}:{r[f'Status_{p}']}" for p in pakar if r[f'Status_{p}']),
             "Status_Konsensus": r["Status_Konsensus"], "Perlu_Adjudikasi": r["Perlu_Adjudikasi"],
             "Alasan_Adjudikasi": r["Alasan_Adjudikasi"],
             "Keputusan_Pakar": STATUS_KE_KEPUTUSAN[r["Status_Konsensus"]]}
        usulan = []
        for c in KOL_KOREKSI[:-1]:
            v, minor = _konsensus_teks(list(g[c]), len(g))
            d[c] = v
            if minor:
                usulan.append(f"{c}: {minor}")
        cat = [f"{p}: {t}" for p, t in zip(g["Pakar"], g["Catatan_Pakar"]) if t]
        d["Nama_Pakar"] = "; ".join(g["Pakar"])
        d["Catatan_Pakar"] = " || ".join(cat + ([f"Usulan koreksi minoritas -> {'; '.join(usulan)}"] if usulan else []))
        kons.append(d)
    kons = pd.DataFrame(kons)
    kons = kons.sort_values(["Perlu_Adjudikasi", "Jumlah_Dokumen"], ascending=[False, False],
                            key=lambda s: s if s.name == "Perlu_Adjudikasi" else pd.to_numeric(s, errors="coerce"))
    p_kons = out / "lembar_KONSENSUS.xlsx"
    with pd.ExcelWriter(p_kons, engine="openpyxl") as xw:
        kons.to_excel(xw, sheet_name="Validasi", index=False)
        ws = xw.sheets["Validasi"]
        cols = list(kons.columns)
        Lk = get_column_letter(cols.index("Keputusan_Pakar") + 1)
        dv = DataValidation(type="list", formula1='"Valid,Valid_dengan_Revisi,Tidak_Valid"', allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(f"{Lk}2:{Lk}{len(kons) + 1}")
        La = get_column_letter(cols.index("Perlu_Adjudikasi") + 1)
        ws.conditional_formatting.add(f"A2:{get_column_letter(len(cols))}{len(kons) + 1}",
                                      FormulaRule(formula=[f'${La}2="Ya"'], fill=F_KUNING))
        for j, c in enumerate(cols, start=1):
            ws.column_dimensions[get_column_letter(j)].width = 50 if c in ("Catatan_Pakar", "Status_per_Pakar") else 18
            ws.cell(row=1, column=j).fill = F_INPUT if c == "Keputusan_Pakar" or c.startswith("Koreksi") or c == "Gabung_Dengan_Klaster" else F_SISTEM
        ws.freeze_panes = "B2"
        pd.DataFrame({"Petunjuk": [
            "Baris kuning (Perlu_Adjudikasi = Ya) dibahas bersama pakar, lalu ubah Keputusan_Pakar / Koreksi_* bila perlu.",
            "Baris lain sudah konsensus mayoritas -> tidak perlu disentuh.",
            "Status_Konsensus: mayoritas; bila tidak ada mayoritas dipilih status paling konservatif (Rework > Conditional > Pass).",
            "Koreksi_*: diambil bila diusulkan oleh >= separuh pakar; usulan minoritas dicatat di Catatan_Pakar.",
            "Lalu jalankan: python tahap4_uji_semantik.py finalisasi --lembar <file ini>",
        ]}).to_excel(xw, sheet_name="Petunjuk", index=False)

    # --- save the summary
    p_rek = out / "rekap_validitas_pakar.xlsx"
    with pd.ExcelWriter(p_rek, engine="openpyxl") as xw:
        pd.DataFrame(meta).to_excel(xw, sheet_name="Validator", index=False)
        rk.to_excel(xw, sheet_name="Validitas_Kriteria", index=False)
        kp.to_excel(xw, sheet_name="Kesepakatan", index=False)
        sv.to_excel(xw, sheet_name="Sistem_vs_Pakar")
        per.to_excel(xw, sheet_name="Per_Klaster", index=False)
        per[per["Perlu_Adjudikasi"] == "Ya"].to_excel(xw, sheet_name="Adjudikasi", index=False)
    st = Counter(per["Status_Konsensus"])
    lines = [
        f"VALIDASI PAKAR - GATE G1 | {date.today()}",
        f"Validator: {n} ({', '.join(pakar)}) | klaster dinilai: {len(per)} | dinilai semua pakar (dasar kappa): {len(id_ok)}",
        f"Status konsensus: Pass {st['Pass']} | Conditional Pass {st['Conditional Pass']} | Rework {st['Rework']}",
        f"Perlu adjudikasi: {(per['Perlu_Adjudikasi'] == 'Ya').sum()}",
        "", "Validitas per kriteria (Aiken V; S-CVI):", rk.to_string(index=False),
    ]
    if not kp.empty:
        lines += ["", "Kesepakatan antar-pakar:", kp.to_string(index=False)]
    lines += ["", "G1 usulan sistem (baris) vs konsensus pakar (kolom):", sv.to_string(),
              "", "Ambang rujukan: Aiken V signifikan sesuai tabel Aiken (p<.05); I-CVI = 1,00 untuk 3-5 pakar,",
              ">= 0,78 untuk >= 6 pakar (Lynn, 1986); S-CVI/Ave >= 0,90 (Polit & Beck, 2006); kappa 0,41-0,60 sedang, > 0,60 kuat (Landis & Koch, 1977)."]
    txt = "\n".join(lines)
    (out / "ringkasan_validasi_pakar.txt").write_text(txt, encoding="utf-8")
    print(txt)
    print(f"\n  -> {p_rek}\n  -> {p_kons}  (check the yellow rows, then run finalisasi)")


def main():
    ap = argparse.ArgumentParser(description="Screening workbooks and screening agreement (Sections 2.6, 3.2)")
    ap.add_argument("--ontologi", default=str(BASE / "config" / "ontologi_risiko.yaml"))
    ap.add_argument("--klaster", default=str(OUT_T4 / "klaster.csv"))
    ap.add_argument("--output", default=str(OUT_DEFAULT))
    sub = ap.add_subparsers(dest="cmd", required=True)
    b = sub.add_parser("buat", help="create one Excel workbook per screener")
    b.add_argument("--pakar", nargs="*", help='screener codes, e.g. "P1" "P2"')
    b.add_argument("--min-dok", type=int, default=1, help="only clusters with >= N documents (default 1 = all)")
    b.add_argument("--sampel", type=int, default=0, help="draw N clusters at random, stratified (for the second screener / kappa)")
    b.add_argument("--seed", type=int, default=42)
    r = sub.add_parser("rekap", help="compute agreement (Cohen's kappa), Aiken's V, CVI and the consensus sheet")
    r.add_argument("--lembar", nargs="+", required=True)
    args = ap.parse_args()
    {"buat": cmd_buat, "rekap": cmd_rekap}[args.cmd](args)


if __name__ == "__main__":
    main()
