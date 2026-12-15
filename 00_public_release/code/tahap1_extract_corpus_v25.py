#!/usr/bin/env python3
"""
tahap1_extract_corpus_v25.py - Text extraction and segmentation of the document corpus (Section 2.2)
=================================================================================================
Extracts the corpus (primary and secondary records) into two tables ready for text processing:

  1. dokumen.csv / dokumen.xlsx  -> one row per file (metadata, extraction method, status, duplicates)
  2. segmen.csv                  -> one row per segment (the input of candidate extraction)
  + ringkasan_korpus.csv         -> summary per category (files, segments, tokens before and after cleaning, removals)
  + tabel_xlsx/*.csv             -> content of Excel files (tabular; not processed as text)
  + log_ekstraksi.txt            -> files that failed or need checking

Supported formats:
  PDF (digital and scanned -> OCR per page), DOCX, DOC (needs LibreOffice or Word),
  XLSX/XLS (saved as tables), JPG/PNG/TIF (OCR), TXT.
  Videos (mp4 etc.) and Word temporary files (~$...) are skipped.
  Split archives (*.zip.part001, part002, ...) and *.zip files are joined and extracted automatically.

Usage:
  python tahap1_extract_corpus_v25.py --dataset path/to/Dataset --output path/to/output
  python tahap1_extract_corpus_v25.py --limit 10            # trial run on the first 10 files
  python tahap1_extract_corpus_v25.py --no-ocr              # skip OCR (fast; scans become 'tanpa_teks')
  python tahap1_extract_corpus_v25.py --tes-pojok file.pdf --output out          # test the date detection in the top-right corner of page 1
  python tahap1_extract_corpus_v25.py --tes-cap file.pdf --hal 6 --output out    # test the reading of a stamp + signature block on one page

Results are cached (folder _cache): if a run stops midway, run the same command again and
files already processed are not processed again.
"""
import argparse
import bisect
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
import traceback
import unicodedata
import zipfile
from collections import OrderedDict, defaultdict
from pathlib import Path

import numpy as np
import pandas as pd

# =============================================================================
# CONFIGURATION (change here if needed)
# =============================================================================
DEFAULT_DATASET_DIR = r".\Dataset"
# results are written to the folder "Output_Ekstraksi" next to the Dataset folder (not inside it)

TESSERACT_CANDIDATES = [
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
]
OCR_LANG = "ind"          # Indonesian (must be installed in Tesseract)
OCR_DPI = 300             # 300 reads letterheads and stamps better; lower to 200 if too slow
OCR_PSM = 3               # 3 = automatic layout analysis (logos/lines/stamps ignored); 6 forces everything to be read as text
OCR_CONF_REVIEW = 60      # OCR with a mean confidence below this -> 'perlu_review_ocr' (needs review)
MIN_CHARS_PER_PAGE = 50   # PDF pages with less digital text than this are treated as scans -> OCR
MIN_WORDS_DOC = 15        # documents with fewer words than this are treated as 'tanpa_teks' (no text)
IMG_MIN_CONF = 50         # photos/images with OCR confidence below this are treated as photos without text -> 'tanpa_teks'
TABLE_MODE = True          # read ruled tables cell by cell (needs opencv-python-headless); False = plain OCR
OCR_SEG_MIN_CONF = 45     # segments from OCR pages with confidence below this are HELD in segmen_ditahan.csv
CACHE_VERSION = "v25"      # stamp-ink filter based on saturation + line-by-line reading in the stamp/signature zone
OCR_CLAHE = True           # increase local contrast of scans before OCR; can be switched off for comparison

# --- stamp processing ---
STAMP_FILTER = True       # filter coloured ink pixels only; do not blank a whole stamp/table area
STAMP_MIN_PIXELS = 2000   # minimum number of coloured pixels for a page to be treated as having a stamp/coloured ink
STAMP_SAT_MAX = 60        # pixels with saturation (max-min of the RGB channels) >= this are coloured ink -> whitened; black/grey kept
STAMP_ZONE = True         # stamp + signature blocks are read line by line (full-page OCR often mis-segments them)
STAMP_ZONE_MIN_PIXELS = 3000   # minimum coloured pixels in one blob for it to be treated as a stamp
CORNER_W = 0.38           # width of the top-right corner (fraction of page width)
CORNER_SEARCH_H = 0.09    # handwritten/stamped dates are searched for in the top 9% of page 1
CORNER_GAP = 0.025        # minimum empty space below the mark (fraction of height) for it to count as separate from the content
CORNER_MAX_W = 0.30       # maximum width of a mark group (fraction of page width)
CORNER_MAX_H = 0.04       # maximum height of a mark group (fraction of page height)
CORNER_MIN_GLYPHS = 4     # minimum number of strokes/characters for a group to count as a date or stamp
CORNER_MIN_VOTES = 2      # a date is accepted when the same reading appears in >= this many OCR variants
CORNER_DIR = [None]       # folder for corner crops (set in main) -> <output>/_tanggal_pojok
_CTX_HASH = [""]          # first 8 characters of the hash of the file being processed (for crop file names)
CORNER_DATE_RE = re.compile(r"(\d{1,2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*((?:19|20)\d{2})")
# letterhead lines end at the document title line (capitals at the start of the line)
KOP_END_RE = re.compile(r"(?m)^\s*(?:KEPUTUSAN|PERATURAN|SURAT|NOMOR|PUTUSAN|UNDANG-UNDANG|BERITA ACARA|PENGUMUMAN|LAMPIRAN|NOTULEN)\b")

SEG_MIN_WORDS = 40        # shorter segments are merged with the next paragraph
SEG_MAX_WORDS = 220       # segments do not exceed this
SEG_DROP_BELOW = 3        # segments of fewer than 3 words are removed (page numbers etc.)

REMOVE_STOPWORDS_DEFAULT = False  # can be enabled with --stopwords

SKIP_VIDEO = {".mp4", ".mov", ".avi", ".mkv", ".wmv", ".flv", ".webm", ".m4v", ".3gp"}
SKIP_AUDIO = {".mp3", ".wav", ".m4a", ".ogg", ".aac"}
SKIP_NAMES = {"thumbs.db", "desktop.ini", ".ds_store"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".webp"}
EXCEL_EXT = {".xlsx", ".xlsm", ".xls"}

# OCR correction dictionary (extend with errors found in your data). Used for Text_NER.
OCR_FIXES = [
    (r"\bHan\s+mi\b", "Hari ini"),
    (r"\bhan\s+mi\b", "hari ini"),
    (r"\bHan(?=\s+(?:Senin|Selasa|Rabu|Kamis|Jumat|Jum'at|Sabtu|Minggu|Jurnat)\b)", "Hari"),
    (r"\bacara\s+mi\b", "acara ini"),
    (r"\bkiarifikasi\b", "klarifikasi"),
    (r"\bKiarifikasi\b", "Klarifikasi"),
    (r"\bnibu\b", "ribu"),
    (r"\bFurworejo\b", "Purworejo"),
]
OCR_FIXES_COMPILED = [(re.compile(p), r) for p, r in OCR_FIXES]

# Roman month numerals in letter numbers read as digits: /111/2023 -> /III/2023, /1V/2023 -> /IV/2023
ROMAN_MONTH_RE = re.compile(r"/(1{3}|1V|V1{1,3}|1X|X1{1,2})/(?=(?:19|20)\d{2}\b)")

STOPWORDS = set("""yang dan di ke dari untuk dengan pada dalam atau itu ini adalah akan oleh juga
sebagai tersebut dapat serta bahwa karena sudah telah agar para saat antara terhadap atas
sebagaimana yaitu yakni bagi maka lebih sebuah suatu ada tidak belum""".split())

# evidence function of each source category (Section 2.2)
EVIDENCE_FUNCTION = [
    ("berita acara", "Empirical/administrative evidence"),
    ("nominatif", "Administrative evidence"),
    ("dokumen pengadaan", "Empirical/administrative evidence"),
    ("keberatan", "Empirical evidence"),
    ("notulen", "Empirical evidence"),
    ("penlok", "Administrative/normative context"),
    ("berita", "Contextual evidence"),
    ("laporan", "Contextual evidence"),
    ("peraturan", "Normative/legal context"),
    ("putusan", "Legal evidence/context"),
    ("publikasi", "Scientific/domain knowledge"),
]

# news category (not "Berita Acara", i.e. official minutes)
NEWS_RE = re.compile(r"\bberita\b(?!\s+acara)", re.I)

MONTHS = {"januari": 1, "februari": 2, "maret": 3, "april": 4, "mei": 5, "juni": 6, "juli": 7,
          "agustus": 8, "september": 9, "oktober": 10, "november": 11, "desember": 12}
DATE_RE = re.compile(r"\b(\d{1,2})\s+(" + "|".join(MONTHS) + r")\s+(\d{4})\b", re.I)
DATE_NUM_RE = re.compile(r"\b(\d{1,2})[-/](\d{1,2})[-/](\d{4})\b")


# =============================================================================
# UTILITIES
# =============================================================================
def sha256_file(path, chunk=1 << 20):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        while True:
            b = f.read(chunk)
            if not b:
                break
            h.update(b)
    return h.hexdigest()


def sha256_text(t):
    return hashlib.sha256(t.encode("utf-8")).hexdigest()


TOKEN_RE = re.compile(r"[0-9A-Za-z\u00c0-\u024f]+")


def words(t):
    return len(t.split())


def ntok(t):
    """Number of tokens, with the same tokenizer as the cleaned text (letters/digits)."""
    return len(TOKEN_RE.findall(t))


def first_date_iso(text):
    m = DATE_RE.search(text)
    if m:
        d, mo, y = int(m.group(1)), MONTHS[m.group(2).lower()], int(m.group(3))
        return f"{y:04d}-{mo:02d}-{d:02d}"
    m = DATE_NUM_RE.search(text)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    return ""


def safe_name(s, n=60):
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", s)[:n].strip("_")


# =============================================================================
# ZIP: join *.zip.partNNN and extract
# =============================================================================
PART_RE = re.compile(r"^(?:[0-9a-f]{8}-)?(.*?\.zip)\.part(\d+)$", re.I)


def prepare_zips(dataset_dir, work_dir, log):
    """Join split archives / extract zip files. Returns [(base_name, extracted_folder)]."""
    extracted = []
    groups = defaultdict(list)
    plain = []
    for p in sorted(dataset_dir.rglob("*")):
        if not p.is_file():
            continue
        m = PART_RE.match(p.name)
        if m:
            groups[(str(p.parent), m.group(1))].append((int(m.group(2)), p))
        elif p.suffix.lower() == ".zip":
            plain.append(p)

    jobs = []
    for (parent, base), parts in groups.items():
        parts.sort()
        nums = [n for n, _ in parts]
        if nums != list(range(nums[0], nums[0] + len(nums))) or nums[0] not in (0, 1):
            log.append(f"[PERINGATAN] Bagian zip tidak berurutan/lengkap untuk {base}: {nums}")
        jobs.append((base, [p for _, p in parts]))
    for p in plain:
        jobs.append((p.name, [p]))

    for base, parts in jobs:
        stem = re.sub(r"\.zip$", "", base, flags=re.I)
        out_dir = work_dir / "_extracted" / safe_name(stem, 80)
        marker = out_dir / ".selesai"
        if marker.exists():
            extracted.append((stem, out_dir))
            continue
        print(f"[ZIP] Preparing {base} ({len(parts)} parts) ...")
        joined = work_dir / "_joined" / (safe_name(stem, 80) + ".zip")
        joined.parent.mkdir(parents=True, exist_ok=True)
        if len(parts) == 1 and parts[0].suffix.lower() == ".zip":
            joined = parts[0]
        else:
            with open(joined, "wb") as w:
                for p in parts:
                    with open(p, "rb") as r:
                        shutil.copyfileobj(r, w, 1 << 20)
        try:
            with zipfile.ZipFile(joined) as z:
                bad = z.testzip()
                if bad:
                    log.append(f"[PERINGATAN] File rusak di dalam zip {base}: {bad}")
                out_dir.mkdir(parents=True, exist_ok=True)
                z.extractall(out_dir)
            marker.write_text("ok")
            extracted.append((stem, out_dir))
        except Exception as e:
            log.append(f"[GAGAL] Zip {base}: {e}")
            print(f"  ! could not open {base}: {e}")
    return extracted


def collect_files(dataset_dir, extracted_roots):
    entries = []
    for p in sorted(dataset_dir.rglob("*")):
        if p.is_file() and not PART_RE.match(p.name) and p.suffix.lower() != ".zip":
            entries.append((p, p.relative_to(dataset_dir).parts))
    for base, root in extracted_roots:
        for p in sorted(root.rglob("*")):
            if p.is_file() and p.name != ".selesai":
                entries.append((p, (base,) + p.relative_to(root).parts))
    return entries


# =============================================================================
# SOURCE CATEGORY FROM THE FOLDER STRUCTURE
# =============================================================================
def classify_source(parts):
    folders = parts[:-1]
    low = [x.lower() for x in folders]
    if any("primer" in x for x in low):
        st = "Primer"
    elif any("sekunder" in x for x in low):
        st = "Sekunder"
    else:
        st = "Tidak diketahui"
    idx = -1
    for i, x in enumerate(folders):
        if re.match(r"^data[\s_\-]*(primer|sekunder)$", x, re.I):
            idx = i
    rest = list(folders[idx + 1:])
    corpus = rest[0] if rest else "Lainnya"
    sub = "/".join(rest[1:])
    return st, corpus, sub


def evidence_function(corpus, source_type):
    c = corpus.lower()
    for key, val in EVIDENCE_FUNCTION:
        if key in c:
            return val
    return "Belum dikategorikan"


def corpus_code(corpus, source_type):
    ws = [w for w in re.split(r"[\s_\-/&]+", corpus) if w and w.lower() not in ("dan", "&", "of")]
    code = "".join(w[0].upper() for w in ws)[:5] or "X"
    return f"{source_type[0].upper()}-{code}"


def guess_doc_type(name, head, corpus):
    t = (name + " " + head[:600]).lower()
    for key, val in [("berita acara", "Berita Acara"), ("surat keputusan", "SK"), ("putusan", "Putusan"),
                     ("undang-undang", "Peraturan"), ("peraturan", "Peraturan"),
                     ("pengumuman", "Pengumuman"), ("notulen", "Notulen"), ("laporan", "Laporan"),
                     ("tanda terima", "Tanda Terima"), ("surat", "Surat")]:
        if key in t:
            return val
    return corpus


# =============================================================================
# EXTRACTION BY FORMAT
# =============================================================================
class OCR:
    ready = False
    reason = ""

    @classmethod
    def setup(cls, tesseract_cmd=None):
        try:
            import pytesseract
        except ImportError:
            cls.reason = "the pytesseract package is not installed (pip install pytesseract pillow)"
            return
        cmd = tesseract_cmd
        if not cmd:
            for c in TESSERACT_CANDIDATES:
                if os.path.exists(c):
                    cmd = c
                    break
        if cmd:
            pytesseract.pytesseract.tesseract_cmd = cmd
        try:
            langs = pytesseract.get_languages(config="")
        except Exception as e:
            cls.reason = f"Tesseract not found ({e})"
            return
        if OCR_LANG not in langs:
            cls.reason = (f"Language '{OCR_LANG}' is not installed in Tesseract (available: {langs}). "
                          f"Reinstall Tesseract and select 'Indonesian', or copy ind.traineddata "
                          f"to the tessdata folder.")
            return
        cls.ready = True


# ======================= RULED-TABLE READER (scans) =======================
INK_HDR = re.compile(r"tanda\s*tangan|setuju|paraf|ttd|centang|cap\b", re.I)
DIGIT_HDR = re.compile(r"^(no\b|nis\b|no\.)|\bnis\b|urut|hadir", re.I)


def _cluster(idx, gap=6):
    out, cur = [], []
    for v in idx:
        if cur and v - cur[-1] > gap:
            out.append(int(np.mean(cur)))
            cur = []
        cur.append(v)
    if cur:
        out.append(int(np.mean(cur)))
    return out


def deskew(gray):
    """Straighten slightly skewed scans using the horizontal table lines."""
    import cv2
    h, w = gray.shape
    bw = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 31, 15)
    hm = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (max(40, w // 25), 1)))
    ln = cv2.HoughLinesP(hm, 1, np.pi / 1800, 200, minLineLength=w // 6, maxLineGap=20)
    if ln is None:
        return gray
    ang = [np.degrees(np.arctan2(y2 - y1, x2 - x1)) for x1, y1, x2, y2 in np.asarray(ln).reshape(-1, 4)]
    ang = [a for a in ang if abs(a) < 3]
    if len(ang) < 3:
        return gray
    a = float(np.median(ang))
    if abs(a) < 0.03:
        return gray
    M = cv2.getRotationMatrix2D((w / 2, h / 2), a, 1.0)
    return cv2.warpAffine(gray, M, (w, h), flags=cv2.INTER_CUBIC, borderValue=255)


def detect_grid(gray):
    import cv2
    h, w = gray.shape
    bw = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 31, 15)
    hk = cv2.getStructuringElement(cv2.MORPH_RECT, (max(40, w // 25), 1))
    vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(40, h // 40)))
    hm = cv2.morphologyEx(bw, cv2.MORPH_OPEN, hk)
    vm = cv2.morphologyEx(bw, cv2.MORPH_OPEN, vk)
    if hm.sum() == 0 or vm.sum() == 0:
        return None
    ys_cov = (cv2.dilate(hm, np.ones((7, 1), np.uint8)) > 0).sum(axis=1)
    xs_cov = (vm > 0).sum(axis=0)
    # short vertical table lines may not reach 15% of the page height; ignore scan edges
    xcoord = np.arange(w)
    xl = np.where((xs_cov > max(80, 0.08 * h)) & (xcoord > 0.02 * w) & (xcoord < 0.98 * w))[0]
    if len(xl) == 0:
        return None
    vx = _cluster(xl)
    x0, x1 = vx[0], vx[-1]
    yl = np.where(ys_cov > 0.4 * (x1 - x0))[0]
    if len(yl) == 0:
        return None
    hy = _cluster(yl)
    if len(hy) < 3 or len(vx) < 3:
        return None
    # drop false lines much farther apart than the row height (page edges, marks)
    gaps = np.diff(hy)
    med = float(np.median(gaps))
    while len(hy) > 3 and (hy[-1] - hy[-2]) > 2.5 * med:
        hy = hy[:-1]
    while len(hy) > 3 and (hy[1] - hy[0]) > 6 * med:
        hy = hy[1:]
    y0, y1 = hy[0], hy[-1]
    vx = [x for x in vx if True]
    # vertical lines must span far enough inside the table
    vx2 = []
    for x in vx:
        seg = (vm[y0:y1, max(0, x - 2):x + 3] > 0).any(axis=1).mean()
        if seg > 0.6:
            vx2.append(x)
    if len(vx2) < 3:
        return None
    # table top/bottom = ends of the vertical lines (rejects dotted signature lines outside the table)
    ends = []
    for x in vx2:
        nz = np.where((vm[:, max(0, x - 2):x + 3] > 0).any(axis=1))[0]
        if len(nz):
            ends.append((nz.min(), nz.max()))
    if ends:
        ytop = int(np.median([e[0] for e in ends]))
        ybot = int(np.median([e[1] for e in ends]))
        hy2 = [y for y in hy if ytop - 15 <= y <= ybot + 15]
        if len(hy2) >= 3:
            hy = hy2
    return {"xs": vx2, "ys": hy, "hm": hm, "vm": vm, "bw": bw}


def _ink(bw_nolines, box, margin=7):
    x0, y0, x1, y1 = box
    c = bw_nolines[y0 + margin:y1 - margin, x0 + margin:x1 - margin]
    if c.size == 0:
        return 0
    import cv2
    n, _, st, _ = cv2.connectedComponentsWithStats(np.ascontiguousarray(c), 8)
    return int(sum(s[4] for s in st[1:] if s[4] >= 25))


_CONF_SINK = None
TABLE_DIAG = []          # why a table could not be read / error (written to log_ekstraksi.txt)
TABLE_PAGES = [0]        # number of pages read as tables
_CTX = [""]              # file name + page being processed
_LAST_REASON = [""]
_TABLE_USED = [False]   # set by ocr_page: was the last page read as a table?
_LINE_POS = [[]]         # [(y_top, line_text)] from the last ocr_image call, aligned with its text lines


def _nope(reason):
    _LAST_REASON[0] = reason
    return None, None, None


def _ocr_cell(gray, box, psm, digits=False, scale=1.5, m=6):
    import cv2
    import pytesseract
    x0, y0, x1, y1 = box
    c = gray[y0 + m:y1 - m, x0 + m:x1 - m]
    if c.size == 0:
        return ""
    c = cv2.resize(c, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
    c = cv2.copyMakeBorder(c, 12, 12, 12, 12, cv2.BORDER_CONSTANT, value=255)
    cfg = f"--psm {psm}"
    if digits:
        cfg += " -c tessedit_char_whitelist=0123456789"
    try:
        from pytesseract import Output
        d = pytesseract.image_to_data(c, lang=OCR_LANG, config=cfg, output_type=Output.DICT, timeout=30)
    except Exception:
        return ""
    ws = []
    for w, cf in zip(d["text"], d["conf"]):
        if w.strip():
            ws.append(w.strip())
            try:
                if float(cf) >= 0 and _CONF_SINK is not None:
                    _CONF_SINK.append(float(cf))
            except (ValueError, TypeError):
                pass
    return re.sub(r"\s+", " ", " ".join(ws)).strip()


def read_table(gray):
    """Returns (table_text, bbox, conf), or (None, None, None) when there is no ruled table."""
    import cv2
    global _CONF_SINK
    gray = deskew(gray)
    g = detect_grid(gray)
    if not g:
        return _nope("garis_tabel_tidak_ditemukan")
    xs, ys, hm, vm, bw = g["xs"], g["ys"], g["hm"], g["vm"], g["bw"]
    nolines = cv2.subtract(bw, cv2.dilate(cv2.bitwise_or(hm, vm), np.ones((5, 5), np.uint8)))
    ncol = len(xs) - 1
    # find row numbers with OCR without a whitelist, so that the header "No" is not read as the digit 0
    first_data = None
    for r in range(len(ys) - 1):
        t = _ocr_cell(gray, (xs[0], ys[r], xs[1], ys[r + 1]), 7)
        dg = re.sub(r"\D", "", t or "")
        if (dg and len(dg) <= 3 and len((t or "").strip()) <= 5
                and re.fullmatch(r"[\d\s.,)]+", (t or "").strip())):
            first_data = r
            break
    if first_data is None:
        return _nope(f"kolom_nomor_tidak_terbaca (grid {len(xs) - 1} kolom x {len(ys) - 1} baris)")
    # if the row after the header holds the sequence 1..N, record it as column numbers, not a data record
    numbered_header = None
    header_end = first_data
    indices = [re.sub(r"\D", "", _ocr_cell(gray, (xs[c], ys[first_data], xs[c + 1], ys[first_data + 1]),
                                              7, digits=True) or "") for c in range(ncol)]
    if indices == [str(i + 1) for i in range(ncol)]:
        numbered_header = indices
        header_end = first_data
        first_data += 1
    hy0, hy1 = ys[0], ys[header_end]
    if hy1 - hy0 < 30:          # table without a header row: leave it to plain OCR
        return _nope("tabel_tanpa_baris_judul")
    # partial horizontal line segments in the header area (sub-headers)
    subline = None
    n, _, st, _ = cv2.connectedComponentsWithStats(np.ascontiguousarray(hm[hy0:hy1, :]), 8)
    hh = hy1 - hy0
    for s in st[1:]:
        cy = s[1] + s[3] // 2          # sub-header lines must lie inside the header band, not on the border
        if (60 < s[2] < (xs[-1] - xs[0]) * 0.8 and 0.2 * hh < cy < 0.8 * hh
                and abs((s[0] + s[2]) - xs[-1]) < 40):
            subline = (hy0 + cy, s[0], s[0] + s[2])
    names = []
    for c in range(ncol):
        box = (xs[c], hy0, xs[c + 1], hy1)
        cx = (xs[c] + xs[c + 1]) // 2
        if subline and subline[1] <= cx <= subline[2]:
            sy = subline[0]
            top = _ocr_cell(gray, (subline[1], hy0, subline[2], sy), 7)
            sub = _ocr_cell(gray, (xs[c], sy, xs[c + 1], hy1), 6)
            nm = f"{top} - {sub}" if top else sub
        else:
            nm = _ocr_cell(gray, box, 6)
        names.append(nm or f"Kolom_{c + 1}")
    # only simple tables (1-2 header levels, <= 10 columns) are read cell by cell; the rest by plain OCR
    if ncol > 10 or any(n.startswith("Kolom_") or "|" in n or len(n) > 40 for n in names):
        return _nope(f"tabel_kompleks ({ncol} kolom; judul: {' / '.join(names)[:120]})")
    ink_cols = [bool(INK_HDR.search(n)) for n in names]
    dig_cols = [bool(DIGIT_HDR.search(n)) and not ink_cols[i] for i, n in enumerate(names)]

    # mark threshold: compare with the most common empty cell of the same column
    rows = []
    _CONF_SINK = []
    for r in range(first_data, len(ys) - 1):
        cells = []
        for c in range(ncol):
            box = (xs[c], ys[r], xs[c + 1], ys[r + 1])
            if ink_cols[c]:
                cells.append(("ink", _ink(nolines, box)))
            elif _ink(nolines, box, margin=9) < 40:       # empty cell: do not OCR it (line residue can be read as letters)
                cells.append(("txt", ""))
            else:
                cells.append(("txt", _ocr_cell(gray, box, 6, digits=dig_cols[c])))
        rows.append(cells)

    # sequence-number/attendance columns: no leading zeros; missing sequence numbers are filled from their neighbours
    for c in range(ncol):
        if re.search(r"urut|hadir", names[c], re.I) and dig_cols[c]:
            for r in rows:
                if r[c][0] == "txt" and len(r[c][1]) > 1 and r[c][1].startswith("0"):
                    r[c] = ("txt", r[c][1].lstrip("0"))
            if re.search(r"urut", names[c], re.I):
                for ri in range(len(rows)):
                    v = rows[ri][c][1]
                    prev = int(rows[ri - 1][c][1]) if ri > 0 and rows[ri - 1][c][1].isdigit() else None
                    nxt = int(rows[ri + 1][c][1]) if ri + 1 < len(rows) and rows[ri + 1][c][1].isdigit() else None
                    if not v.isdigit() and any(x[0] == "txt" and x[1] for x in rows[ri]):
                        if prev is not None and (nxt is None or nxt == prev + 2):
                            rows[ri][c] = ("txt", str(prev + 1))

    # remove empty rows (unfilled forms)
    def _empty(cells):
        return all(not v for k, v in cells if k == "txt")      # no text at all = not a data row (marks can extend from the row above)
    rows = [r for r in rows if not _empty(r)]
    n_num = sum(1 for r in rows if r[0][0] == "txt" and re.fullmatch(r"\d{1,3}", r[0][1] or ""))
    if len(rows) < 2 or n_num < 2:
        _CONF_SINK = None
        return _nope(f"baris_data_kurang (terbaca {len(rows)} baris, {n_num} bernomor)")
    tconf = (sum(_CONF_SINK) / len(_CONF_SINK)) if _CONF_SINK else None
    _CONF_SINK = None
    # numeric cells whose length deviates from their column: retry with other OCR settings
    from collections import Counter
    for c in range(ncol):
        if not dig_cols[c] or re.search(r"urut|hadir", names[c], re.I):
            continue          # sequence numbers legitimately differ in length (9 vs 10); only ID-number columns are forced to a uniform length
        lens = Counter(len(r[c][1]) for r in rows if r[c][1])
        if not lens:
            continue
        modal = lens.most_common(1)[0][0]
        for ri, r in enumerate(rows):
            if len(r[c][1]) == modal:
                continue
            box = (xs[c], ys[first_data + ri], xs[c + 1], ys[first_data + ri + 1])
            for psm, dg, sc, mm in ((8, True, 1.0, 8), (13, True, 1.0, 8), (8, True, 2.0, 10),
                                    (7, False, 1.0, 8), (8, True, 1.0, 12)):
                t = re.sub(r"\D", "", _ocr_cell(gray, box, psm, digits=dg, scale=sc, m=mm))
                if len(t) == modal:
                    rows[ri][c] = ("txt", t)
                    break

    lines = [" | ".join(names)]          # column header row exactly as in the document (no added labels)
    if numbered_header:
        lines.append("Nomor kolom: " + " | ".join(numbered_header))
    INK_MIN = 150
    for cells in rows:
        parts = []
        for c, (kind, v) in enumerate(cells):
            nm = re.sub(r"\s+", "_", names[c].strip())
            if kind == "ink":
                parts.append(f"{nm}={'[coretan]' if v >= INK_MIN else '[kosong]'}")
            else:
                parts.append(f"{nm}={v or '-'}")
        lines.append(" | ".join(parts))
    # one table row = one paragraph (separated by a blank line) so that segmentation does not split a row
    if numbered_header:
        out = lines[0] + "\n" + lines[1] + "\n" + "\n\n".join(lines[2:])
    else:
        out = lines[0] + "\n" + lines[1] + ("\n\n" + "\n\n".join(lines[2:]) if len(lines) > 2 else "")
    return out, (xs[0], ys[0], xs[-1], ys[-1]), tconf


def _color_mask(a):
    """Coloured ink pixels (blue/red) outside the top 18% letterhead band."""
    r = a[..., 0].astype(np.int16)
    b = a[..., 2].astype(np.int16)
    m = ((b - r) > 25) | ((r - b) > 40)
    m[:max(1, int(a.shape[0] * 0.18)), :] = False
    return m


def to_ocr_gray(img):
    """Greyscale for OCR. If the page has coloured ink (a stamp), whiten only the COLOURED pixels
    (high saturation). Black text overlapping a stamp stays intact because black/grey has low saturation.
    No dilation (a 5x5 dilation also erased black letters at the stamp edge); the top 18% letterhead band is untouched."""
    a = np.array(img.convert("RGB"))
    gray = np.array(img.convert("L"))
    if STAMP_FILTER and int(_color_mask(a).sum()) >= STAMP_MIN_PIXELS:
        sat = a.max(axis=2).astype(np.int16) - a.min(axis=2).astype(np.int16)
        m = sat >= STAMP_SAT_MAX
        m[:max(1, int(a.shape[0] * 0.18)), :] = False
        gray = gray.copy()
        gray[m] = 255
    return np.ascontiguousarray(gray)


def find_stamp_zone(img):
    """Find stamp-ink blobs (roughly round) and return the text zone (x0, y0, x1, y1) they overlap, or None.
    The zone extends right to the page edge because signature text usually extends past the stamp."""
    import cv2
    a = np.array(img.convert("RGB"))
    H, W = a.shape[:2]
    m = _color_mask(a)
    if int(m.sum()) < STAMP_MIN_PIXELS:
        return None
    k = max(15, int(W * 0.012)) | 1
    d = cv2.dilate(m.astype(np.uint8), np.ones((k, k), np.uint8))
    n, lab, st, _c = cv2.connectedComponentsWithStats(d, 8)
    best = None
    for i in range(1, n):
        x, y, w, h, _ar = [int(v) for v in st[i]]
        if int(m[lab == i].sum()) < STAMP_ZONE_MIN_PIXELS:
            continue
        if w > 0.5 * W or h > 0.3 * H or not (0.6 <= w / max(h, 1) <= 1.7):
            continue                                   # not a stamp: coloured paragraph/table or a line
        if best is None or w * h > best[2] * best[3]:
            best = (x, y, w, h)
    if best is None:
        return None
    x, y, w, h = best
    pad = int(0.012 * H)
    return (max(0, x - int(0.05 * W)), max(0, y - pad), W, min(H, y + h + pad))


def read_zone_lines(g, zone):
    """Read the stamp zone line by line (psm 7) on an image whose stamp ink has been removed.
    Returns (lines, ranges): lines = [(y_abs, text)], ranges = [(y0_abs, y1_abs)] of the line bands processed
    (whitened afterwards so that page OCR does not read them again). Bands that continue into text left of the zone
    (full-width sentences overlapped by the stamp) are NOT processed here; they are left to page OCR.
    Signature strokes and stamp residue that do not read as letters are filtered out."""
    import cv2
    import pytesseract
    from pytesseract import Output
    zx0, zy0, zx1, zy1 = zone
    sub = g[zy0:zy1, zx0:zx1]
    thr, _ = cv2.threshold(sub, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)
    thr = int(min(140, max(100, thr)))          # black text < ~110; faint stamp residue > ~130 is not counted
    ink = sub < thr
    cnt = ink.sum(axis=1)
    need = max(5, int(0.008 * sub.shape[1]))
    bands, on, gap, y0 = [], False, 0, 0
    for i, c in enumerate(cnt):
        if c >= need:
            if not on:
                on, y0 = True, i
            gap = 0
        elif on:
            gap += 1
            if gap > 4:
                bands.append((y0, i - gap + 1))
                on = False
    if on:
        bands.append((y0, len(cnt)))
    hmin, hmax = max(14, int(0.005 * g.shape[0])), int(0.05 * g.shape[0])
    lines, ranges = [], []
    for (b0, b1) in bands:
        if b1 - b0 < hmin:
            continue                                     # table lines / specks
        left = g[zy0 + b0:zy0 + b1, :zx0]
        if left.size and int((left < thr).sum()) > 0.002 * left.size:
            continue                                     # full-width text crossing the zone -> page OCR
        if b1 - b0 > hmax:
            ranges.append((zy0 + b0, zy0 + b1))                 # too tall for one text line: a mark
            continue
        cols = np.where((sub[b0:b1] < 190).sum(axis=0) >= 2)[0]   # column bounds with a loose threshold, so that thin/faint letters are not cut
        if len(cols) < 10:
            ranges.append((zy0 + b0, zy0 + b1))
            continue
        crop = sub[max(0, b0 - 12):b1 + 12, max(0, cols.min() - 12):cols.max() + 12]
        best = None
        # several preprocessing variants (original, and a soft binarisation that removes faint stamp residue); keep the most convincing
        for cut in (None, 150, 165):
            c = crop if cut is None else np.where(crop < cut, crop, 255).astype(np.uint8)
            c = cv2.resize(c, None, fx=1.6, fy=1.6, interpolation=cv2.INTER_CUBIC)
            c = cv2.copyMakeBorder(c, 20, 20, 20, 20, cv2.BORDER_CONSTANT, value=255)
            d = pytesseract.image_to_data(c, lang=OCR_LANG, config="--psm 7", output_type=Output.DICT)
            toks = []
            for w, cf in zip(d["text"], d["conf"]):
                w = re.sub(r"[\"'\u201c\u201d\u2018\u2019|`~^_]", "", w.strip())
                try:
                    cf = float(cf)
                except (ValueError, TypeError):
                    cf = -1
                if w and cf >= 25:
                    toks.append((w, cf))
            # drop stamp fragments at the start of a line: low-confidence tokens of 1-2 characters
            while toks and len(re.sub(r"\W", "", toks[0][0])) <= 2 and toks[0][1] < 60:
                toks.pop(0)
            if not toks:
                continue
            txt = " ".join(w for w, _ in toks)
            nch = [max(1, len(re.sub(r"\W", "", w))) for w, _ in toks]
            mean = sum(cf * n for (_w, cf), n in zip(toks, nch)) / sum(nch)      # mean confidence weighted by word length
            letters = sum(ch.isalpha() for ch in txt) / max(1, len(txt.replace(" ", "")))
            # score = number of 'convincing characters' (not a mean), so that a complete reading beats short high-confidence fragments
            score = (sum(cf * n for (_w, cf), n in zip(toks, nch)) / 100.0) * (0.5 + 0.5 * letters) * (1.0 + (_vocab_frac(txt) if VOCAB else 0.0))
            if best is None or score > best[0]:
                best = (score, txt, mean, letters, toks)
        if best is None:
            ranges.append((zy0 + b0, zy0 + b1))                 # no letters read at all: a signature stroke
            continue
        _sc, text, mean, letters, toks = best
        text = re.sub(r"^[^\w(]+", "", text)                  # drop stamp fragments attached at the start (e.g. '#/')
        if mean < 85 and KNOWN_LINES:
            km, _r = _match_known(text)           # as for other low-confidence lines: match against lines known from the corpus
            if km:
                text = km
        if mean >= 45 and letters >= 0.6 and any(sum(ch.isalpha() for ch in w) >= 3 for w, _ in toks):
            lines.append((zy0 + b0, text))
            ranges.append((zy0 + b0, zy0 + b1))
        # weak reading (text present but unconvincing, e.g. a date overlapped by a stamp): do NOT drop it; leave it to page OCR
    return lines, ranges


def _apply_zone(gray, zone, tbb=None):
    """Read the stamp zone line by line, then whiten the processed bands so that page OCR does not read them again (wrongly)."""
    if zone is None or not STAMP_ZONE:
        return gray, []
    if tbb is not None and not (zone[3] <= tbb[1] - 5 or zone[1] >= tbb[3] + 5):
        # the zone touches a table. If only its padding overlaps (stamp below/above the table), trim the zone
        # so that it does not touch the table; if the stamp really overlaps the table, use the earlier path.
        zh = zone[3] - zone[1]
        if zone[1] < tbb[3] + 5 <= zone[3] and (tbb[3] + 5 - zone[1]) <= 0.25 * zh:
            zone = (zone[0], tbb[3] + 5, zone[2], zone[3])
        elif zone[1] <= tbb[1] - 5 < zone[3] and (zone[3] - (tbb[1] - 5)) <= 0.25 * zh:
            zone = (zone[0], zone[1], zone[2], tbb[1] - 5)
        else:
            return gray, []
    try:
        lines, ranges = read_zone_lines(gray, zone)
    except Exception as e:
        TABLE_DIAG.append(f"[CAP-ZONA-ERROR] {_CTX[0]}: {type(e).__name__}: {e}")
        return gray, []
    if not lines:
        TABLE_DIAG.append(f"[CAP-ZONA-KOSONG] {_CTX[0]}: ada cap tapi tidak ada baris terbaca terpisah -> OCR halaman biasa")
        return gray, []
    g2 = gray.copy()
    for (ya, yb) in ranges:
        g2[ya:yb, zone[0]:zone[2]] = 255
    TABLE_DIAG.append(f"[CAP-ZONA] {_CTX[0]}: {len(lines)} baris dibaca per baris dari area cap/tanda tangan "
                      f"({len(ranges) - len(lines)} pita coretan dibuang; pita bacaan lemah dibiarkan ke OCR halaman)")
    return g2, lines


def _splice_zone(text, pos, zone_lines, y_off=0):
    """Insert the stamp-zone lines at their vertical position among the lines from page OCR."""
    if not zone_lines:
        return text
    zt = [t for _y, t in zone_lines]
    zy = zone_lines[0][0]
    if not pos or "\n".join(p[1] for p in pos) != text:
        return (text.rstrip("\n") + "\n\n" if text.strip() else "") + "\n".join(zt)
    out, done = [], False
    for ly, lt in pos:
        if not done and ly is not None and ly + y_off >= zy:
            if out and out[-1] != "":
                out.append("")
            out.extend(zt)
            out.append("")
            done = True
        out.append(lt)
    if not done:
        if out and out[-1] != "":
            out.append("")
        out.extend(zt)
    return "\n".join(out)


def strip_grid_lines(gray):
    """Whiten table lines so that digits/letters touching a line are not discarded by Tesseract in plain OCR."""
    import cv2
    try:
        straight = deskew(gray)            # the grid is detected after the scan is straightened (as in read_table)
        g = detect_grid(straight)
    except Exception:
        return gray
    if not g:
        return gray                        # not a table page: return the original image unchanged
    mask = cv2.dilate(cv2.bitwise_or(g["hm"], g["vm"]), np.ones((3, 3), np.uint8))
    out = straight.copy()
    out[mask > 0] = 255
    TABLE_DIAG.append(f"[GARIS-TABEL-DIHAPUS] {_CTX[0]}: tabel tidak dibaca per sel; garis dihapus sebelum OCR biasa")
    return out


def _find_corner_mark(gray):
    """Find a group of strokes (handwriting / date stamp) SEPARATE from the document content in the top-right corner.
    Based on ink geometry (connected components), so it does not depend on Tesseract reading the content.
    Returns (x0, y0, x1, y1) in page coordinates, or None."""
    import cv2
    H, W = gray.shape
    xs, ys = int(W * (1 - CORNER_W)), int(H * 0.25)
    reg = gray[:ys, xs:]
    rw = reg.shape[1]
    k = max(21, int(W * 0.016) | 1)
    bw = cv2.adaptiveThreshold(cv2.GaussianBlur(reg, (5, 5), 0), 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                               cv2.THRESH_BINARY_INV, k, 15)
    n, _lab, st, _c = cv2.connectedComponentsWithStats(bw, 8)
    amin = max(20, int(25 * (W / 2520.0) ** 2))
    hmin = max(10, int(0.0035 * H))
    edge = max(6, int(0.006 * W))
    comps = []
    for x, y, w, h, a in st[1:]:
        x, y, w, h = int(x), int(y), int(w), int(h)
        if a < amin or h < hmin:
            continue                                   # speck
        if w > 0.6 * rw or h > 0.06 * H:
            continue                                   # scan border / large emblem
        if x + w >= rw - edge or y < max(3, int(0.002 * H)):
            continue                                   # page-edge artefact
        comps.append([x, y, x + w, y + h])
    if len(comps) < CORNER_MIN_GLYPHS:
        return None
    # group nearby strokes (union-find)
    gx, gy = 0.03 * W, 0.01 * H
    par = list(range(len(comps)))

    def find(i):
        while par[i] != i:
            par[i] = par[par[i]]
            i = par[i]
        return i
    for i in range(len(comps)):
        for j in range(i + 1, len(comps)):
            a_, b_ = comps[i], comps[j]
            dx = max(a_[0] - b_[2], b_[0] - a_[2], 0)
            dy = max(a_[1] - b_[3], b_[1] - a_[3], 0)
            if dx <= gx and dy <= gy:
                par[find(i)] = find(j)
    groups = defaultdict(list)
    for i, c in enumerate(comps):
        groups[find(i)].append(c)
    cl = []
    for g in groups.values():
        cl.append((min(c[0] for c in g), min(c[1] for c in g), max(c[2] for c in g), max(c[3] for c in g), len(g)))
    cl.sort(key=lambda t: t[1])
    for (x0, y0, x1, y1, ng) in cl:
        if ng < CORNER_MIN_GLYPHS:
            continue
        if (x1 - x0) > CORNER_MAX_W * W or (y1 - y0) > CORNER_MAX_H * H or y1 > CORNER_SEARCH_H * H:
            return None
        # isolated: no other ink in the band [y0, y1 + CORNER_GAP]
        for c in comps:
            if c[0] >= x0 and c[2] <= x1 and c[1] >= y0 and c[3] <= y1:
                continue                                # members of this group
            if c[1] <= y1 + CORNER_GAP * H and c[3] >= y0:
                return None
        return (xs + x0, y0, xs + x1, y1)
    return None


_LENIENT = str.maketrans({"O": "0", "o": "0", "l": "1", "I": "1", "|": "1", "S": "5", "B": "8", "Z": "2"})


def _parse_corner_date(txt):
    now = time.localtime().tm_year
    for cand in (txt, txt.translate(_LENIENT)):
        m = CORNER_DATE_RE.search(cand)
        if not m:
            continue
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= d <= 31 and 1 <= mo <= 12 and 1990 <= y <= now:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    return ""


def _read_corner_date(gray_crop):
    """Read a date from the crop of a mark group with several preprocessing variants; accept only consistent readings."""
    from collections import Counter

    import cv2
    import pytesseract
    bw = cv2.adaptiveThreshold(cv2.GaussianBlur(gray_crop, (3, 3), 0), 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                               cv2.THRESH_BINARY_INV, 31, 12)
    votes = Counter()
    for sc in (2, 3):
        for base in (gray_crop, 255 - bw):
            im = cv2.resize(base, None, fx=sc, fy=sc, interpolation=cv2.INTER_CUBIC)
            im = cv2.copyMakeBorder(im, 30, 30, 30, 30, cv2.BORDER_CONSTANT, value=255)
            for psm in (7, 6):
                for wl in (True, False):
                    cfg = f"--psm {psm}" + (" -c tessedit_char_whitelist=0123456789/-." if wl else "")
                    try:
                        txt = pytesseract.image_to_string(im, lang=OCR_LANG, config=cfg, timeout=20)
                    except Exception:
                        continue
                    d = _parse_corner_date(txt)
                    if d:
                        votes[d] += 1
        if votes and votes.most_common(1)[0][1] >= CORNER_MIN_VOTES + 1:
            break
    if votes:
        best, n = votes.most_common(1)[0]
        if n >= CORNER_MIN_VOTES:
            return best
    return ""


def mask_corner_date(img):
    """Detect handwritten/stamped dates in the top-right corner of page 1 from ink geometry.
    - A mark group separate from the document content is ALWAYS whitened, so it never enters Text_Raw
      (even when OCR cannot read it, e.g. handwriting).
    - The date is read from the crop with several OCR variants and accepted only when consistent
      (>= CORNER_MIN_VOTES variants) and not in the future; otherwise the status is 'perlu_manual' (needs manual entry).
    - Crops are saved in <output>/_tanggal_pojok/ for manual checking.
    Returns (image, 'YYYY-MM-DD' or '', status, crop_path). status: '' | 'terbaca_ocr' | 'perlu_manual'."""
    from PIL import ImageDraw
    gray = np.array(img.convert("L"))
    box = _find_corner_mark(gray)
    if box is None:
        return img, "", "", ""
    H, W = gray.shape
    pad = max(10, int(0.004 * W))
    x0, y0, x1, y1 = max(0, box[0] - pad), max(0, box[1] - pad), min(W, box[2] + pad), min(H, box[3] + pad)
    date = ""
    try:
        date = _read_corner_date(np.ascontiguousarray(gray[y0:y1, x0:x1]))
    except Exception as e:
        TABLE_DIAG.append(f"[TANGGAL-POJOK-ERROR] {_CTX[0]}: {type(e).__name__}: {e}")
    if not date and VOCAB:
        # safeguard: if the content is clearly a printed word known from the corpus (e.g. 'LAMPIRAN', 'Halaman'), keep it
        try:
            import pytesseract
            t = pytesseract.image_to_string(gray[y0:y1, x0:x1], lang=OCR_LANG, config="--psm 7", timeout=15)
            if len(WORD_RE.findall(t)) >= 1 and _vocab_frac(t) >= 0.6:
                return img, "", "", ""
        except Exception:
            pass
    crop_path = ""
    if CORNER_DIR[0] is not None:
        try:
            CORNER_DIR[0].mkdir(parents=True, exist_ok=True)
            name = safe_name(Path(_CTX[0].split(" hal")[0]).stem, 40) + "_" + _CTX_HASH[0] + ".png"
            m = 25
            img.crop((max(0, x0 - m), max(0, y0 - m), min(W, x1 + m), min(H, y1 + m))).save(CORNER_DIR[0] / name)
            crop_path = str(CORNER_DIR[0] / name)
        except Exception:
            crop_path = ""
    out = img.copy()
    ImageDraw.Draw(out).rectangle((x0, y0, x1, y1), fill=(255, 255, 255) if out.mode == "RGB" else 255)
    return out, date, ("terbaca_ocr" if date else "perlu_manual"), crop_path


def ocr_page(img):
    """OCR of one page. Ruled tables are read cell by cell; the rest of the page (letterhead, title, footnotes) by plain OCR.
    Stamp + signature blocks are read line by line and inserted at their vertical position."""
    from PIL import Image
    gray = to_ocr_gray(img)
    zone = None
    if STAMP_ZONE and STAMP_FILTER:
        try:
            zone = find_stamp_zone(img)
        except Exception as e:
            TABLE_DIAG.append(f"[CAP-ZONA-ERROR] {_CTX[0]}: {type(e).__name__}: {e}")
    tbl = tbb = tconf = None
    _TABLE_USED[0] = False
    if TABLE_MODE:
        try:
            tbl, tbb, tconf = read_table(gray)
        except Exception as e:
            import traceback as _tb
            TABLE_DIAG.append(f"[TABEL-ERROR] {_CTX[0]}: {type(e).__name__}: {e}\n{_tb.format_exc()}")
            tbl = None
        else:
            if not tbl and not _LAST_REASON[0].startswith("garis_tabel_tidak"):
                TABLE_DIAG.append(f"[TABEL-DITOLAK] {_CTX[0]}: {_LAST_REASON[0]} -> dibaca OCR biasa")
    if not tbl:
        g2, zl = _apply_zone(gray, zone, None)
        text, conf = ocr_image(Image.fromarray(strip_grid_lines(g2) if TABLE_MODE else g2))
        return _splice_zone(text, _LINE_POS[0], zl, 0), conf
    TABLE_PAGES[0] += 1
    _TABLE_USED[0] = True
    x0, y0, x1, y1 = tbb
    H, W = gray.shape
    gray, zl = _apply_zone(gray, zone, tbb)
    confs = [tconf] if tconf is not None else []
    regions = {"atas": (0, max(0, y0 - 5)), "bawah": (min(H, y1 + 5), H)}
    texts = {"atas": "", "bawah": ""}
    used = False
    for label, (a, b) in regions.items():
        if b - a > 40:
            t, c = ocr_image(Image.fromarray(gray[a:b, :]))
            if zl and not used and a <= zl[0][0] < b:
                t = _splice_zone(t, _LINE_POS[0], zl, a)
                used = True
            texts[label] = t
            if c is not None and t.strip():
                confs.append(c)
    if zl and not used:
        texts["bawah"] = (texts["bawah"].rstrip("\n") + "\n\n" if texts["bawah"].strip() else "") + "\n".join(t for _y, t in zl)
    text = "\n\n".join(x.strip() for x in (texts["atas"], tbl, texts["bawah"]) if x and x.strip())
    return text, (sum(confs) / len(confs) if confs else None)


# ---- correction of low-confidence lines (italic/thin type, mottos, small letterheads) ----
KNOWN_LINES = {}          # normalised line -> original text; learned from the digital text of the corpus
KNOWN_INDEX = {}          # letter bigram -> list of known lines (for fast matching)
VOCAB = {}                # word (lower case) -> frequency in the digital text of the corpus
VOCAB_BY_LEN = defaultdict(list)
KNOWN_HASH = [""]
REFINE_CONF = 60          # lines with a mean confidence below this are read again
REFINE_LOW_VOCAB = 0.35   # lines with < 35% known words are also read again when the corpus has a vocabulary
REFINE_MAX_PER_PAGE = 12  # maximum number of lines read again per page (for speed)
KNOWN_MIN_RATIO = 0.80    # minimum similarity for an OCR line to be replaced by a known line
WORD_CUTOFF = 0.84        # minimum similarity for correcting a word to a word in the corpus
WORD_RE = re.compile(r"[A-Za-z]{3,}")


def _norm_line(t):
    return re.sub(r"[^a-z0-9 ]", "", re.sub(r"\s+", " ", t.lower())).strip()


def _bigrams(n):
    return {n[i:i + 2] for i in range(len(n) - 1)}


def build_known_lines(entries, log):
    """Learn from PDF pages with digital text: (a) short lines (letterheads, mottos, fixed titles) and
    (b) the corpus vocabulary. Used to correct poor OCR lines that are in fact the same line/word."""
    global KNOWN_LINES, KNOWN_INDEX, VOCAB, VOCAB_BY_LEN
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    lines, wc = {}, defaultdict(int)
    for path, _parts in entries:
        if path.suffix.lower() != ".pdf":
            continue
        try:
            with fitz.open(str(path)) as doc:
                for page in doc:
                    txt = page.get_text()
                    if len(re.sub(r"\s", "", txt)) < MIN_CHARS_PER_PAGE:
                        continue                       # scanned page: not a reliable source
                    for w in WORD_RE.findall(txt):
                        wc[w.lower()] += 1
                    for ln in txt.split("\n"):
                        ln = ln.strip()
                        n = _norm_line(ln)
                        if 10 <= len(ln) <= 100 and len(n.split()) >= 2 and sum(ch.isdigit() for ch in n) / max(1, len(n)) < 0.3:
                            lines.setdefault(n, ln)
        except Exception as e:
            log.append(f"[known-lines] {path.name}: {type(e).__name__}: {e}")
    KNOWN_LINES = lines
    KNOWN_INDEX = defaultdict(list)
    for n in lines:
        for bg in _bigrams(n):
            KNOWN_INDEX[bg].append(n)
    VOCAB = {w: c for w, c in wc.items() if c >= 2}
    VOCAB_BY_LEN = defaultdict(list)
    for w in VOCAB:
        VOCAB_BY_LEN[len(w)].append(w)
    KNOWN_HASH[0] = hashlib.sha256((str(len(lines)) + str(len(VOCAB))).encode()).hexdigest()[:10] if lines else "0"
    return len(KNOWN_LINES), len(VOCAB)


def _match_known(text):
    import difflib
    from collections import Counter
    n = _norm_line(text)
    if len(n) < 10 or not KNOWN_LINES:
        return None, 0.0
    votes = Counter()
    for bg in _bigrams(n):
        for k in KNOWN_INDEX.get(bg, ()):
            votes[k] += 1
    best, br = None, 0.0
    for k, _v in votes.most_common(25):
        if abs(len(k) - len(n)) > 0.35 * max(len(k), len(n)):
            continue
        r = difflib.SequenceMatcher(None, n, k).ratio()
        if r > br:
            best, br = k, r
    return (KNOWN_LINES[best], br) if br >= KNOWN_MIN_RATIO else (None, br)


def _vocab_frac(text):
    ws = [w.lower() for w in WORD_RE.findall(text)]
    if not ws or not VOCAB:
        return 0.0
    return sum(1 for w in ws if w in VOCAB) / len(ws)


def _fix_words(text):
    """Correct words not in the corpus to the most similar word (used only on lines already of low confidence)."""
    import difflib
    if not VOCAB:
        return text

    def fix(m):
        w = m.group(0)
        lw = w.lower()
        if lw in VOCAB:
            return w
        cands = []
        for L in (len(lw) - 1, len(lw), len(lw) + 1):
            cands.extend(VOCAB_BY_LEN.get(L, ()))
        close = difflib.get_close_matches(lw, cands, n=1, cutoff=WORD_CUTOFF)
        if not close:
            return w
        r = close[0]
        return r.upper() if w.isupper() else (r.capitalize() if w[0].isupper() else r)
    return WORD_RE.sub(fix, text)


def _line_ocr(arr, box, lang, scale=1):
    import cv2
    import pytesseract
    from pytesseract import Output
    x0, y0, x1, y1 = box
    pad = 20
    H, W = arr.shape
    c = arr[max(0, y0 - pad):min(H, y1 + pad), max(0, x0 - pad):min(W, x1 + pad)]
    if c.size == 0:
        return "", 0.0
    if scale != 1:
        c = cv2.resize(c, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
    try:
        d = pytesseract.image_to_data(c, lang=lang, config="--psm 7", output_type=Output.DICT, timeout=20)
    except Exception:
        return "", 0.0
    ws, cs = [], []
    for w, cf in zip(d["text"], d["conf"]):
        if w.strip():
            ws.append(w.strip())
            try:
                if float(cf) >= 0:
                    cs.append(float(cf))
            except (ValueError, TypeError):
                pass
    return " ".join(ws), (sum(cs) / len(cs) if cs else 0.0)


def _refine_line(arr, box, text, conf):
    """Read one low-confidence line again with several settings; keep the best result."""
    cands = [(text, conf)]
    lang2 = OCR_LANG + "+eng"
    for lang, sc in ((lang2, 1), (OCR_LANG, 1), (lang2, 2)):
        t, c = _line_ocr(arr, box, lang, sc)
        if t:
            cands.append((t, c))
    # 1) match against lines known from the digital text of the corpus
    best_known, best_r, best_c = None, 0.0, 0.0
    for t, c in cands:
        k, r = _match_known(t)
        if k and r > best_r:
            best_known, best_r, best_c = k, r, c
    if best_known:
        return best_known, max(best_c, conf)
    # 2) keep the candidate with the most words in the corpus vocabulary (confidence breaks ties)
    # safeguard: the re-read is used only if it is not worse than the first reading
    base_v = _vocab_frac(text)
    ok = [(t, c) for t, c in cands[1:] if _vocab_frac(t) >= base_v and c >= conf]
    if not ok:
        return text, conf
    t, c = max(ok, key=lambda x: (round(_vocab_frac(x[0]), 2), x[1]))
    if _vocab_frac(t) > base_v or c > conf + 10:
        return _fix_words(t), max(c, conf)
    return text, conf


def ocr_image(img):
    """OCR of one PIL image. Returns (text, mean confidence)."""
    import pytesseract
    from PIL import ImageOps
    from pytesseract import Output

    img = ImageOps.autocontrast(img.convert("L"))
    if OCR_CLAHE:
        # CLAHE sharpens thin/faded text on scans with an uneven background;
        # the image size is unchanged, so OCR coordinates and segmentation do not change.
        try:
            import cv2
            enhanced = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8)).apply(np.asarray(img))
            from PIL import Image
            img = Image.fromarray(enhanced)
        except ImportError:
            pass  # fall back to autocontrast if OpenCV is not available
    d = pytesseract.image_to_data(img, lang=OCR_LANG, config=f"--psm {OCR_PSM}", output_type=Output.DICT)
    lines = OrderedDict()
    for i, w in enumerate(d["text"]):
        w = w.strip()
        if not w:
            continue
        try:
            c = float(d["conf"][i])
        except (ValueError, TypeError):
            c = -1
        lines.setdefault((d["block_num"][i], d["par_num"][i], d["line_num"][i]), []).append(
            (w, c, d["left"][i], d["top"][i], d["width"][i], d["height"][i]))

    arr = None
    n_refined = 0
    _LINE_POS[0] = []
    out_lines, confs = [], []
    for key, ws in lines.items():
        text = " ".join(w[0] for w in ws)
        cs = [w[1] for w in ws if w[1] >= 0]
        mean = sum(cs) / len(cs) if cs else 0.0
        x0 = min(w[2] for w in ws)
        y0 = min(w[3] for w in ws)
        x1 = max(w[2] + w[4] for w in ws)
        y1 = max(w[3] + w[5] for w in ws)
        letters = sum(ch.isalpha() for ch in text) / max(1, len(text.replace(" ", "")))
        weak_vocabulary = bool(VOCAB) and len(text) >= 10 and _vocab_frac(text) < REFINE_LOW_VOCAB
        if ((mean < REFINE_CONF or weak_vocabulary) and len(ws) >= 2 and (x1 - x0) >= 120 and (y1 - y0) <= 180
                and letters >= 0.6 and n_refined < REFINE_MAX_PER_PAGE):
            if arr is None:
                arr = np.array(img)
            n_refined += 1
            text, mean2 = _refine_line(arr, (x0, y0, x1, y1), text, mean)
            confs.extend([mean2] * len(ws))
        else:
            confs.extend(cs)
        out_lines.append((key, text, y0))
    out, pos, prev = [], [], None
    for (b, p, _l), text, ly in out_lines:
        if prev is not None and (b, p) != prev:
            out.append("")
            pos.append((None, ""))
        out.append(text)
        pos.append((ly, text))
        prev = (b, p)
    _LINE_POS[0] = pos
    return "\n".join(out), (sum(confs) / len(confs) if confs else None)


def extract_pdf(path, use_ocr):
    try:
        import pymupdf as fitz  # newer PyMuPDF
    except ImportError:
        import fitz  # older PyMuPDF
    from PIL import Image

    pages, confs, methods, tpages = [], [], set(), []
    corner_date, corner_status, corner_img = "", "", ""
    with fitz.open(str(path)) as doc:
        for i, page in enumerate(doc, start=1):
            blocks = page.get_text("blocks", sort=True)
            paras = [b[4].strip() for b in blocks if b[6] == 0 and b[4].strip()]
            text = "\n\n".join(paras)
            if len(re.sub(r"\s", "", text)) >= MIN_CHARS_PER_PAGE:
                pages.append((i, text, None))          # None = digital text (not OCR)
                methods.add("pdf_text")
            elif use_ocr:
                pix = page.get_pixmap(dpi=OCR_DPI, colorspace=fitz.csRGB, alpha=False)
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                _CTX[0] = f"{Path(path).name} hal {i}"
                if i == 1:
                    try:
                        img, corner_date, corner_status, corner_img = mask_corner_date(img)
                    except Exception as e:
                        TABLE_DIAG.append(f"[TANGGAL-POJOK-ERROR] {_CTX[0]}: {type(e).__name__}: {e}")
                t, c = ocr_page(img)
                if _TABLE_USED[0]:
                    tpages.append(i)
                pages.append((i, t, c if c is not None else 0.0))
                methods.add("pdf_ocr")
                if c is not None:
                    confs.append(c)
            else:
                pages.append((i, text, None))
                methods.add("pdf_tanpa_teks")
        n_pages = len(doc)
        meta = {"title": (doc.metadata or {}).get("title") or "", "table_pages": tpages, "corner_date": corner_date,
                "corner_status": corner_status, "corner_img": corner_img}
    if methods == {"pdf_text"}:
        method = "pdf_text"
    elif methods == {"pdf_ocr"}:
        method = "pdf_ocr"
    elif "pdf_tanpa_teks" in methods:
        method = "pdf_tanpa_teks(OCR_nonaktif)"
    else:
        method = "pdf_mixed"
    return pages, method, (sum(confs) / len(confs) if confs else None), n_pages, meta


def extract_docx(path):
    import docx

    d = docx.Document(str(path))
    out = []
    try:
        items = d.iter_inner_content()
    except AttributeError:  # older python-docx
        items = list(d.paragraphs) + list(d.tables)
    for it in items:
        if it.__class__.__name__ == "Paragraph":
            if it.text.strip():
                out.append(it.text.strip())
        else:
            for row in it.rows:
                cells, last = [], None
                for c in row.cells:
                    t = c.text.strip().replace("\n", " ")
                    if t and t != last:
                        cells.append(t)
                    last = t
                if cells:
                    out.append(" | ".join(cells))
    return [(1, "\n\n".join(out), None)], "docx", None, 1, {"title": d.core_properties.title or ""}


def convert_doc_to_docx(path, tmp_dir):
    """Convert .doc -> .docx with LibreOffice, or Microsoft Word (Windows, pywin32)."""
    tmp_dir.mkdir(parents=True, exist_ok=True)
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        for c in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                  r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
            if os.path.exists(c):
                soffice = c
                break
    if soffice:
        subprocess.run([soffice, "--headless", "--convert-to", "docx", "--outdir", str(tmp_dir), str(path)],
                       capture_output=True, timeout=180)
        out = tmp_dir / (path.stem + ".docx")
        if out.exists():
            return out
    try:  # Word via COM
        import win32com.client  # type: ignore
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        d = word.Documents.Open(str(path.resolve()))
        out = tmp_dir / (path.stem + ".docx")
        d.SaveAs2(str(out.resolve()), FileFormat=16)
        d.Close()
        word.Quit()
        if out.exists():
            return out
    except Exception:
        pass
    return None


def extract_image(path):
    from PIL import Image
    img = Image.open(str(path))
    t, c = ocr_page(img)
    return [(1, t, c if c is not None else 0.0)], "image_ocr", c, 1


def extract_txt(path):
    t = Path(path).read_text(encoding="utf-8", errors="replace")
    return [(1, t, None)], "txt", None, 1


def dump_excel(path, out_dir, doc_id):
    out_dir.mkdir(parents=True, exist_ok=True)
    sheets = pd.read_excel(path, sheet_name=None, dtype=str, header=None)
    info = []
    for name, df in sheets.items():
        fn = out_dir / f"{doc_id}__{safe_name(str(name), 40)}.csv"
        df.to_csv(fn, index=False, header=False, encoding="utf-8-sig")
        info.append(f"{name}:{len(df)}x{df.shape[1]}")
    return len(sheets), "; ".join(info)


# =============================================================================
# SEGMENTATION AND CLEANING
# =============================================================================
def _hard_split(text, s, e, max_words):
    toks = [(s + m.start(), s + m.end()) for m in re.finditer(r"\S+", text[s:e])]
    return [(toks[i][0], toks[min(i + max_words, len(toks)) - 1][1]) for i in range(0, len(toks), max_words)]


def _split_long(text, s, e):
    seg = text[s:e]
    pieces, cur = [], 0
    for m in re.finditer(r"(?<=[\.\;\:\!\?])\s+", seg):
        if words(seg[cur:m.start()]) >= SEG_MAX_WORDS * 0.6:
            pieces.append((s + cur, s + m.start()))
            cur = m.end()
    pieces.append((s + cur, e))
    out = []
    for ps, pe in pieces:
        out.extend(_hard_split(text, ps, pe, SEG_MAX_WORDS) if words(text[ps:pe]) > SEG_MAX_WORDS else [(ps, pe)])
    return out


def segment_page(text, breaks=()):
    """Return a list of (char_start, char_end) in the page text. breaks = title positions (segments are not merged across them)."""
    paras = []
    for m in re.finditer(r"\S[\s\S]*?(?=\n\s*\n|\Z)", text):
        g = m.group().rstrip()
        if g:
            paras.append((m.start(), m.start() + len(g)))
    pieces = []
    for s, e in paras:
        pieces.extend(_split_long(text, s, e) if words(text[s:e]) > SEG_MAX_WORDS else [(s, e)])
    segs, cs, ce = [], None, None
    for s, e in pieces:
        if cs is None:
            cs, ce = s, e
            continue
        crosses = any(ce <= b <= s for b in breaks)
        if (not crosses) and words(text[cs:ce]) < SEG_MIN_WORDS and words(text[cs:ce]) + words(text[s:e]) <= SEG_MAX_WORDS:
            ce = e
        else:
            segs.append((cs, ce))
            cs, ce = s, e
    if cs is not None:
        segs.append((cs, ce))
    return [(s, e) for s, e in segs if words(text[s:e]) >= SEG_DROP_BELOW]


def light_clean(t):
    """Light cleaning for entity recognition: keeps capitals, digits and punctuation."""
    t = unicodedata.normalize("NFKC", t).replace("\u00ad", "")
    t = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", t)   # control characters from PDFs (they break Excel)
    t = re.sub(r"-\s*\n\s*", "", t)          # words hyphenated at the end of a line
    t = re.sub(r"\s+", " ", t).strip()
    for pat, rep in OCR_FIXES_COMPILED:
        t = pat.sub(rep, t)
    t = ROMAN_MONTH_RE.sub(lambda m: "/" + m.group(1).replace("1", "I") + "/", t)
    return t


def repair_known_governor_stamp(text):
    """Restore a strongly identified official-stamp phrase; keep all other text.

    Restoration happens only when 'TENGAH' lies within two lines of the name cues
    'GANJAR/GANYAR/NASI' and 'PRANOW'. This is not a general OCR validation:
    corrected results are recorded for manual visual checking.
    """
    lines = text.splitlines()
    for i, line in enumerate(lines):
        if not re.search(r"\bTENGAH\b", line, re.I):
            continue
        for j in range(i, min(i + 3, len(lines))):
            block = " ".join(lines[i:j + 1])
            name_hint = re.search(r"\b(?:GANJAR|GANYAR|GANIAR|N[AI]SI)\b", block, re.I)
            surname_hint = re.search(r"\bPRANOW(?:O|0|OO)?\b", block, re.I)
            if name_hint and surname_hint:
                if re.search(r"\bGUBERNUR\s+JAWA\s+TENGAH\b.*\bGANJAR\s+PRANOWO\b", block, re.I):
                    return text, False
                lines[i:j + 1] = ["GUBERNUR JAWA TENGAH, GANJAR PRANOWO"]
                return "\n".join(lines), True
    return text, False


def heavy_clean(t, remove_stop=False):
    """Heavy cleaning for machine-learning features: lower case, no URLs or punctuation."""
    t = t.lower()
    t = re.sub(r"https?://\S+|www\.\S+|\S+@\S+\.\S+", " ", t)
    t = re.sub(r"[^0-9a-zA-Z\u00c0-\u024f\s]", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    if remove_stop:
        t = " ".join(w for w in t.split() if w not in STOPWORDS)
    return t


# =============================================================================
# DOCUMENT STRUCTURE: chapters / sections
# =============================================================================
ROMAN = r"[IVXLCDM]+"
ALNUM = "0-9A-Za-zÀ-ɏ"


def _title_pattern(title, nwords=6):
    ws = re.findall(rf"[{ALNUM}]+", title)[:nwords]
    return rf"[^{ALNUM}]+".join(re.escape(w) for w in ws) if ws else None


def _toc_level(title):
    t = title.strip()
    if re.match(r"^BAB\s+" + ROMAN + r"\b", t, re.I):
        return 1
    if re.match(r"^" + ROMAN + r"\s*\.\s*[0-9A-Z]\b", t):   # I.1. / III.D.
        return 2
    if re.match(r"^[A-Z]\s*\.\s", t):                       # A. Sektor ...
        return 3
    if t.isupper():
        return 1                                            # KATA SAMBUTAN, DAFTAR ISI, ... (foreword, table of contents)
    return 2


def _outline_from_toc_text(pages):
    """Parse a dotted-leader table of contents (....), then find each heading in the document body."""
    toc_pnos = []
    for pno, t, _c in pages[:25]:
        if re.match(r"(?i)\s*DAFTAR\s+(GAMBAR|TABEL|LAMPIRAN|GRAFIK|PETA)", t) and toc_pnos:
            break                                   # lists of figures/tables are not chapter structure
        if sum(1 for b in t.split("\n\n") if re.search(r"\.{4,}", b)) >= 5:
            toc_pnos.append(pno)
    if not toc_pnos:
        return []
    if any(c is not None for pno, _t, c in pages if pno in toc_pnos):
        return []                                   # OCR tables of contents are too noisy -> use heading patterns
    entries = []
    for pno, t, _c in pages:
        if pno not in toc_pnos:
            continue
        buf = ""
        for line in t.split("\n"):
            line = line.strip()
            if not line:
                buf = ""
                continue
            buf = (buf + " " + line).strip()
            if re.search(r"\.{3,}", line):
                m = re.match(r"^(.*?)\s*\.{3,}\s*(\S*)\s*$", buf)
                buf = ""
                if m and m.group(1).strip():
                    title = re.sub(r"\s+", " ", m.group(1)).strip()
                    if re.match(r"(?i)^(gambar|tabel|grafik|peta|diagram)\s+\d", title):
                        continue
                    pg = int(m.group(2)) if re.fullmatch(r"\d{1,3}", m.group(2) or "") else None
                    entries.append((_toc_level(title), title, pg))
    if len(entries) < 4:
        return []
    page_text = {pno: t for pno, t, _c in pages}
    first_body = max(toc_pnos) + 1
    # calibrate the offset between printed and PDF page numbers on the first chapter (BAB)
    offset, bab_pdf_first = None, None
    for lvl, title, pg in entries:
        if lvl == 1 and pg is not None and re.match(r"^BAB\b", title, re.I):
            tp = _title_pattern(" ".join(title.split()[:2]), 2)
            pat = re.compile(r"(?m)^[ \t]*" + tp + rf"(?![{ALNUM}])")
            for pno in sorted(p for p in page_text if p >= first_body):
                if pat.search(page_text[pno]):
                    offset, bab_pdf_first = pno - pg, pno
                    break
            break
    outline, prev_page = [], 1
    for lvl, title, pg in entries:
        body = re.sub(r"^(?:" + ROMAN + r"\s*\.\s*[0-9A-Z]\.?|[A-Z]\s*\.)\s+", "", title) if lvl > 1 else title
        tp = _title_pattern(body)
        if not tp:
            continue
        pat = re.compile(r"(?m)^[ \t]*(?:" + ROMAN + r"\s*\.\s*[0-9A-Z]\.?\s*|[A-Z]\s*\.\s*)?" + tp, re.I)
        if pg is not None and offset is not None:
            cands = [p for p in (pg + offset - 1, pg + offset, pg + offset + 1) if p in page_text and p >= first_body]
        elif pg is None:
            last = (bab_pdf_first - 1) if bab_pdf_first else first_body + 2
            cands = [p for p in sorted(page_text) if prev_page <= p <= last]
        else:
            cands = [p for p in sorted(page_text) if p >= max(prev_page, first_body)]
        found = False
        for p in cands:
            m = pat.search(page_text[p])
            if m:
                outline.append((lvl, title, p, m.start()))
                prev_page, found = p, True
                break
        if not found and pg is not None and offset is not None and (pg + offset) in page_text:
            outline.append((lvl, title, pg + offset, 0))     # heading not found exactly: assume the start of the page
    outline.sort(key=lambda x: (x[2], x[3]))
    return outline if len(outline) >= 3 else []


def _next_line_title(g, maxlen=80):
    g = (g or "").strip()
    if g and len(g) <= maxlen and not re.match(r"(?i)(pasal\b|\(\d|\d+\.)", g) and not g.endswith((";", ":", ",")):
        return g
    return ""


def _outline_from_patterns(pages, corpus):
    c = corpus.lower()
    specs = []   # (level, regex, builder)
    specs.append((1, re.compile(r"(?m)^[ \t]*(BAB\s+" + ROMAN + r")[ \t]*\.?(?:[ \t]+([A-Z][A-Z ,\-/()&]{3,100})|[ \t]*(?:\n\s*([A-Z][^\n]{2,110}))?)[ \t]*$"),
                  lambda g: re.sub(r"\s+", " ", g[0]).strip() + (lambda t: (" " + t.strip()) if t and t.strip().upper() == t.strip() else "")(g[1] or g[2])))
    if "peraturan" in c:
        ords = r"(?:Kesatu|Kedua|Ketiga|Keempat|Kelima|Keenam|Ketujuh|Kedelapan|Kesembilan|Kesepuluh|Kesebelas|Kedua\s+Belas|[A-Z][a-z]+)"
        specs.append((2, re.compile(r"(?m)^[ \t]*(Bagian\s+" + ords + r")[ \t]*(?:\n\s*([A-Z][^\n]{1,100}))?[ \t]*$"),
                      lambda g: g[0].strip() + ((": " + _next_line_title(g[1])) if _next_line_title(g[1]) else "")))
        specs.append((3, re.compile(r"(?m)^[ \t]*(Paragraf\s+\d+)[ \t]*(?:\n\s*([A-Z][^\n]{1,100}))?[ \t]*$"),
                      lambda g: g[0].strip() + ((": " + _next_line_title(g[1])) if _next_line_title(g[1]) else "")))
        specs.append((4, re.compile(r"(?m)^[ \t]*(Pasal\s+\d+[A-Z]?)[ \t]*$"), lambda g: g[0].strip()))
        specs.append((1, re.compile(r"(?m)^[ \t]*(LAMPIRAN\b[^\n]{0,60}?)[ \t]*$"), lambda g: re.sub(r"\s+", " ", g[0]).strip()))
    if "putusan" in c:
        specs.append((1, re.compile(r"(?m)^[ \t]*(TENTANG\s+(?:DUDUK\s+(?:SENGKETA|PERKARA)|PERTIMBANGAN\s+HUKUM)|MENGADILI|"
                                    r"DALAM\s+(?:EKSEPSI|POKOK\s+SENGKETA|PENUNDAAN))\b[ \t]*:?[ \t]*$"),
                      lambda g: re.sub(r"\s+", " ", g[0]).strip()))
        specs.append((2, re.compile(r"(?m)^[ \t]*([IVX]{1,5}\.\s+TENTANG\s+[^\n]+(?:\n[A-Z][A-Z ,\-/]{2,60})?)[ \t]*$"),
                      lambda g: re.sub(r"\s+", " ", g[0]).strip()))
    if "ilmiah" in c:
        ttl = r"([A-Z][A-Za-z0-9 ,&:\-\?\(\)']{2,100})"
        specs.append((1, re.compile(r"(?m)^[ \t]*(\d{1,2})[ \t]*\n[ \t]*" + ttl + r"[ \t]*$"),
                      lambda g: g[0] + " " + g[1].strip() if len(g[1].split()) <= 14 else None))
        specs.append((2, re.compile(r"(?m)^[ \t]*(\d{1,2}\.\d{1,2})[ \t]*\n[ \t]*" + ttl + r"[ \t]*$"),
                      lambda g: g[0] + " " + g[1].strip() if len(g[1].split()) <= 14 else None))
    out = []
    for pno, t, _c in pages:
        for lvl, rx, build in specs:
            for m in rx.finditer(t):
                label = build(m.groups())
                if label:
                    out.append((lvl, label, pno, m.start()))
    out.sort(key=lambda x: (x[2], x[3]))
    # chapters inside an appendix (forms) become subsections of the appendix, not chapters of the main body
    fixed, in_annex, last_annex = [], False, None
    for lvl, label, pno, pos in out:
        if label.upper().startswith("LAMPIRAN"):
            if label == last_annex:
                continue
            in_annex, last_annex = True, label
        elif in_annex and lvl == 1:
            lvl = 2
        fixed.append((lvl, label, pno, pos))
    return fixed


def build_outline(pages, corpus):
    """Return (outline, method). outline = [(level, title, page, char_position)]."""
    try:
        o = _outline_from_toc_text(pages)
        if o:
            return o, "daftar_isi"
        o = _outline_from_patterns(pages, corpus)
        if o:
            return o, "pola_judul"
    except Exception:
        pass
    return [], "tidak_terdeteksi"


def build_states(outline):
    keys, states, stack = [], [], {}
    for lvl, title, pg, pos in outline:
        for k in [k for k in stack if k >= lvl]:
            del stack[k]
        stack[lvl] = title
        sec = " > ".join(stack[k] for k in sorted(stack) if k >= 2) or "-"
        keys.append((pg, pos))
        states.append((stack.get(1, "-"), sec[:200]))
    return keys, states


def lookup_state(keys, states, pno, start):
    i = bisect.bisect_right(keys, (pno, start)) - 1
    return states[i] if i >= 0 else ("-", "-")


# =============================================================================
# DOCUMENT METADATA + OVERRIDE FILE
# =============================================================================
OVERRIDE_COLS = ["Source_Name", "Document_Title", "Document_Year", "Publisher", "Tanggal_Publikasi"]


def valid_title(t):
    t = (t or "").strip()
    if len(t) < 5 or re.search(r"(?i)^(microsoft (word|powerpoint|excel)|untitled|document\d*|slide\d*)|\.(docx?|pdf|indd|tmp)$", t):
        return ""
    return t


def derive_year(*texts):
    """Document year. Prefer the pattern 'TAHUN yyyy' (e.g. in a line NOMOR ... TAHUN 2020); future years are rejected
    (OCR noise such as '/2029' could otherwise be read as Document_Year)."""
    now = time.localtime().tm_year
    for t in texts:
        for m in re.finditer(r"(?i)\btahun\s+((?:19|20)\d{2})\b", t or ""):
            if int(m.group(1)) <= now:
                return m.group(1)
    for t in texts:
        for m in re.finditer(r"\b((?:19|20)\d{2})\b", t or ""):
            if int(m.group(1)) <= now:
                return m.group(1)
    return ""


def norm_date(s):
    """Normalise a manually entered date to YYYY-MM-DD. Accepts 15/06/2020, 15-06-2020, 2020-06-15, '15 Juni 2020'."""
    s = (s or "").strip()
    if not s:
        return ""
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    m = CORNER_DATE_RE.search(s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    return first_date_iso(s) or s


def apply_override(docs, work_dir, log):
    """Read metadata_override.xlsx (manual entries), override the automatic values, then rewrite the file."""
    path = work_dir / "metadata_override.xlsx"
    user = {}
    if path.exists():
        try:
            old = pd.read_excel(path, dtype=str).fillna("")
            for _, r in old.iterrows():
                user[r["Source_File"]] = {c: str(r[c]).strip() for c in OVERRIDE_COLS if c in old.columns and str(r[c]).strip()}
        except Exception as e:
            log.append(f"metadata_override.xlsx tidak terbaca: {e}")
    rows = []
    for rec, segs in docs:
        if not rec["Jumlah_Segmen"]:
            continue
        row = {"Source_File": rec["Source_File"], "Corpus_ID": rec["Corpus_ID"]}
        for c in OVERRIDE_COLS:
            row["Auto_" + c] = rec[c]
        row["Catatan_Otomatis"] = rec["Catatan"]
        ov = user.get(rec["Source_File"], {})
        if ov.get("Tanggal_Publikasi"):
            ov["Tanggal_Publikasi"] = norm_date(ov["Tanggal_Publikasi"])
        for c in OVERRIDE_COLS:
            row[c] = ov.get(c, "")
            if ov.get(c):
                rec[c] = ov[c]
                for s in segs:
                    s[c] = ov[c]
        # date entered manually but not the year: derive Document_Year from that date
        if ov.get("Tanggal_Publikasi") and not ov.get("Document_Year") and re.match(r"^\d{4}-", ov["Tanggal_Publikasi"]):
            rec["Document_Year"] = ov["Tanggal_Publikasi"][:4]
            for s in segs:
                s["Document_Year"] = rec["Document_Year"]
        if ov.get("Tanggal_Publikasi"):
            rec["Catatan"] = (rec["Catatan"] + " | " if rec["Catatan"] else "") + "Tanggal_Publikasi diisi manual (metadata_override.xlsx)"
        rows.append(row)
    try:
        safe_write(path, lambda f: pd.DataFrame(rows).to_excel(f, index=False), log)
    except Exception as e:
        log.append(f"metadata_override.xlsx tidak bisa ditulis (sedang dibuka di Excel?): {e}")


# =============================================================================
# EXCEL WORKBOOK: one sheet per corpus category + Summary
# =============================================================================
_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _xl_clean(df):
    def f(v):
        if not isinstance(v, str):
            return v
        v = _ILLEGAL.sub("", v)[:32000]
        return " " + v if v.startswith("=") else v      # prevent Excel from treating it as a formula
    df = df.copy()
    for c in df.columns:
        # pandas 3: text columns have dtype 'str' (not object), so check both
        if df[c].dtype == object or pd.api.types.is_string_dtype(df[c]):
            df[c] = df[c].map(f)
    return df


def _sheet_name(corpus, used):
    base = re.sub(r"^laporan\s+", "", corpus, flags=re.I).strip()
    base = re.sub(r"[\[\]:*?/\\]", "", base).replace(" ", "_")[:18] or "Korpus"
    name, i = f"{base}_NLP_Ready", 2
    while name in used:
        name = f"{base}_{i}_NLP_Ready"
        i += 1
    used.add(name)
    return name


def write_excel(path, df_seg, df_doc, g, usable):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wide = {"Text_Raw": 70, "Text_NER": 60, "Text_Final_NLP_Cleaned": 70, "Document_Title": 34, "Chapter": 30,
            "Section": 36, "Source_File": 44, "Source_Name": 24, "Publisher": 24, "Judul_Berita": 30, "Segment_ID": 18}
    wrap = {"Text_Raw", "Text_NER", "Text_Final_NLP_Cleaned", "Document_Title", "Chapter", "Section", "Source_File",
            "Judul_Berita", "Source_Name", "Publisher"}
    hdr_fill = PatternFill("solid", fgColor="D9E1F2")

    sheets, used = [], set()
    for corpus, sub in df_seg.groupby("Corpus_ID", sort=False):
        sheets.append((_sheet_name(corpus, used), sub))
    dcols = ["Final_Doc_ID", "Doc_ID", "Corpus_ID", "Source_Name", "Document_Title", "Document_Year", "Publisher",
             "Page_Count", "Jumlah_Segmen", "Jumlah_Token_Awal", "Jumlah_Token_Final", "Struktur_Bab",
             "Extraction_Method", "OCR_Confidence", "NLP_Status", "Source_File"]
    sdoc = df_doc[df_doc["NLP_Status"].isin(usable)][dcols]
    chap = (df_seg.groupby(["Final_Doc_ID", "Document_Title", "Chapter"], sort=False)
            .agg(Segmen=("Segment_ID", "count"), Token_Final=("Jumlah_Token_Final", "sum"),
                 Page_Start=("Page_Start", "min"), Page_End=("Page_End", "max")).reset_index())
    sheets += [("Summary", g), ("Summary_Document", sdoc), ("Summary_Chapter", chap)]

    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for name, df in sheets:
            _xl_clean(df).to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for j, col in enumerate(df.columns, start=1):
                ws.column_dimensions[get_column_letter(j)].width = wide.get(col, 16)
                ws.cell(row=1, column=j).font = Font(bold=True)
                ws.cell(row=1, column=j).fill = hdr_fill
                al = Alignment(vertical="top", wrap_text=(col in wrap))
                for r in range(2, len(df) + 2):
                    ws.cell(row=r, column=j).alignment = al


# =============================================================================
# PROCESS ONE FILE
# =============================================================================
def process_file(path, parts, args, ocr_ready, work_dir):
    ext = path.suffix.lower()
    source_type, corpus, sub = classify_source(parts)
    rec = OrderedDict(
        Final_Doc_ID="", Doc_ID="", Corpus_ID=corpus, Source_Type=source_type,
        Evidence_Function=evidence_function(corpus, source_type), Subfolder=sub,
        Doc_Type="", Doc_Number="", Issuer="", Doc_Date="",
        Source_Name="", Document_Title="", Document_Year="", Publisher="", Struktur_Bab="",
        Media="", Media_Group="", Judul_Berita="", Penulis="", Tanggal_Publikasi="",
        Source_File="/".join(parts), Ext=ext, Hash_Raw_File="",
        Extraction_Method="", OCR_Confidence="", Page_Count="", Jumlah_Segmen=0,
        Jumlah_Token_Awal=0, Jumlah_Token_Final=0, Hash_Text_Final="",
        G0_Status="", NLP_Status="", Dup_Of="", Dup_Candidate="", Catatan="",
    )
    segs = []

    name = path.name
    if name.startswith("~$") or name.lower() in SKIP_NAMES or name.startswith("."):
        rec["Extraction_Method"] = "dilewati"
        rec["NLP_Status"] = "dikeluarkan_format"
        rec["Catatan"] = "file sementara/sistem"
        return rec, segs, None
    if ext in SKIP_VIDEO or ext in SKIP_AUDIO:
        rec["Hash_Raw_File"] = sha256_file(path)
        rec["Extraction_Method"] = "dilewati"
        rec["NLP_Status"] = "dikeluarkan_format"
        rec["Catatan"] = "video/audio tidak diproses"
        return rec, segs, None

    rec["Hash_Raw_File"] = sha256_file(path)
    _CTX_HASH[0] = rec["Hash_Raw_File"][:8]
    cache_key = f"{CACHE_VERSION}_{rec['Hash_Raw_File'][:24]}_{int(ocr_ready)}_{OCR_DPI}_{OCR_PSM}_{KNOWN_HASH[0]}"
    cache_file = work_dir / "_cache" / f"{cache_key}.json"
    cached = None
    if cache_file.exists():
        try:
            cached = json.loads(cache_file.read_text(encoding="utf-8"))
        except Exception:
            cached = None

    try:
        if cached:
            pages_info = cached
        else:
            pages_info = None
            if ext == ".pdf":
                pages_info = extract_pdf(path, ocr_ready)
            elif ext == ".docx":
                pages_info = extract_docx(path)
            elif ext == ".doc":
                conv = convert_doc_to_docx(path, work_dir / "_doc_converted")
                if conv is None:
                    rec["Extraction_Method"] = "doc"
                    rec["NLP_Status"] = "perlu_konversi_doc"
                    rec["Catatan"] = "Pasang LibreOffice atau buka di Word lalu simpan sebagai .docx"
                    return rec, segs, None
                pages_info = extract_docx(conv)
                pages_info = (pages_info[0], "doc->docx", None, 1)
            elif ext in IMG_EXT:
                if ocr_ready:
                    pages_info = extract_image(path)
                else:
                    rec["Extraction_Method"] = "image_tanpa_ocr"
                    rec["NLP_Status"] = "tanpa_teks"
                    rec["Catatan"] = "OCR tidak tersedia"
                    return rec, segs, None
            elif ext == ".txt":
                pages_info = extract_txt(path)
            elif ext in EXCEL_EXT:
                rec["Extraction_Method"] = "excel_tabel"
                rec["NLP_Status"] = "tabular_bukan_nlp"
                n, info = dump_excel(path, work_dir / "tabel_xlsx", safe_name(path.stem, 40))
                rec["Page_Count"] = n
                rec["Catatan"] = f"Disimpan sebagai CSV di tabel_xlsx/ ({info})"
                return rec, segs, None
            else:
                rec["Extraction_Method"] = "format_tidak_didukung"
                rec["NLP_Status"] = "dikeluarkan_format"
                return rec, segs, None
            cache_file.parent.mkdir(parents=True, exist_ok=True)
            cache_file.write_text(json.dumps(pages_info, ensure_ascii=False), encoding="utf-8")
    except Exception as e:
        rec["Extraction_Method"] = ext.strip(".")
        rec["NLP_Status"] = "gagal_ekstraksi"
        rec["Catatan"] = f"{type(e).__name__}: {e}"[:300]
        return rec, segs, traceback.format_exc()

    pages, method, conf, n_pages = pages_info[:4]
    meta = pages_info[4] if len(pages_info) > 4 else {}
    rec["Extraction_Method"] = method
    rec["OCR_Confidence"] = round(conf, 1) if conf is not None else ""
    rec["Page_Count"] = n_pages

    pages = [tuple(p) for p in pages]
    stamp_phrase_repaired = False
    repaired_pages = []
    for pno, ptxt, pconf in pages:
        if not STAMP_FILTER:
            ptxt, changed = repair_known_governor_stamp(ptxt)
            stamp_phrase_repaired = stamp_phrase_repaired or changed
        repaired_pages.append((pno, ptxt, pconf))
    pages = repaired_pages
    full_text = "\n".join(p[1] for p in pages)
    head = (pages[0][1] if pages else "")[:2500]
    rec["Doc_Type"] = guess_doc_type(path.stem, head, corpus)
    m = re.search(r"(?i)\bnomor\s*[:：]\s*([^\n]{3,60})", head)
    rec["Doc_Number"] = m.group(1).strip() if m else ""
    iss = []
    ISS_RE = re.compile(r"(?i)(kantor pertanahan[^\n]*|pengadilan[^\n]*|pemerintah provinsi[^\n]*|pemerintah kabupaten[^\n]*|"
                        r"gubernur[^\n]*|bupati[^\n]*|kementerian[^\n]*|badan pertanahan[^\n]*|balai besar[^\n]*|"
                        r"sekretariat daerah[^\n]*)")
    cut = KOP_END_RE.search(head)
    kop = head[:cut.start()] if (cut and cut.start() > 15) else head     # letterhead only (above the document title)
    for src in ((kop, head) if kop is not head else (head,)):
        for m in ISS_RE.finditer(src):
            g = m.group(1).strip()[:90]
            if g.upper() == g and g not in iss:          # letterheads are in capitals; ordinary sentences are ignored
                iss.append(g)
        if iss:
            break
    rec["Issuer"] = " / ".join(iss[:3])
    rec["Doc_Date"] = first_date_iso(head)
    if NEWS_RE.search(corpus):   # news category: heuristic, MUST be checked manually
        rec["Media"] = sub.split("/")[0] if sub else ""
        rec["Judul_Berita"] = path.stem
        rec["Tanggal_Publikasi"] = first_date_iso(head[:1500])
        rec["Catatan"] = "Media/Judul/Tanggal berita adalah tebakan otomatis, cek manual; Penulis & Media_Group isi manual"

    # publication date from a stamp/handwriting in the top-right corner of page 1 (all categories; for news the text takes precedence)
    if meta.get("corner_date") and not rec["Tanggal_Publikasi"]:
        rec["Tanggal_Publikasi"] = meta["corner_date"]
        rec["Catatan"] = (rec["Catatan"] + " | " if rec["Catatan"] else "") + \
            ("Tanggal_Publikasi dibaca OCR dari pojok kanan atas hal. 1, cek manual"
             + (f" (gambar: {meta['corner_img']})" if meta.get("corner_img") else ""))
    elif meta.get("corner_status") == "perlu_manual" and not rec["Tanggal_Publikasi"]:
        rec["Catatan"] = (rec["Catatan"] + " | " if rec["Catatan"] else "") + \
            ("Ada tulisan tangan/cap di pojok kanan atas hal. 1 yang tidak terbaca OCR (sudah dibuang dari teks). "
             "Isi Tanggal_Publikasi di metadata_override.xlsx" + (f"; gambar: {meta['corner_img']}" if meta.get("corner_img") else ""))

    if stamp_phrase_repaired:
        rec["Catatan"] = (rec["Catatan"] + " | " if rec["Catatan"] else "") + \
            "Frasa stempel GUBERNUR JAWA TENGAH, GANJAR PRANOWO dipulihkan dari petunjuk OCR; verifikasi visual pada scan asli dianjurkan."

    # document metadata (automatic guess; can be overridden in metadata_override.xlsx)
    is_news = bool(NEWS_RE.search(corpus))
    rec["Document_Title"] = rec["Judul_Berita"] or valid_title(meta.get("title")) or re.sub(r"^\d+\.\s*", "", path.stem)
    rec["Document_Year"] = (((rec["Doc_Date"] if (not is_news and rec["Doc_Date"]) else (rec["Tanggal_Publikasi"] or rec["Doc_Date"])))[:4]) or derive_year(path.stem, head)
    pub = rec["Media"] if (is_news and rec["Media"]) else (iss[-1] if iss else "")
    rec["Publisher"] = pub
    rec["Source_Name"] = pub or corpus

    # document structure (chapters/sections)
    outline, rec["Struktur_Bab"] = build_outline(pages, corpus)
    keys, states = build_states(outline)

    # segmentation
    for pno, ptxt, pconf in pages:
        breaks = [pos for (pg_, pos) in keys if pg_ == pno and pos > 0]
        for s, e in segment_page(ptxt, breaks):
            raw = ptxt[s:e]
            ner = light_clean(raw)
            fin = heavy_clean(ner, args.stopwords)
            if not fin:
                continue
            chapter, section = lookup_state(keys, states, pno, s)
            segs.append(OrderedDict(
                Segment_ID="", Final_Doc_ID="", Doc_ID="", Corpus_ID=corpus, Source_Type=source_type,
                Media=rec["Media"], Judul_Berita=rec["Judul_Berita"], Tanggal_Publikasi=rec["Tanggal_Publikasi"],
                Source_Name=rec["Source_Name"], Document_Title=rec["Document_Title"],
                Document_Year=rec["Document_Year"], Publisher=rec["Publisher"],
                Chapter=chapter, Section=section, Page_Start=pno, Page_End=pno, Char_Start=s, Char_End=e, OCR_Conf=(round(pconf, 1) if pconf is not None else ""),
                Text_Raw=raw, Text_NER=ner, Text_Final_NLP_Cleaned=fin,
                Jumlah_Token_Awal=ntok(raw), Jumlah_Token_Final=words(fin),
                Hash_Text_Final=sha256_text(fin), NLP_Status="", Source_File=rec["Source_File"],
            ))
    rec["Jumlah_Segmen"] = len(segs)
    rec["Jumlah_Token_Awal"] = sum(s["Jumlah_Token_Awal"] for s in segs)
    rec["Jumlah_Token_Final"] = sum(s["Jumlah_Token_Final"] for s in segs)
    rec["Hash_Text_Final"] = sha256_text(" ".join(s["Text_Final_NLP_Cleaned"] for s in segs)) if segs else ""

    if method == "image_ocr" and (conf is None or conf < IMG_MIN_CONF):
        rec["NLP_Status"] = "tanpa_teks"
        rec["Catatan"] = f"foto/gambar tanpa tulisan terbaca (OCR conf {conf if conf is None else round(conf, 1)} < {IMG_MIN_CONF})"
        segs = []
        rec["Jumlah_Segmen"] = rec["Jumlah_Token_Awal"] = rec["Jumlah_Token_Final"] = 0
        rec["Hash_Text_Final"] = ""
    elif words(full_text) < MIN_WORDS_DOC or not segs:
        rec["NLP_Status"] = "tanpa_teks"
        if method in ("pdf_ocr", "image_ocr", "pdf_mixed"):
            rec["Catatan"] = (rec["Catatan"] + " | " if rec["Catatan"] else "") + "hasil OCR sangat sedikit/foto tanpa tulisan"
    elif "ocr" in method or method == "pdf_mixed":
        rec["NLP_Status"] = "perlu_review_ocr" if (conf is not None and conf < OCR_CONF_REVIEW) else "siap_ocr"
    else:
        rec["NLP_Status"] = "siap"
    if meta.get("table_pages") and segs:
        note = (f"Halaman {', '.join(map(str, meta['table_pages']))} berisi tabel bergaris: sel teks dibaca OCR per sel; "
                "kolom tanda tangan/centang hanya deteksi coretan ([coretan]/[kosong]), bukan hasil membaca tulisan")
        rec["Catatan"] = (rec["Catatan"] + " | " if rec["Catatan"] else "") + note
    return rec, segs, None


# =============================================================================
# SAFE FILE WRITING (file open in Excel -> save under another name instead of crashing)
# =============================================================================
def safe_write(path, writer, log):
    """writer(path) writes the file. If refused (usually because it is open in Excel), save under a time-stamped name."""
    try:
        writer(path)
        return path
    except PermissionError:
        alt = path.with_name(f"{path.stem}_{time.strftime('%Y%m%d_%H%M%S')}{path.suffix}")
        writer(alt)
        msg = f"[PERINGATAN] {path.name} sedang dibuka di program lain (Excel?). Hasil disimpan sebagai {alt.name}. Tutup file lalu jalankan ulang untuk menimpa yang asli."
        print(msg)
        log.append(msg)
        return alt


# =============================================================================
# FILLING EMPTY CELLS (output files only, so that every column shows a value)
# =============================================================================
MANUAL_COLS = {"Penulis": "(isi manual)", "Media_Group": "(isi manual)", "G0_Status": "(isi manual)", "Publisher": "(isi manual)"}


def fill_segmen(df, doc_by_id):
    """Fill empty metadata columns with meaningful placeholder values. Text columns are not touched."""
    df = df.copy()
    stem = df["Source_File"].map(lambda x: Path(str(x)).stem)
    df["Media"] = df["Media"].where(df["Media"].astype(str).str.strip() != "", "Bukan berita")
    df["Judul_Berita"] = df["Judul_Berita"].where(df["Judul_Berita"].astype(str).str.strip() != "", stem)
    ddate = df["Doc_ID"].map(lambda d: doc_by_id.get(d, {}).get("Doc_Date", ""))
    tp = df["Tanggal_Publikasi"].astype(str).str.strip()
    df["Tanggal_Publikasi"] = tp.where(tp != "", ddate.where(ddate != "", "Tidak tercantum"))
    for c in ("Source_Name", "Document_Title", "Chapter", "Section"):
        df[c] = df[c].where(df[c].astype(str).str.strip() != "", "-")
    df["Publisher"] = df["Publisher"].where(df["Publisher"].astype(str).str.strip() != "", "(isi manual)")
    df["Document_Year"] = df["Document_Year"].where(df["Document_Year"].astype(str).str.strip() != "", "Tidak tercantum")
    oc = df["OCR_Conf"].astype(str).str.strip()
    df["OCR_Conf"] = oc.where(oc != "", "n/a (teks digital)")
    return df


def fill_dokumen(df):
    df = df.copy()
    for c in df.columns:
        fill = MANUAL_COLS.get(c, "-")
        df[c] = df[c].where(df[c].astype(str).str.strip() != "", fill)
    return df


# =============================================================================
# TEST COMMANDS (--tes-tabel, --tes-cap, --tes-pojok) AND PACKAGE CHECKS (run first, so that errors are clear)
# =============================================================================
def tes_tabel(args):
    """Test the table reader on one PDF page: python tahap1_extract_corpus_v25.py --tes-tabel file.pdf --hal 3"""
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    import cv2
    OCR.setup(args.tesseract)
    print(f"OpenCV {cv2.__version__} | OCR ready: {OCR.ready} {OCR.reason}")
    if not OCR.ready:
        return
    with fitz.open(args.tes_tabel) as doc:
        page = doc[args.hal - 1]
        pix = page.get_pixmap(dpi=OCR_DPI, colorspace=fitz.csGRAY, alpha=False)
    gray = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width)
    g2 = deskew(gray)
    grid = detect_grid(g2)
    if not grid:
        print("No table lines found on this page.")
    else:
        print(f"Grid detected: {len(grid['xs']) - 1} columns x {len(grid['ys']) - 1} rows")
        dbg = cv2.cvtColor(g2, cv2.COLOR_GRAY2BGR)
        for x in grid["xs"]:
            cv2.line(dbg, (x, grid["ys"][0]), (x, grid["ys"][-1]), (0, 0, 255), 3)
        for y in grid["ys"]:
            cv2.line(dbg, (grid["xs"][0], y), (grid["xs"][-1], y), (255, 0, 0), 3)
        out = (Path(args.output) if args.output else Path.cwd()) / f"debug_tabel_hal{args.hal}.png"   # do not write into the Dataset folder
        cv2.imwrite(str(out), cv2.resize(dbg, None, fx=0.4, fy=0.4))
        print("Line-check images saved in:", out)
    try:
        t, _, c = read_table(gray)
    except Exception:
        print("ERROR while reading the table:")
        traceback.print_exc()
        return
    if not t:
        print("Table REJECTED. Reason:", _LAST_REASON[0])
    else:
        print(f"Table read (conf {c and round(c, 1)}):\n")
        print(t[:2500])


def tes_cap(args):
    """Test the reading of a stamp/signature block: python tahap1_extract_corpus_v25.py --tes-cap file.pdf --hal 6"""
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    from PIL import Image
    OCR.setup(args.tesseract)
    print(f"OCR ready: {OCR.ready} {OCR.reason}")
    if not OCR.ready:
        return
    out_dir = Path(args.output) if args.output else Path(".")
    out_dir.mkdir(parents=True, exist_ok=True)
    with fitz.open(args.tes_cap) as doc:
        pix = doc[max(0, args.hal - 1)].get_pixmap(dpi=OCR_DPI, colorspace=fitz.csRGB, alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    _CTX[0] = Path(args.tes_cap).name + f" hal {args.hal}"
    gray = to_ocr_gray(img)
    zone = find_stamp_zone(img)
    print("stamp zone:", zone or "none")
    Image.fromarray(gray).save(out_dir / "cap_tes_gambar_ocr.png")
    if zone:
        zl, rg = read_zone_lines(gray, zone)
        for y, t in zl:
            print(f"  y={y}: {t}")
        print(f"  bands processed: {len(rg)}, read as text: {len(zl)}")
    for line in TABLE_DIAG:
        print(line)
    print(f"Image sent to OCR: {out_dir / 'cap_tes_gambar_ocr.png'}")


def tes_pojok(args):
    """Test the detection of marks/dates in the top-right corner: python tahap1_extract_corpus_v25.py --tes-pojok file.pdf"""
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    from PIL import Image
    OCR.setup(args.tesseract)
    print(f"OCR ready: {OCR.ready} {OCR.reason}")
    if not OCR.ready:
        return
    out_dir = Path(args.output) if args.output else Path(".")
    CORNER_DIR[0] = out_dir / "_tanggal_pojok"
    _CTX[0] = Path(args.tes_pojok).name + " hal 1"
    _CTX_HASH[0] = "tes"
    with fitz.open(args.tes_pojok) as doc:
        pix = doc[0].get_pixmap(dpi=OCR_DPI, colorspace=fitz.csRGB, alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    out, date, status, crop = mask_corner_date(img)
    print(f"status={status or 'no isolated mark'} | date={date or '-'} | crop={crop or '-'}")
    out_dir.mkdir(parents=True, exist_ok=True)
    out.save(out_dir / "pojok_tes_hasil_mask.png")
    print(f"Page after whitening the marks: {out_dir / 'pojok_tes_hasil_mask.png'}")


def check_dependencies():
    """Check the required packages. If any is missing, print the pip command and stop."""
    global TABLE_MODE
    try:
        import cv2  # noqa: F401
    except ImportError:
        if TABLE_MODE:
            print("\n[STOPPED] opencv-python-headless is not installed for this Python but is needed to read ruled tables.")
            print(f'Run: "{sys.executable}" -m pip install opencv-python-headless')
            print("(Python used by this script: " + sys.executable + ")")
            print("To run without the ruled-table reader, use the option --tanpa-tabel")
            sys.exit(1)
    import importlib
    needed = [("pandas", "pandas"), ("openpyxl", "openpyxl"), ("PIL", "pillow"),
              ("docx", "python-docx"), (("pymupdf", "fitz"), "pymupdf")]
    missing = []
    for mod, pipname in needed:
        mods = mod if isinstance(mod, tuple) else (mod,)
        ok = False
        for m in mods:
            try:
                importlib.import_module(m)
                ok = True
                break
            except Exception:
                pass
        if not ok:
            missing.append(pipname)
    if missing:
        print("\n[STOPPED] These packages are not installed: " + ", ".join(missing))
        print("Run this command in a terminal, then try again:\n")
        print(f'    "{sys.executable}" -m pip install ' + " ".join(missing + ["pytesseract"]) + "\n")
        sys.exit(1)


# =============================================================================
# MAIN
# =============================================================================
def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Text extraction of the document corpus -> document and segment tables (Section 2.2)")
    ap.add_argument("--dataset", default=DEFAULT_DATASET_DIR, help="Dataset folder (holding the primary and secondary records)")
    ap.add_argument("--output", default=None, help="output folder (default: Output_Ekstraksi next to the Dataset folder)")
    ap.add_argument("--no-ocr", action="store_true", help="skip OCR")
    ap.add_argument("--limit", type=int, default=0, help="process only the first N files (trial run)")
    ap.add_argument("--stopwords", action="store_true", default=REMOVE_STOPWORDS_DEFAULT,
                    help="remove stop words in Text_Final_NLP_Cleaned")
    ap.add_argument("--biarkan-kosong", action="store_true", help="do not fill empty cells with placeholder values")
    ap.add_argument("--tesseract", default=None, help="path of tesseract.exe if it is not detected automatically")
    ap.add_argument("--dpi", type=int, default=None)
    ap.add_argument("--tanpa-tabel", action="store_true", help="switch off the ruled-table reader (plain OCR)")
    ap.add_argument("--tes-tabel", default=None, metavar="FILE.pdf", help="test the table reader on one PDF, then stop")
    ap.add_argument("--hal", type=int, default=3, help="page number for --tes-tabel (default 3)")
    ap.add_argument("--psm", type=int, default=None)
    ap.add_argument("--tes-cap", default=None, metavar="FILE.pdf", help="test the reading of a stamp/signature block on one PDF page (use --hal), then stop")
    ap.add_argument("--tes-pojok", default=None, metavar="FILE.pdf", help="test the reading of the date in the top-right corner of page 1 of one PDF, then stop")
    args = ap.parse_args()

    global OCR_DPI, OCR_PSM
    if args.dpi:
        OCR_DPI = args.dpi
    if args.psm:
        OCR_PSM = args.psm

    global TABLE_MODE
    if args.tanpa_tabel:
        TABLE_MODE = False
    check_dependencies()
    if args.tes_tabel:
        tes_tabel(args)
        return
    if args.tes_cap:
        tes_cap(args)
        return
    if args.tes_pojok:
        tes_pojok(args)
        return
    dataset_dir = Path(args.dataset)
    if not dataset_dir.is_dir():
        sys.exit(f"Folder not found: {dataset_dir}")
    work_dir = Path(args.output) if args.output else dataset_dir.parent / "Output_Ekstraksi"
    work_dir.mkdir(parents=True, exist_ok=True)
    CORNER_DIR[0] = work_dir / "_tanggal_pojok"
    log = []

    ocr_ready = False
    if not args.no_ocr:
        OCR.setup(args.tesseract)
        ocr_ready = OCR.ready
        if not ocr_ready:
            print(f"[WARNING] OCR switched off: {OCR.reason}\n"
                  f"             PDF scan akan berstatus 'tanpa_teks'. Pasang Tesseract lalu jalankan ulang.")
            log.append(f"OCR nonaktif: {OCR.reason}")

    try:
        import cv2 as _cv
        _cvv = _cv.__version__
    except Exception:
        _cvv = "tidak ada"
    try:
        import pytesseract as _pt
        _tv = str(_pt.get_tesseract_version())
    except Exception:
        _tv = "tidak terbaca"
    status = (f"Mode tabel: {'AKTIF' if TABLE_MODE else 'NONAKTIF'} | OpenCV {_cvv} | Tesseract {_tv} | "
              f"PSM {OCR_PSM} | DPI {OCR_DPI} | Python {sys.version.split()[0]}")
    print(status)
    log.append(status)

    extracted = prepare_zips(dataset_dir, work_dir, log)
    entries = collect_files(dataset_dir, extracted)
    if ocr_ready:
        n_known, n_vocab = build_known_lines(entries, log)
        print(f"Learned from the digital text of the corpus: {n_known} fixed lines (letterheads/mottos/titles), {n_vocab} words")
    if args.limit:
        entries = entries[:args.limit]
    print(f"Files found: {len(entries)}  | OCR: {'on' if ocr_ready else 'off'}")

    docs, counters = [], defaultdict(int)
    t0 = time.time()
    for i, (path, parts) in enumerate(entries, start=1):
        rec, segs, err = process_file(path, parts, args, ocr_ready, work_dir)
        code = corpus_code(rec["Corpus_ID"], rec["Source_Type"])
        counters[code] += 1
        rec["Doc_ID"] = f"{code}-{counters[code]:04d}"
        for k, s in enumerate(segs, start=1):
            s["Doc_ID"] = rec["Doc_ID"]
            s["Segment_ID"] = f"{rec['Doc_ID']}-S{k:04d}"
        docs.append((rec, segs))
        if err:
            log.append(f"[GAGAL] {rec['Source_File']}\n{err}")
        print(f"[{i}/{len(entries)}] {rec['NLP_Status']:<20} {rec['Extraction_Method']:<14} {rec['Source_File'][-70:]}")

    # ---- Metadata override (manual entries from metadata_override.xlsx) -----------
    apply_override(docs, work_dir, log)

    # ---- Duplicate detection -----------------------------------------------------
    def quality(rec):
        m = rec["Extraction_Method"]
        return 0 if m in ("docx", "pdf_text", "txt", "doc->docx") else 1

    by_hash = defaultdict(list)
    for rec, _ in docs:
        if rec["NLP_Status"] in ("siap", "siap_ocr", "perlu_review_ocr") and rec["Hash_Text_Final"]:
            by_hash[rec["Hash_Text_Final"]].append(rec)
    for lst in by_hash.values():
        if len(lst) > 1:
            lst.sort(key=lambda r: (quality(r), r["Source_File"]))
            keeper = lst[0]
            for r in lst[1:]:
                r["NLP_Status"] = "duplikat"
                r["Dup_Of"] = keeper["Doc_ID"]
    # duplicate candidates: same folder and name, different extension (e.g. .docx vs .pdf)
    by_stem = defaultdict(list)
    for rec, _ in docs:
        sf = Path(rec["Source_File"])
        by_stem[(str(sf.parent).lower(), sf.stem.lower().strip())].append(rec)
    for lst in by_stem.values():
        if len({r["Ext"] for r in lst}) > 1:
            for r in lst:
                others = [o["Doc_ID"] for o in lst if o is not r and o["Ext"] != r["Ext"]]
                if others and not r["Dup_Of"]:
                    r["Dup_Candidate"] = ",".join(others)

    # ---- Final_Doc_ID and final segments ------------------------------------------
    usable = ("siap", "siap_ocr", "perlu_review_ocr")
    n_final = 0
    seg_rows, held_rows = [], []
    for rec, segs in sorted(docs, key=lambda x: x[0]["Doc_ID"]):
        if rec["NLP_Status"] in usable:
            n_final += 1
            rec["Final_Doc_ID"] = f"DOC-{n_final:05d}"
            for s in segs:
                s["Final_Doc_ID"] = rec["Final_Doc_ID"]
                s["NLP_Status"] = rec["NLP_Status"]
                if s["OCR_Conf"] != "" and float(s["OCR_Conf"]) < OCR_SEG_MIN_CONF:
                    held_rows.append(s)      # low-quality OCR: held back, not written to segmen.csv
                else:
                    seg_rows.append(s)

    # ---- Write results ----------------------------------------------------------
    doc_cols = list(docs[0][0].keys()) if docs else []
    df_doc = pd.DataFrame([r for r, _ in docs], columns=doc_cols).sort_values("Doc_ID")
    doc_by_id = {r["Doc_ID"]: r for r, _ in docs}
    if not args.biarkan_kosong:
        df_doc = fill_dokumen(df_doc)
    safe_write(work_dir / "dokumen.csv", lambda f: df_doc.to_csv(f, index=False, encoding="utf-8-sig"), log)
    try:
        safe_write(work_dir / "dokumen.xlsx", lambda f: df_doc.to_excel(f, index=False), log)
    except Exception as e:
        log.append(f"dokumen.xlsx tidak dibuat: {e}")
    df_seg = pd.DataFrame(seg_rows)
    if len(df_seg) and not args.biarkan_kosong:
        df_seg = fill_segmen(df_seg, doc_by_id)
    safe_write(work_dir / "segmen.csv", lambda f: df_seg.to_csv(f, index=False, encoding="utf-8-sig"), log)
    if held_rows:
        df_h = pd.DataFrame(held_rows)
        if not args.biarkan_kosong:
            df_h = fill_segmen(df_h, doc_by_id)
        safe_write(work_dir / "segmen_ditahan.csv", lambda f: df_h.to_csv(f, index=False, encoding="utf-8-sig"), log)
        print(f"[INFO] {len(held_rows)} segments from low-quality OCR pages (conf < {OCR_SEG_MIN_CONF}) "
              f"held in segmen_ditahan.csv - check manually or run OCR again.")

    if len(df_seg):
        g = df_seg.groupby(["Source_Type", "Corpus_ID"]).agg(
            Segmen=("Segment_ID", "count"), Token_Awal=("Jumlah_Token_Awal", "sum"),
            Setelah_Cleaning=("Jumlah_Token_Final", "sum")).reset_index()
        files = df_doc[df_doc["NLP_Status"].isin(usable)].groupby(["Source_Type", "Corpus_ID"]).size().rename("File")
        g = g.merge(files.reset_index(), on=["Source_Type", "Corpus_ID"], how="left")
        g["Eliminasi"] = g["Token_Awal"] - g["Setelah_Cleaning"]
        g["Eliminasi_%"] = (100 * g["Eliminasi"] / g["Token_Awal"]).round(1)
        g = g[["Source_Type", "Corpus_ID", "File", "Segmen", "Token_Awal", "Setelah_Cleaning", "Eliminasi", "Eliminasi_%"]]
        tot = {"Source_Type": "TOTAL", "Corpus_ID": "(semua korpus)", "File": g["File"].sum(), "Segmen": g["Segmen"].sum(),
               "Token_Awal": g["Token_Awal"].sum(), "Setelah_Cleaning": g["Setelah_Cleaning"].sum(),
               "Eliminasi": g["Eliminasi"].sum()}
        tot["Eliminasi_%"] = round(100 * tot["Eliminasi"] / tot["Token_Awal"], 1) if tot["Token_Awal"] else 0
        g = pd.concat([g, pd.DataFrame([tot])], ignore_index=True)
        safe_write(work_dir / "ringkasan_korpus.csv", lambda f: g.to_csv(f, index=False, encoding="utf-8-sig"), log)
        try:
            safe_write(work_dir / "segmen.xlsx", lambda f: write_excel(f, df_seg, df_doc, g, usable), log)
        except Exception as e:
            log.append(f"segmen.xlsx tidak dibuat: {type(e).__name__}: {e}")
            print(f"[WARNING] segmen.xlsx was not created: {e}")
        print("\n=== CORPUS SUMMARY ===")
        print(g.to_string(index=False))

    print("\n=== DOCUMENT STATUS ===")
    print(df_doc["NLP_Status"].value_counts().to_string())
    print(f"\nScanned pages read as ruled tables: {TABLE_PAGES[0]}")
    if TABLE_DIAG:
        n_err = sum(1 for x in TABLE_DIAG if x.startswith("[TABEL-ERROR]"))
        print(f"[NOTE] {len(TABLE_DIAG)} table-reader notes ({n_err} errors) - see log_ekstraksi.txt")
        log.extend(TABLE_DIAG)
    safe_write(work_dir / "log_ekstraksi.txt", lambda f: f.write_text("\n".join(log) if log else "Tidak ada error.", encoding="utf-8"), log)
    print(f"\nFinished in {time.time() - t0:.0f} seconds. Results in: {work_dir}")


if __name__ == "__main__":
    main()
