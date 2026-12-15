#!/usr/bin/env python3
"""
tahap3_ekstraksi_kandidat.py - Rule-based extraction of candidate records (Section 2.4)
==============================================================================
Input : segmen.csv (+ dokumen.csv) from tahap1_extract_corpus_v25.py
Output: output/tahap3/
          kandidat_risiko.csv      -> candidate records (one row per event sentence)
          entitas.csv              -> all recognised entities
          anotasi_gold_KOSONG.xlsx -> segment sample for a manual gold-standard annotation (without predictions)
          prediksi_sampel.csv      -> system predictions for the same sample (used by the evaluasi command)
          ringkasan_tahap3.txt     -> summary

Components:
  1. Entity recognition   : actors (ontology gazetteer), locations, dates, regulations, quantities (regex)
  2. Event detection      : Risk Event triggers from the ontology synonyms, with negation detection
  3. Relation extraction  : causal markers (karena/akibat/sehingga/...) and co-occurrence in the same or
                            an adjacent sentence
  4. Semantic risk mapping: Risk Source -> Risk Event -> Risk Impact, Impact_Status (Observed/Potential),
                            Claim_Holder and Claim_Type (resident/agency/CSO claim) for claim provenance

Rule-based extraction over the ontology keeps every output traceable to the text that supports it.
All outputs are candidates: they are tested by the semantic tests and screening (Sections 2.5-2.6).

Usage:
  python tahap3_ekstraksi_kandidat.py ekstrak --segmen path/to/segmen.csv --dokumen path/to/dokumen.csv
  python tahap3_ekstraksi_kandidat.py ekstrak ... --g0 output/tahap2/g0_kualifikasi.xlsx   # qualified documents only
  python tahap3_ekstraksi_kandidat.py ekstrak ... --sampel 300                             # gold-standard sample size
  python tahap3_ekstraksi_kandidat.py kesepakatan --a output/tahap3/anotasi_gold_A.xlsx --b output/tahap3/anotasi_gold_B.xlsx
  python tahap3_ekstraksi_kandidat.py evaluasi --gold output/tahap3/anotasi_gold_TERISI.xlsx
"""
import argparse
import random
import re
from collections import Counter, defaultdict
from pathlib import Path

import pandas as pd

from sim_ontologi import Ontologi, parse_konsep

BASE = Path(__file__).resolve().parent
OUT_DEFAULT = BASE / "output" / "tahap3"

STATUS_DIPAKAI = ("siap", "siap_ocr", "perlu_review_ocr")
OCR_RENDAH = 60

# ----------------------------------------------------------------------------- lexicons
BULAN = {"januari": 1, "februari": 2, "maret": 3, "april": 4, "mei": 5, "juni": 6, "juli": 7,
         "agustus": 8, "september": 9, "oktober": 10, "november": 11, "desember": 12,
         "jan": 1, "feb": 2, "mar": 3, "apr": 4, "jun": 6, "jul": 7, "agu": 8, "agt": 8,
         "sep": 9, "sept": 9, "okt": 10, "nov": 11, "des": 12,
         "may": 5, "aug": 8, "oct": 10, "dec": 12, "january": 1, "february": 2, "march": 3, "june": 6, "july": 7,
         "august": 8, "october": 10, "december": 12}
RX_TGL = re.compile(r"\b(\d{1,2})\s+(" + "|".join(sorted(BULAN, key=len, reverse=True)) + r")\.?\s+((?:19|20)\d{2})\b", re.I)
RX_TGL_NUM = re.compile(r"\b(\d{1,2})[/\-.](\d{1,2})[/\-.]((?:19|20)\d{2})\b")
RX_BLN_THN = re.compile(r"\b(" + "|".join(k for k in BULAN if len(k) > 3) + r")\s+((?:19|20)\d{2})\b", re.I)

RX_REGULASI = [
    ("RG_UU", re.compile(r"\b(?:Undang-Undang|UU)\s*(?:Nomor|No\.?)\s*\d+\s*Tahun\s*\d{4}", re.I)),
    ("RG_PP", re.compile(r"\b(?:Peraturan Pemerintah|PP)\s*(?:Nomor|No\.?)\s*\d+\s*Tahun\s*\d{4}", re.I)),
    ("RG_Perpres", re.compile(r"\b(?:Peraturan Presiden|Perpres)\s*(?:Nomor|No\.?)\s*\d+\s*Tahun\s*\d{4}", re.I)),
    ("RG_Permen", re.compile(r"\b(?:Peraturan Menteri|Permen)[\w\s/.,]{0,70}?(?:Nomor|No\.?)\s*\d+\s*Tahun\s*\d{4}", re.I)),
    ("RG_Keputusan", re.compile(r"\b(?:Keputusan|SK)\s+(?:Gubernur|Bupati|Menteri|Kepala)[^.;]{0,80}?(?:Nomor|No\.?)\s*[\w./\-]+(?:\s+Tahun\s+\d{4})?", re.I)),
    ("RG_Putusan", re.compile(r"\bPutusan\s*(?:Nomor|No\.?)\s*[\w./\-]+", re.I)),
]
RX_LOKASI = re.compile(r"\b(Desa|Dusun|Kelurahan|Kecamatan|Kabupaten|Kab\.|Kota|Provinsi)\s+((?:[A-Z][a-zA-Z]+)(?:\s+[A-Z][a-zA-Z]+){0,2})")
LOKASI_GAZETEER = ["Wadas", "Bener", "Purworejo", "Jawa Tengah", "Kulon Progo", "Magelang"]   # extend for the corpus at hand
RX_LOKASI_GAZ = re.compile(r"\b(" + "|".join(map(re.escape, LOKASI_GAZETEER)) + r")\b")
RX_KUANTITAS = re.compile(r"\b(\d[\d.,]*)\s+(warga|bidang|kepala keluarga|KK|hektare|hektar|ha|orang|persil|rumah)\b", re.I)
RX_UANG = re.compile(r"\bRp\.?\s?[\d.,]+(?:\s*(?:juta|miliar|triliun|ribu))?", re.I)

NEGATOR = re.compile(r"\b(tidak|tak|belum|bukan|tanpa|batal)\b", re.I)
KAUSAL_SEBAB = re.compile(r"\b(karena|sebab|akibat|disebabkan|lantaran|dipicu|menyusul|imbas dari)\b", re.I)    # cause follows the marker
KAUSAL_AKIBAT = re.compile(r"\b(sehingga|maka|mengakibatkan|menyebabkan|berdampak|membuat|akibatnya|imbasnya|alhasil)\b", re.I)  # effect follows the marker
MODAL_POTENSI = re.compile(r"\b(berpotensi|berisiko|dapat|bisa|akan|dikhawatirkan|khawatir|kemungkinan|diperkirakan|terancam|rawan|potensi)\b", re.I)
VERBA_LAPOR = re.compile(r"\b(kata|ujar|ucap|tutur|jelas|ungkap|menurut|menyatakan|mengatakan|menjelaskan|menegaskan|menyebut(?:kan)?|disampaikan|mengaku|menilai|klaim|mengklaim)\b", re.I)

# ---- cleaning filters (from inspection of 300 candidates of the source corpus) -------------------------
# a) web-page tokens attached to the source sentence -> blanked (replaced by spaces, offsets kept)
RX_TOKEN_SAMPAH = re.compile(r"(ADVERTISEMENT|Advertisement|Close Ads X|SCROLL TO CONTINUE WITH CONTENT|Brandzview|"
                             r"Share Post Share Email Share|Klik 👉 Channel [^.]*?WhatsApp kamu sudah terpasang\.|"
                             r"\d+[.,]?\d*\s*(?:AM|PM)\s*·\s*\d{1,2} \w{3} \d{4}(?:\s+[\d,]+\s*rb)?\s+Balas\s+Salin tautan\s+Baca\s+\d+\s+balasan|"
                             r"Gabung Kompas\.com\+|Baca berita dengan sedikit iklan, klik di sini|Show Ads)")
# b) sentences that belong to the web page (browser print header, URL, navigation, related-news list) -> removed
RX_HEADER_CETAK = re.compile(r"\d{1,2}/\d{1,2}/\d{2},\s*\d{1,2}:\d{2}\s*[AP]M", re.I)
RX_NAVIGASI = re.compile(r"\b(?:baca juga|artikel terkait|berita terkait|berita lainnya|berita pilihan|konten terkait|"
                         r"rekomendasi(?: untuk anda)?|tag terkait|lihat semua|lihat selengkapnya|baca selengkapnya|"
                         r"konten promosi|temukan lebih banyak|ikuti (?:kami|whatsapp)|whatsapp channel|google news|copyright|pedoman media siber|"
                         r"kode etik jurnalistik|download aplikasi|tulis komentar|langganan berita|brainberries|idealmedia)\b"
                         r"|\btags?\s*:|©|\b(?:TERPOPULER|BREAKING NEWS|INDEKS|SHARE|HOME|Tags|BERITA UTAMA)\b", re.I)
RX_NAVIGASI_KAPITAL = ("TERPOPULER", "BREAKING NEWS", "INDEKS", "SHARE", "HOME", "Tags", "BERITA UTAMA")
# news timestamps (dateline / related-news list): the part AFTER the last timestamp is used
RX_STEMPEL_WAKTU = re.compile(r"\b\d{1,2}:\d{2}(?::\d{2})?\s*(?:WIB|WITA|WIT)?\b")
# c) hypothetical or legal-template clauses: "apabila ada gugatan...", "dalam hal terdapat keberatan..."
RX_HIPOTETIS = re.compile(r"\b(apabila|(?:jika|bila)(?!\s+(?:dahulu|dulu|sebelumnya|dibandingkan))|bilamana|dalam hal|seandainya|manakala|berhak (untuk|mengajukan|menggugat)|"
                          r"dapat mengajukan|wajib|tata cara)\b", re.I)
RX_JUDUL_REGULASI = re.compile(r"\b(Peraturan|Undang-Undang|Keputusan|Perma|UU|PP|Perpres|Permen)\b[^.;]{0,160}?\b[Tt]entang"
                               r"(?:\s+(?:[A-Z][\w/-]*|dan|atau|di|ke|dari|dalam|bagi|untuk|atas|pada|yang|terhadap))+")
# d) 'diamankan' (secured/arrested) counts only when its object is a person
RX_ORANG = re.compile(r"\b(warga|masyarakat|penduduk|pemuda|santri|relawan|jurnalis|wartawan|orang|pria|wanita|perempuan|ibu|bapak|lansia|anak|aktivis|mahasiswa|petani|massa|tokoh|"
                      r"pengacara|advokat|seniman|pendamping|mereka|puluhan|ratusan|sejumlah|beberapa|\d+)\b", re.I)
PEMICU_BUTUH_ORANG = {"diamankan"}


RX_HURUF_KECIL = re.compile(r"\b[a-z][a-z-]+\b")
# markers followed by the TITLE of another news item (the title comes first, then possibly the body)
RX_PEMBUKA_JUDUL = re.compile(r"(?i)\b(baca juga|lihat juga|artikel terkait|berita terkait|berita lainnya|berita pilihan|"
                              r"konten terkait|rekomendasi|terpopuler|tags?|temukan lebih banyak)\b")
KATA_SAMBUNG_JUDUL = {"dan", "atau", "di", "ke", "dari", "untuk", "bagi", "yang", "dengan", "vs", "&", "-", "|", ":", "–", "soal",
                      "hingga", "jadi", "pun", "tak", "tidak", "usai", "saat", "akan", "ini", "itu", "terhadap", "atas", "oleh",
                      "dalam", "pada", "sebagai", "tentang", "jelang", "pasca", "demi", "kepada", "antara", "sejak", "agar",
                      "a", "the", "of", "in"}
# lower-case verbs (me-/ber-/di-/ter-/per-): found in body sentences, rarely in title runs (titles are capitalised)
RX_VERBA_KECIL = re.compile(r"\b(?:me|mem|men|meng|meny|ber|di|ter|per)[a-z]{3,}\b")
KATA_UMUM = {"warga", "desa", "yang", "untuk", "dengan", "akan", "dari", "dalam", "tidak", "pada", "sudah", "telah", "masih",
             "juga", "karena", "bahwa", "mereka", "kami", "polisi", "aparat"}
RX_KOMENTAR = re.compile(r"(?i)\b\d+\s+(tahun|bulan|minggu|hari|jam|menit)\s+yang\s+lalu\b|"
                         r"\b(tulis komentar|isi komentar sepenuhnya|berikan opinimu|berikan apresiasi)\b")


def lewati_judul(teks):
    """Skip a run of Capitalised Words (title/menu/site name) at the start of the text; return where the sentence body starts."""
    for m in re.finditer(r"\S+", teks):
        w = m.group(0).strip("\"'“”‘’,.;:()[]")
        if not w:
            continue
        if w[0].isupper() or w[0].isdigit() or w.lower() in KATA_SAMBUNG_JUDUL or not w[0].isalpha():
            continue
        return m.start()
    return len(teks)


def mirip_judul(t):
    """Title/menu run: mostly capitalised words, few lower-case words and NO lower-case verb."""
    kata = re.findall(r"[A-Za-z][\w'-]*", t)
    if len(kata) < 6:
        return False
    kapital = sum(w[0].isupper() for w in kata[1:]) / (len(kata) - 1)
    kecil = len(RX_HURUF_KECIL.findall(t)) / len(kata)
    return kapital >= 0.6 and kecil <= 0.35 and not RX_VERBA_KECIL.search(t)


def mirip_daftar_tag(t):
    """Tag/keyword list: repeated '#', or one content word (>= 5 letters, not a common word) occurring >= 3 times
    and making up >= 15% of all words, without sentence punctuation."""
    if t.count("#") >= 2:
        return True
    kata = [w.lower() for w in re.findall(r"[A-Za-z]{2,}", t)]
    isi = [w for w in kata if len(w) >= 5 and w not in KATA_UMUM]
    if len(kata) >= 8 and isi and not re.search(r"[,.;:?!]\s", t):
        n = Counter(isi).most_common(1)[0][1]
        return n >= 3 and n / len(kata) >= 0.15
    return False


def _kosongkan(kb, a, b):
    return kb[:a] + " " * (b - a) + kb[b:]


def bersihkan_kalimat(k):
    """Remove web-page residue. Returns (clean_sentence, removal_reason).
    Residue is blanked (replaced by spaces, offsets kept); an intact body part (>= 8 words) is kept.
    If no body part remains, the sentence is removed and the reason recorded."""
    kb = RX_TOKEN_SAMPAH.sub(lambda m: " " * len(m.group(0)), k)
    alasan = []
    # 1) URL: removed up to the end of the URL token, with page numbering ('2/8')
    for m in list(re.finditer(r"(https?://|www\.)\S+(\s+\d+/\d+)?", kb)):
        kb = _kosongkan(kb, m.start(), m.end())
        alasan.append("url")
    # 2) browser print header 'M/D/YY, H:MM AM/PM <Title...>' -> remove the header and the title run after it
    for m in list(RX_HEADER_CETAK.finditer(kb)):
        awal = m.end() + lewati_judul(kb[m.end():])
        kb = _kosongkan(kb, m.start(), awal)
        alasan.append("header_cetak")
    # 3) navigation: a marker that opens another title -> remove marker and title; other menu markers -> remove the marker
    kapital = {x.lower() for x in RX_NAVIGASI_KAPITAL}
    buka_judul = False
    for m in list(RX_NAVIGASI.finditer(kb)):
        if m.group(0).lower() in kapital and m.group(0) not in RX_NAVIGASI_KAPITAL:
            continue                                              # plain 'home', 'share'
        akhir = m.end()
        if RX_PEMBUKA_JUDUL.match(m.group(0)):
            akhir = m.end() + lewati_judul(kb[m.end():])
            buka_judul = True
        kb = _kosongkan(kb, m.start(), akhir)
        alasan.append("navigasi")
    for m in list(RX_KOMENTAR.finditer(kb)):
        kb = _kosongkan(kb, m.start(), len(kb))
        alasan.append("komentar")
    # 4) timestamps of news lists: keep the part after the last timestamp
    st = list(RX_STEMPEL_WAKTU.finditer(kb))
    if st:
        kb = _kosongkan(kb, 0, st[-1].end())
        alasan.append("stempel_waktu")
    sisa = kb.strip()
    jenis = (alasan[0] if alasan else "")
    if alasan and len(sisa.split()) < 8:
        return kb, f"sampah_web:{jenis}"
    if buka_judul and len(sisa.split()) < 15:
        return kb, "sampah_web:navigasi"                          # a short remainder after 'Baca juga' (read also) is another title
    if sisa.endswith(("...", "…")) and (alasan or mirip_judul(sisa) or len(sisa.split()) < 15):
        return kb, "sampah_web:judul_terpotong"
    if mirip_judul(sisa):
        return kb, "sampah_web:deret_judul"
    if mirip_daftar_tag(sisa):
        return kb, "sampah_web:daftar_tag"
    return kb, ""


RX_VERBA_UJARAN = re.compile(r"(memprediksi|memperkirakan|mengatakan|menyebut(kan)?|menduga|menilai|mengaku|menegaskan|"
                             r"menjelaskan|mengungkapkan|menyatakan|bilang|ujar|kata|yakin|khawatir|mengira|melihat)")


def pemicu_hipotetis(kal, start, end):
    """An event inside a hypothetical clause (same clause) or inside the title of a regulation is not an actual event."""
    for m in RX_JUDUL_REGULASI.finditer(kal):
        if m.start() <= start and end <= m.end():
            return "judul_regulasi"
    kiri = kal[max(0, start - 90):start]
    kiri = re.split(r"[.;:]", kiri)[-1]
    for m in RX_HIPOTETIS.finditer(kiri):
        sebelum = kiri[:m.start()].split()[-2:]
        if m.group(0).lower() in ("jika", "bila") and any(RX_VERBA_UJARAN.fullmatch(w.lower()) for w in sebelum):
            continue                                               # 'memprediksi jika ...' = 'memprediksi bahwa ...' (predict that)
        return "pengandaian"
    return ""


SINGKATAN = ["No", "Kab", "Kec", "Ds", "Rp", "dr", "Dr", "Prof", "H", "Hj", "S.H", "M.H", "dst", "dll", "Tbk", "PT", "Jl", "Ir", "Drs", "St", "Kel", "Prov", "Kp", "Sdr", "Bpk", "Tn", "Ny"]
RX_SINGKATAN = re.compile(r"\b(" + "|".join(re.escape(s) for s in SINGKATAN) + r")\.", re.U)
RX_KALIMAT = re.compile(r"(?<=[.!?])[\"”’)]?\s+(?=[\"“(]?[A-Z0-9])")


# ----------------------------------------------------------------------------- utilities
def pecah_kalimat(teks):
    """Split a text into [(start, end, sentence)] with offsets into the original text."""
    lindung = RX_SINGKATAN.sub(lambda m: m.group(1) + "\u2024", teks)    # protect abbreviation dots temporarily
    out, mulai = [], 0
    for m in RX_KALIMAT.finditer(lindung):
        out.append((mulai, m.start()))
        mulai = m.end()
    out.append((mulai, len(teks)))
    return [(s, e, teks[s:e].strip()) for s, e in out if teks[s:e].strip()]


def tanggal_iso(teks):
    hasil = []
    for m in RX_TGL.finditer(teks):
        d, mo, y = int(m.group(1)), BULAN[m.group(2).lower()], int(m.group(3))
        if 1 <= d <= 31:
            hasil.append((f"{y:04d}-{mo:02d}-{d:02d}", m.start(), m.end(), m.group(0)))
    for m in RX_TGL_NUM.finditer(teks):
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= d <= 31 and 1 <= mo <= 12:
            hasil.append((f"{y:04d}-{mo:02d}-{d:02d}", m.start(), m.end(), m.group(0)))
    if not hasil:
        for m in RX_BLN_THN.finditer(teks):
            hasil.append((f"{int(m.group(2)):04d}-{BULAN[m.group(1).lower()]:02d}", m.start(), m.end(), m.group(0)))
    return hasil


def ternegasi(kalimat, start, frasa):
    """An event is negated when a negator occurs <= 3 words before the phrase, unless the phrase itself contains the negator
    (e.g. 'tidak bersedia menerima UGR', unwilling to accept compensation, is a refusal event, not a negation)."""
    if NEGATOR.search(frasa):
        return False
    kiri = kalimat[max(0, start - 40):start]
    kata = re.findall(r"\w+", kiri)[-3:]
    return any(NEGATOR.fullmatch(k) for k in kata)


def status_dampak(kalimat, start):
    kiri = kalimat[max(0, start - 60):start]
    return "Potential" if MODAL_POTENSI.search(kiri) else "Observed"


def gabung(xs):
    seen, out = set(), []
    for x in xs:
        if x and x not in seen:
            seen.add(x)
            out.append(x)
    return ";".join(out)


# ----------------------------------------------------------------------------- core extraction
def analisis_kalimat(o, kal):
    """Recognise the entities and concepts in one sentence."""
    konsep = o.cari_konsep(kal)
    r = defaultdict(list)
    for cid, s, e, t in konsep:
        cab = o.cabang(cid)
        item = {"konsep": cid, "start": s, "end": e, "teks": t}
        if cab == "Peristiwa_Risiko":
            item["negasi"] = ternegasi(kal, s, t)
        if cab == "Dampak_Risiko":
            item["negasi"] = ternegasi(kal, s, t)
            item["status"] = status_dampak(kal, s)
        r[cab].append(item)
    for cid, rx in RX_REGULASI:
        for m in rx.finditer(kal):
            r["Regulasi"].append({"konsep": cid, "start": m.start(), "end": m.end(), "teks": m.group(0)})
    for m in RX_LOKASI.finditer(kal):
        r["Lokasi"].append({"konsep": "", "start": m.start(), "end": m.end(), "teks": m.group(0)})
    for m in RX_LOKASI_GAZ.finditer(kal):
        if not any(x["start"] <= m.start() < x["end"] for x in r["Lokasi"]):
            r["Lokasi"].append({"konsep": "", "start": m.start(), "end": m.end(), "teks": m.group(0)})
    for iso, s, e, t in tanggal_iso(kal):
        r["Waktu"].append({"konsep": iso, "start": s, "end": e, "teks": t})
    for m in list(RX_KUANTITAS.finditer(kal)) + list(RX_UANG.finditer(kal)):
        r["Kuantitas"].append({"konsep": "", "start": m.start(), "end": m.end(), "teks": m.group(0)})
    return r


def pemegang_klaim(o, kal, aktor):
    """Who makes the statement (claim provenance): the actor nearest to the reporting verb."""
    vs = list(VERBA_LAPOR.finditer(kal))
    if not vs or not aktor:
        return "", ""
    v = vs[0]
    if v.group(1).lower() == "menurut":                         # "Menurut BPN, ..." (according to BPN) -> the actor that follows
        kand = [a for a in aktor if a["start"] >= v.end()] or aktor
    else:
        kand = aktor
    best = min(kand, key=lambda a: min(abs(a["start"] - v.start()), abs(a["end"] - v.end())))
    return best["teks"], o.kelas[best["konsep"]].get("klaim") or ""


def relasi_kausal(kal, sumber, peristiwa, dampak):
    """Evidence of a relation: 'kausal' when a cause/effect marker lies between the elements, 'kookurensi' when they only share a sentence."""
    rel = []
    pen = [m.group(1).lower() for m in KAUSAL_SEBAB.finditer(kal)] + [m.group(1).lower() for m in KAUSAL_AKIBAT.finditer(kal)]
    for s in sumber:
        for p in peristiwa:
            antara = kal[min(p["end"], s["end"]):max(p["start"], s["start"])]
            jenis = "kausal" if (KAUSAL_SEBAB.search(antara) or KAUSAL_AKIBAT.search(antara)) else "kookurensi"
            rel.append(f"menyebabkan({s['konsep']}->{p['konsep']})[{jenis}]")
    for p in peristiwa:
        for d in dampak:
            antara = kal[min(p["end"], d["end"]):max(p["start"], d["start"])]
            jenis = "kausal" if (KAUSAL_SEBAB.search(antara) or KAUSAL_AKIBAT.search(antara)) else "kookurensi"
            rel.append(f"berdampak_pada({p['konsep']}->{d['konsep']})[{jenis}]")
    return rel, pen


PRIORITAS_REL = {"kausal": 0, "kookurensi": 1, "lintas_kalimat": 2}


def rapikan_relasi(rel):
    """One evidence item per concept pair; keep the strongest (kausal > kookurensi > lintas_kalimat)."""
    terbaik = {}
    for r in rel:
        m = re.match(r"(.+)\[(\w+)\]$", r)
        if not m:
            continue
        kunci, jenis = m.group(1), m.group(2)
        if kunci not in terbaik or PRIORITAS_REL[jenis] < PRIORITAS_REL[terbaik[kunci]]:
            terbaik[kunci] = jenis
    return [f"{k}[{j}]" for k, j in terbaik.items()]


def skor_keyakinan(sr_k, sr_t, dr_k, dr_t, kausal, aktor, ocr):
    """Heuristic score used to PRIORITISE review, not a measure of correctness."""
    s = 0.40
    s += 0.20 if sr_k else (0.10 if sr_t else 0)
    s += 0.15 if dr_k else (0.05 if dr_t else 0)
    s += 0.10 if kausal else 0
    s += 0.05 if aktor else 0
    try:
        if ocr not in ("", None) and float(ocr) < OCR_RENDAH:
            s -= 0.15
    except ValueError:
        pass
    return round(max(0.0, min(1.0, s)), 2)


def ekstrak_segmen(o, row):
    teks = str(row.get("Text_NER") or row.get("Text_Raw") or "")
    kal_asli = pecah_kalimat(teks)
    bersih = [bersihkan_kalimat(k) for _s, _e, k in kal_asli]
    kal = [(s_, e_, kb) for (s_, e_, _k), (kb, _a) in zip(kal_asli, bersih)]
    an = [analisis_kalimat(o, k) if not alasan else {} for (_s, _e, k), (_kb, alasan) in zip(kal, bersih)]
    judul = str(row.get("Document_Title", ""))
    kandidat, entitas, dibuang = [], [], []
    n = 0
    for i, ((ks, ke, k), r) in enumerate(zip(kal, an)):
        alasan_kal = bersih[i][1]
        if alasan_kal:
            peristiwa_kasar = [c for c, *_x in o.cari_konsep(k, cabang="Peristiwa_Risiko")]
            if peristiwa_kasar:
                dibuang.append({"Segment_ID": row["Segment_ID"], "Corpus_ID": row.get("Corpus_ID", ""), "Kalimat_Ke": i + 1,
                                "Kalimat": kal_asli[i][2], "Risk_Event_Konsep": gabung(peristiwa_kasar), "Alasan_Dibuang": alasan_kal})
            continue
        for tipe, items in r.items():
            for it in items:
                entitas.append({"Segment_ID": row["Segment_ID"], "Kalimat_Ke": i + 1, "Tipe": tipe, "Teks": it["teks"],
                                "Konsep": it["konsep"], "Char_Start": ks + it["start"], "Char_End": ks + it["end"],
                                "Negasi": it.get("negasi", ""), "Status_Dampak": it.get("status", "")})
        alasan_p = []
        peristiwa = []
        for p in r.get("Peristiwa_Risiko", []):
            if p.get("negasi"):
                continue
            h = pemicu_hipotetis(k, p["start"], p["end"])
            if h:
                alasan_p.append(h)
                continue
            if p["teks"].lower() in PEMICU_BUTUH_ORANG and not RX_ORANG.search(k[max(0, p["start"] - 60):p["start"]]):
                alasan_p.append("objek_bukan_orang")
                continue
            peristiwa.append(p)
        if not peristiwa:
            if alasan_p:
                dibuang.append({"Segment_ID": row["Segment_ID"], "Corpus_ID": row.get("Corpus_ID", ""), "Kalimat_Ke": i + 1,
                                "Kalimat": kal_asli[i][2], "Risk_Event_Konsep": gabung(x["konsep"] for x in r.get("Peristiwa_Risiko", [])),
                                "Alasan_Dibuang": gabung(alasan_p)})
            continue
        konteks_cek = " ".join(kal[j][2] for j in range(i - 2, i + 3) if 0 <= j < len(kal)) + " " + judul
        if o.rx_domain is not None and not o.rx_domain.search(konteks_cek):
            dibuang.append({"Segment_ID": row["Segment_ID"], "Corpus_ID": row.get("Corpus_ID", ""), "Kalimat_Ke": i + 1,
                            "Kalimat": kal_asli[i][2], "Risk_Event_Konsep": gabung(x["konsep"] for x in peristiwa),
                            "Alasan_Dibuang": "tidak_relevan_domain"})
            continue
        n += 1
        tetangga = [an[j] for j in (i - 1, i + 1) if 0 <= j < len(an)]
        status_evt = "Potential" if any(status_dampak(k, p["start"]) == "Potential" for p in peristiwa) else "Observed"
        sr_k = r.get("Sumber_Risiko", [])
        sr_t = [x for t in tetangga for x in t.get("Sumber_Risiko", [])]
        dr_k = [d for d in r.get("Dampak_Risiko", []) if not d.get("negasi")]
        dr_t = [x for t in tetangga for x in t.get("Dampak_Risiko", []) if not x.get("negasi")]
        aktor = r.get("Aktor", [])
        rel, pen = relasi_kausal(k, sr_k, peristiwa, dr_k)
        rel += [f"menyebabkan({s['konsep']}->{peristiwa[0]['konsep']})[lintas_kalimat]" for s in sr_t]
        rel += [f"berdampak_pada({peristiwa[0]['konsep']}->{d['konsep']})[lintas_kalimat]" for d in dr_t]
        rel = rapikan_relasi(rel)
        # date and location: sentence -> adjacent sentences -> document date (the source is recorded)
        waktu, w_src = [x["konsep"] for x in r.get("Waktu", [])], "kalimat"
        if not waktu:
            waktu, w_src = [x["konsep"] for t in tetangga for x in t.get("Waktu", [])], "kalimat_tetangga"
        if not waktu and row.get("Tanggal_Publikasi") and row.get("Tanggal_Publikasi") != "Tidak tercantum":
            waktu, w_src = [row["Tanggal_Publikasi"]], "tanggal_dokumen"
        if not waktu:
            w_src = ""
        lokasi, l_src = [x["teks"] for x in r.get("Lokasi", [])], "kalimat"
        if not lokasi:
            lokasi, l_src = [x["teks"] for t in tetangga for x in t.get("Lokasi", [])], "kalimat_tetangga"
        if not lokasi:
            l_src = ""
        holder, ctype = pemegang_klaim(o, k, aktor)
        if not ctype:
            ef = str(row.get("Evidence_Function", ""))
            ctype = "Reported_By_Media" if "Contextual" in ef else ("Document_Statement" if ef else "Tidak_Teridentifikasi")
        dampak = dr_k + dr_t
        konteks = " ".join(kal_asli[j][2] for j in (i - 1, i, i + 1) if 0 <= j < len(kal) and not bersih[j][1])
        konteks_luas = " ".join(kal_asli[j][2] for j in range(i - 2, i + 3) if 0 <= j < len(kal)
                                if not bersih[j][1])
        kandidat.append({
            "Candidate_ID": f"KND-{row['Segment_ID']}-{n:02d}",
            "Segment_ID": row["Segment_ID"], "Evidence_ID": row.get("Doc_ID", ""), "Final_Doc_ID": row.get("Final_Doc_ID", ""),
            "Corpus_ID": row.get("Corpus_ID", ""), "Source_Type": row.get("Source_Type", ""),
            "Evidence_Function": row.get("Evidence_Function", ""), "G0_Status": row.get("G0_Status", ""), "Document_Title": row.get("Document_Title", ""),
            "Tanggal_Publikasi": row.get("Tanggal_Publikasi", ""), "Sumber_Tanggal": row.get("Sumber_Tanggal", ""),
            "Document_Year": row.get("Document_Year", ""),
            "Page_Start": row.get("Page_Start", ""), "Kalimat_Ke": i + 1,
            "Char_Start_TextNER": ks, "Char_End_TextNER": ke, "Kalimat": kal_asli[i][2], "Konteks": konteks, "Konteks_Luas": konteks_luas,
            "Aktor_Teks": gabung(a["teks"] for a in aktor), "Aktor_Konsep": gabung(a["konsep"] for a in aktor),
            "Lokasi": gabung(lokasi), "Lokasi_Sumber": l_src,
            "Waktu": gabung(waktu), "Waktu_Sumber": w_src,
            "Regulasi": gabung(x["teks"] for x in r.get("Regulasi", [])),
            "Kuantitas": gabung(x["teks"] for x in r.get("Kuantitas", [])),
            "Risk_Source_Teks": gabung(x["teks"] for x in sr_k + sr_t),
            "Risk_Source_Konsep": gabung(x["konsep"] for x in sr_k + sr_t),
            "Risk_Event_Teks": gabung(x["teks"] for x in peristiwa),
            "Risk_Event_Konsep": gabung(x["konsep"] for x in peristiwa), "Event_Status": status_evt,
            "Risk_Impact_Teks": gabung(x["teks"] for x in dampak),
            "Risk_Impact_Konsep": gabung(x["konsep"] for x in dampak),
            "Impact_Status": gabung(x["status"] for x in dampak),
            "Respons_Teks": gabung(x["teks"] for x in r.get("Respons_Mitigasi", [])),
            "Respons_Konsep": gabung(x["konsep"] for x in r.get("Respons_Mitigasi", [])),
            "Relasi": gabung(rel), "Penanda_Kausal": gabung(pen),
            "Claim_Holder": holder, "Claim_Type": ctype,
            "Negasi_Dibuang": gabung(p["teks"] for p in r.get("Peristiwa_Risiko", []) if p.get("negasi")),
            "OCR_Conf": row.get("OCR_Conf", ""), "NLP_Status_Segmen": row.get("NLP_Status", ""),
            "Skor_Keyakinan": skor_keyakinan(sr_k, sr_t, dr_k, dr_t, any("[kausal]" in x for x in rel), aktor, row.get("OCR_Conf", "")),
            "Validation_Status": "Candidate",
        })
    return kandidat, entitas, dibuang


# ----------------------------------------------------------------------------- publication date of news items
RX_URL_TGL = [re.compile(r"/((?:19|20)\d{2})/(\d{1,2})/(\d{1,2})/"),                 # kompas, suara, tribun: /2022/02/09/
              re.compile(r"/read/((?:19|20)\d{2})(\d{2})(\d{2})/"),                     # bisnis: /read/20220210/
              re.compile(r"/((?:19|20)\d{2})(\d{2})(\d{2})\d{6}-\d+-\d+/")]           # cnnindonesia: /20220208194744-20-756690/
RX_CETAK = re.compile(r"\b(\d{1,2})/(\d{1,2})/(\d{2}),\s*\d{1,2}:\d{2}\s*[AP]M", re.I)
HARI = r"(?:Senin|Selasa|Rabu|Kamis|Jumat|Jum'at|Sabtu|Minggu)"
RX_DATELINE = [re.compile(HARI + r",?\s+(\d{1,2})\s+([A-Za-z]{3,9})\.?\s+((?:19|20)\d{2})"),          # Selasa, 08 Feb 2022
               re.compile(r"\b(\d{1,2})\s+([A-Za-z]{3,9})\.?\s+((?:19|20)\d{2})\s*[|,]?\s*\d{1,2}[:.]\d{2}\s*WIB"),  # 9 Feb 2022, 10:33 WIB
               re.compile(r"\b(\d{1,2})/(\d{1,2})/((?:19|20)\d{2}),?\s+\d{1,2}:\d{2}")]                     # 09/02/2022 12:20
BATAS_SIDEBAR_HARI = 45        # dates within 45 days of the print date are treated as sidebar/access dates, not publication dates


def _tgl(y, m, d):
    from datetime import date as _date
    try:
        if not str(m).isdigit():
            m = BULAN.get(str(m).lower()[:3]) or BULAN.get(str(m).lower())
        return _date(int(y), int(m), int(d)) if m else None
    except (ValueError, TypeError):
        return None


def tanggal_terbit_berita(teks, tgl_v25):
    """Publication date of a news article from the text of a browser-printed PDF.
    Order: (1) date in the article URL (mode), (2) dateline at the start of the text that is not close to the print
    date, (3) extractor date when not close to the print date, (4) empty (safer than an access date)."""
    from collections import Counter as _C
    cetak = [_tgl("20" + y, m, d) for m, d, y in RX_CETAK.findall(teks)]
    cetak = [c for c in cetak if c]
    batas = min(cetak) if cetak else None
    sah = lambda t: t and t.year >= 1990 and (batas is None or (batas - t).days > BATAS_SIDEBAR_HARI)
    url = []
    for u in re.findall(r"https?://\S+", teks):
        for rx in RX_URL_TGL:
            m = rx.search(u)
            if m:
                t = _tgl(*m.groups())
                if sah(t):
                    url.append(t)
                break
    if url:
        return _C(url).most_common(1)[0][0].isoformat(), "url_artikel"
    awal = teks[:4000]
    temuan = []
    for rx in RX_DATELINE:
        for m in rx.finditer(awal):
            g = m.groups()
            t = _tgl(g[2], g[1], g[0])
            if sah(t):
                temuan.append((m.start(), t))
    if temuan:
        return min(temuan)[1].isoformat(), "dateline"          # earliest dateline in the document
    m = re.match(r"^((?:19|20)\d{2})-(\d{2})-(\d{2})$", str(tgl_v25).strip())
    if m:
        t = _tgl(*m.groups())
        if sah(t):
            return t.isoformat(), "v25"
        return "", "v25_ditolak_tanggal_akses"
    return "", "tidak_ditemukan"


def perbaiki_tanggal_berita(seg, out):
    """Replace Tanggal_Publikasi of news documents with the detected publication date; write the audit file tanggal_berita.csv."""
    berita = seg["Corpus_ID"].str.contains(r"(?i)\bberita\b(?!\s+acara)", na=False)
    if not berita.any():
        seg["Sumber_Tanggal"] = ""
        return seg
    audit = []
    peta = {}
    for doc, g in seg[berita].groupby("Doc_ID", sort=False):
        teks = " ".join(g.sort_values("Segment_ID")["Text_NER"].astype(str))
        lama = g["Tanggal_Publikasi"].iloc[0]
        baru, sumber = tanggal_terbit_berita(teks, lama)
        peta[doc] = (baru, sumber)
        audit.append({"Doc_ID": doc, "Document_Title": g["Document_Title"].iloc[0] if "Document_Title" in g else "",
                      "Tanggal_v25": lama, "Tanggal_Terbit": baru, "Sumber_Tanggal": sumber})
    seg["Sumber_Tanggal"] = [peta.get(d, ("", ""))[1] if b else "" for d, b in zip(seg["Doc_ID"], berita)]
    seg["Tanggal_Publikasi"] = [peta[d][0] if b else t for d, b, t in zip(seg["Doc_ID"], berita, seg["Tanggal_Publikasi"])]
    a = pd.DataFrame(audit)
    out.mkdir(parents=True, exist_ok=True)
    a.to_csv(out / "tanggal_berita.csv", index=False, encoding="utf-8-sig")
    print("News publication dates (audit: tanggal_berita.csv): " +
          ", ".join(f"{k}={v}" for k, v in a["Sumber_Tanggal"].value_counts().items()))
    return seg


def muat_segmen(args):
    perlu = ["Segment_ID", "Doc_ID", "Final_Doc_ID", "Corpus_ID", "Source_Type", "Document_Title", "Tanggal_Publikasi",
             "Document_Year", "Page_Start", "OCR_Conf", "NLP_Status", "Text_NER"]
    kolom = list(pd.read_csv(args.segmen, nrows=0, encoding="utf-8-sig").columns)
    pakai = [c for c in perlu if c in kolom]
    if "Text_NER" not in kolom:
        pakai.append("Text_Raw")                  # fallback when Text_NER is missing
    seg = pd.read_csv(args.segmen, dtype=str, encoding="utf-8-sig", usecols=pakai).fillna("")
    if "NLP_Status" in seg.columns:
        seg = seg[seg["NLP_Status"].isin(STATUS_DIPAKAI)]
    if args.dokumen and Path(args.dokumen).exists():
        doc = pd.read_csv(args.dokumen, dtype=str, encoding="utf-8-sig").fillna("")
        if "Evidence_Function" in doc.columns:
            seg = seg.merge(doc[["Doc_ID", "Evidence_Function"]], on="Doc_ID", how="left").fillna("")
    if "Evidence_Function" not in seg.columns:
        seg["Evidence_Function"] = ""
    if not getattr(args, "sertakan_ilmiah", False):
        n0 = len(seg)
        ilmiah = seg["Evidence_Function"].str.contains("Scientific", case=False, na=False)
        seg = seg[~ilmiah]
        if n0 - len(seg):
            print(f"Scholarly publications excluded from candidate extraction: {n0 - len(seg)} segments "
                  f"(used for ontology construction, not as case evidence; use --sertakan-ilmiah to include them)")
    if not getattr(args, "sertakan_normatif", False):
        n0 = len(seg)
        seg = seg[~seg["Evidence_Function"].str.match(r"(?i)^normative/legal", na=False)]
        if n0 - len(seg):
            print(f"Legislation (Normative/legal context) excluded from candidate extraction: {n0 - len(seg)} segments "
                  f"(used as normative context; use --sertakan-normatif to include them)")
    seg = perbaiki_tanggal_berita(seg, Path(args.output))
    seg["G0_Status"] = ""
    if getattr(args, "g0", None):
        g0 = pd.read_excel(args.g0, sheet_name="G0", dtype=str).fillna("")
        izin = [x.strip() for x in args.g0_izinkan.split(",")]
        peta = dict(zip(g0["Doc_ID"], g0["G0_Final"]))
        seg["G0_Status"] = seg["Doc_ID"].map(peta).fillna("")
        n0 = len(seg)
        seg = seg[seg["G0_Status"].isin(izin)]
        print(f"Qualification filter ({', '.join(izin)}): {len(seg)} of {n0} segments used")
    return seg


def cmd_ekstrak(args):
    o = Ontologi(args.ontologi)
    seg = muat_segmen(args)
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    print(f"Segments processed: {len(seg)}")
    semua_k, semua_e, semua_b = [], [], []
    for i, (_, row) in enumerate(seg.iterrows(), start=1):
        k, e, b = ekstrak_segmen(o, row)
        semua_k += k
        semua_e += e
        semua_b += b
        if i % 1000 == 0:
            print(f"  {i}/{len(seg)} segments, {len(semua_k)} candidates")
    dk = pd.DataFrame(semua_k)
    de = pd.DataFrame(semua_e)
    dk.to_csv(out / "kandidat_risiko.csv", index=False, encoding="utf-8-sig")
    db = pd.DataFrame(semua_b, columns=["Segment_ID", "Corpus_ID", "Kalimat_Ke", "Kalimat", "Risk_Event_Konsep", "Alasan_Dibuang"])
    db.to_csv(out / "kandidat_dibuang.csv", index=False, encoding="utf-8-sig")
    de.to_csv(out / "entitas.csv", index=False, encoding="utf-8-sig")

    # ---- gold-standard sample (stratified by corpus; segments with and without candidates, so that recall can be measured)
    rnd = random.Random(args.seed)
    punya = set(dk["Segment_ID"]) if len(dk) else set()
    pilih = []
    for corp, g in seg.groupby("Corpus_ID"):
        kuota = max(5, round(args.sampel * len(g) / len(seg)))
        ids = list(g["Segment_ID"])
        ya = [x for x in ids if x in punya]
        tidak = [x for x in ids if x not in punya]
        rnd.shuffle(ya)
        rnd.shuffle(tidak)
        h = kuota // 2
        ambil = ya[:h] + tidak[:kuota - min(h, len(ya))]
        pilih += ambil[:kuota]
    sampel = seg[seg["Segment_ID"].isin(pilih)][["Segment_ID", "Corpus_ID", "Document_Title", "Text_NER"]].copy()
    for c in ("Gold_Risk_Event", "Gold_Risk_Source", "Gold_Risk_Impact", "Gold_Aktor", "Catatan_Anotator"):
        sampel[c] = ""
    daftar = pd.DataFrame([{"Konsep_ID": c, "Label": o.label(c), "Cabang": o.cabang(c) or "", "Level": o.level(c)}
                           for c in o.kelas])
    petunjuk = pd.DataFrame({"Petunjuk": [
        "Isi kolom Gold_* dengan ID konsep dari sheet Daftar_Konsep, pisahkan dengan titik koma (;).",
        "Gold_Risk_Event: peristiwa risiko yang BENAR-BENAR terjadi/dilaporkan dalam segmen (abaikan yang dinegasikan).",
        "Kosongkan kolom bila segmen tidak memuat elemen tersebut - kosong juga jawaban yang dievaluasi.",
        "Anotasi dikerjakan TANPA melihat prediksi sistem agar gold standard tidak bias.",
        "Disarankan 2 anotator independen; ukur kesepakatan dengan: tahap3_ekstraksi_kandidat.py kesepakatan --a FILE_A --b FILE_B, lalu satukan jadi 1 file konsensus untuk evaluasi.",
    ]})
    with pd.ExcelWriter(out / "anotasi_gold_KOSONG.xlsx", engine="openpyxl") as xw:
        sampel.to_excel(xw, sheet_name="Anotasi", index=False)
        daftar.to_excel(xw, sheet_name="Daftar_Konsep", index=False)
        petunjuk.to_excel(xw, sheet_name="Petunjuk", index=False)
    pred = agregasi_prediksi(dk, sampel["Segment_ID"])
    pred.to_csv(out / "prediksi_sampel.csv", index=False, encoding="utf-8-sig")

    # ---- summary
    lines = [f"Segmen diproses       : {len(seg)}",
             f"Segmen berkandidat    : {len(punya)}",
             f"Kandidat risiko       : {len(dk)}",
             f"Kalimat-peristiwa dibuang filter: {len(db)} (audit: kandidat_dibuang.csv)",
             f"Entitas dikenali      : {len(de)}",
             f"Sampel anotasi gold   : {len(sampel)} segmen"]
    if len(dk):
        lines.append("\nRisk Event terbanyak:")
        cnt = Counter(c for v in dk["Risk_Event_Konsep"] for c in parse_konsep(v))
        lines += [f"  {c:<28} {n}" for c, n in cnt.most_common(10)]
        lines.append("\nKelengkapan triple:")
        lengkap = ((dk["Risk_Source_Konsep"] != "") & (dk["Risk_Impact_Konsep"] != "")).sum()
        lines.append(f"  Source+Event+Impact lengkap: {lengkap} ({100 * lengkap / len(dk):.1f}%)")
        lines.append("\nKandidat per korpus:")
        lines += [f"  {k:<28} {v}" for k, v in dk["Corpus_ID"].value_counts().items()]
        lines.append("\nClaim_Type:")
        lines += [f"  {k:<24} {v}" for k, v in dk["Claim_Type"].value_counts().items()]
    if len(db):
        lines.append("\nAlasan dibuang:")
        lines += [f"  {k:<34} {v}" for k, v in db["Alasan_Dibuang"].value_counts().items()]
    txt = "\n".join(lines)
    (out / "ringkasan_tahap3.txt").write_text(txt, encoding="utf-8")
    print(txt)
    print(f"\nResults in: {out}")


def agregasi_prediksi(dk, seg_ids):
    """Merge predictions per segment (union of the concepts of all candidates in the segment)."""
    rows = []
    for sid in seg_ids:
        sub = dk[dk["Segment_ID"] == sid] if len(dk) else dk

        def u(col):
            return gabung(c for v in (sub[col] if len(sub) else []) for c in parse_konsep(v))
        rows.append({"Segment_ID": sid, "Pred_Risk_Event": u("Risk_Event_Konsep"), "Pred_Risk_Source": u("Risk_Source_Konsep"),
                     "Pred_Risk_Impact": u("Risk_Impact_Konsep"), "Pred_Aktor": u("Aktor_Konsep")})
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------- evaluation
def cmd_evaluasi(args):
    """Precision/recall/F1 of extraction against the gold standard (strict = same concept,
    lenient = concept in the same parent group of the ontology)."""
    o = Ontologi(args.ontologi)
    out = Path(args.output)
    gold = pd.read_excel(args.gold, sheet_name="Anotasi", dtype=str).fillna("")
    pred = pd.read_csv(args.prediksi or out / "prediksi_sampel.csv", dtype=str).fillna("")
    df = gold.merge(pred, on="Segment_ID", how="left").fillna("")

    def induk(c):
        p = o.jalur_ke_root(c)
        return p[1] if len(p) > 1 else c

    rows, per_kelas = [], []
    for el in ("Risk_Event", "Risk_Source", "Risk_Impact", "Aktor"):
        for mode in ("strict", "lenient"):
            tp = fp = fn = 0
            kel = defaultdict(lambda: [0, 0, 0])
            for _, r in df.iterrows():
                g = set(parse_konsep(r[f"Gold_{el}"]))
                p = set(parse_konsep(r[f"Pred_{el}"]))
                if mode == "lenient":
                    g, p = {induk(x) for x in g if x in o.kelas}, {induk(x) for x in p if x in o.kelas}
                tp += len(g & p)
                fp += len(p - g)
                fn += len(g - p)
                if mode == "strict":
                    for c in g & p: kel[c][0] += 1
                    for c in p - g: kel[c][1] += 1
                    for c in g - p: kel[c][2] += 1
            P = tp / (tp + fp) if tp + fp else 0.0
            R = tp / (tp + fn) if tp + fn else 0.0
            F = 2 * P * R / (P + R) if P + R else 0.0
            rows.append({"Elemen": el, "Mode": mode, "TP": tp, "FP": fp, "FN": fn,
                         "Precision": round(P, 3), "Recall": round(R, 3), "F1": round(F, 3)})
            if mode == "strict":
                for c, (a, b, d) in kel.items():
                    p_ = a / (a + b) if a + b else 0
                    r_ = a / (a + d) if a + d else 0
                    per_kelas.append({"Elemen": el, "Konsep": c, "TP": a, "FP": b, "FN": d, "Precision": round(p_, 3),
                                      "Recall": round(r_, 3), "F1": round(2 * p_ * r_ / (p_ + r_), 3) if p_ + r_ else 0})
    res = pd.DataFrame(rows)
    out.mkdir(parents=True, exist_ok=True)
    res.to_csv(out / "evaluasi_ekstraksi.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(per_kelas).to_csv(out / "evaluasi_per_konsep.csv", index=False, encoding="utf-8-sig")
    print(res.to_string(index=False))
    print(f"\nSaved: {out / 'evaluasi_ekstraksi.csv'} and evaluasi_per_konsep.csv")


def cmd_kesepakatan(args):
    """Agreement of two gold-standard annotators: mean Jaccard per segment and Cohen's kappa
    for the presence or absence of each concept in each segment."""
    a = pd.read_excel(args.a, sheet_name="Anotasi", dtype=str).fillna("")
    b = pd.read_excel(args.b, sheet_name="Anotasi", dtype=str).fillna("")
    m = a.merge(b, on="Segment_ID", suffixes=("_A", "_B"))
    rows = []
    for el in ("Risk_Event", "Risk_Source", "Risk_Impact", "Aktor"):
        jac, ya, yb = [], [], []
        semua = sorted({c for col in (f"Gold_{el}_A", f"Gold_{el}_B") for v in m[col] for c in parse_konsep(v)})
        for _, r in m.iterrows():
            sa, sb = set(parse_konsep(r[f"Gold_{el}_A"])), set(parse_konsep(r[f"Gold_{el}_B"]))
            jac.append(1.0 if not (sa | sb) else len(sa & sb) / len(sa | sb))
            for c in semua:
                ya.append(c in sa)
                yb.append(c in sb)
        n = len(ya)
        if n:
            po = sum(x == y for x, y in zip(ya, yb)) / n
            pa, pb = sum(ya) / n, sum(yb) / n
            pe = pa * pb + (1 - pa) * (1 - pb)
            k = (po - pe) / (1 - pe) if pe < 1 else 1.0
        else:
            po = k = float("nan")
        rows.append({"Elemen": el, "Segmen": len(m), "Rata_Jaccard": round(sum(jac) / len(jac), 3) if jac else None,
                     "Persetujuan_%": round(100 * po, 1), "Cohen_kappa": round(k, 3)})
    res = pd.DataFrame(rows)
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    res.to_csv(out / "kesepakatan_anotator.csv", index=False, encoding="utf-8-sig")
    print(res.to_string(index=False))
    print(f"Saved: {out / 'kesepakatan_anotator.csv'}")


def main():
    ap = argparse.ArgumentParser(description="Rule-based extraction of candidate records (Section 2.4)")
    ap.add_argument("--ontologi", default=str(BASE / "config" / "ontologi_risiko.yaml"))
    ap.add_argument("--output", default=str(OUT_DEFAULT))
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("ekstrak")
    e.add_argument("--segmen", required=True, help="path of segmen.csv from tahap1_extract_corpus_v25.py")
    e.add_argument("--dokumen", default=None, help="path of dokumen.csv (for Evidence_Function)")
    e.add_argument("--g0", default=None, help="g0_kualifikasi.xlsx from tahap2_g0.py (optional; only qualified documents are processed)")
    e.add_argument("--g0-izinkan", default="Pass,Conditional Pass", help="qualification statuses to process")
    e.add_argument("--sertakan-normatif", action="store_true", help="include legislation (default: excluded)")
    e.add_argument("--sertakan-ilmiah", action="store_true", help="include scholarly publications (default: excluded)")
    e.add_argument("--sampel", type=int, default=200, help="number of segments in the gold-standard sample")
    e.add_argument("--seed", type=int, default=42)
    v = sub.add_parser("evaluasi")
    v.add_argument("--gold", required=True, help="completed gold-standard annotation")
    v.add_argument("--prediksi", default=None)
    k = sub.add_parser("kesepakatan")
    k.add_argument("--a", required=True, help="gold-standard annotation file of annotator A")
    k.add_argument("--b", required=True, help="gold-standard annotation file of annotator B")
    args = ap.parse_args()
    {"ekstrak": cmd_ekstrak, "evaluasi": cmd_evaluasi, "kesepakatan": cmd_kesepakatan}[args.cmd](args)


if __name__ == "__main__":
    main()
