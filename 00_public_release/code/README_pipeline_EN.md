# Pipeline code

This folder holds the code used to build the evidence-linked risk knowledge graph described in the article. Section numbers refer to the article.

The code is provided for transparency. It cannot be rerun end to end from this release, for two reasons:

- it needs the source corpus (6,072 documents), which is not redistributed because news articles are protected by copyright and primary institutional records contain personal data of landholders;
- some steps need intermediate files that are available from the corresponding author on request (see *Inputs not in this release* below).

## Language
The scripts were written for an Indonesian corpus. Their comments, docstrings, help texts and printed messages are in English. Identifiers, command names (for example `ekstrak`, `uji`, `finalisasi`), file names and column names remain in Indonesian, as used in the study, and the contents of the output files they write (column names, review-sheet instructions and summary reports) are unchanged. This guide describes every script in English. The extraction patterns are Indonesian regular expressions, because they match Indonesian text.

## Setup
- Python 3.8 or later. All scripts parse under Python 3.8 syntax.
- The study was run on Windows. The usage examples in the docstrings use forward-slash paths, which work on Windows, Linux and macOS.

```
python -m venv .venv
.venv\Scripts\activate            (Windows)   or   source .venv/bin/activate   (Linux/macOS)
pip install -r requirements.txt
```

Text extraction (`tahap1_extract_corpus_v25.py`) also needs the following external programs:

- Tesseract OCR with the Indonesian language data;
- LibreOffice, or Microsoft Word with `pywin32`, to convert `.doc` files.

The scripts look for the ontology configuration at `config/ontologi_risiko.yaml` next to the scripts. Create it from this release before running any step:

```
mkdir config
copy ..\ontology\extraction_patterns_ontologi_risiko.yaml config\ontologi_risiko.yaml      (Windows)
cp ../ontology/extraction_patterns_ontologi_risiko.yaml config/ontologi_risiko.yaml        (Linux/macOS)
```

Alternatively, pass `--ontologi <path>` to the scripts that accept it. Results are written to `output/<step>/` next to the scripts unless `--output` is given.

## Scripts in order of use

| Step | Script and command | Main outputs | Article |
|---|---|---|---|
| 1 | `tahap1_extract_corpus_v25.py --dataset <corpus folder> --output <folder>`: text extraction from PDF (digital and scanned, with OCR), DOCX, DOC, images and TXT; segmentation; document metadata | `dokumen.csv` (one row per document), `segmen.csv` (one row per segment) | 2.2 |
| 2 | `tahap2_g0.py --dokumen dokumen.csv`: evidence qualification score (components D1–D4) and Pass / Conditional Pass / Rework, with a column for manual correction | `g0_kualifikasi.xlsx` | 2.2, 3.1 |
| 3 | `tahap3_ekstraksi_kandidat.py ekstrak --segmen segmen.csv --dokumen dokumen.csv --g0 g0_kualifikasi.xlsx`: rule-based extraction of candidate records (concepts, relations, causal markers, actors, locations, dates, claims) from qualified case-evidence segments; scholarly publications and legislation are excluded by default | `kandidat_risiko.csv`, `entitas.csv`, `kandidat_dibuang.csv` (removed sentences with the reason) | 2.4 |
| 4 | `tahap4_uji_semantik.py uji --kandidat kandidat_risiko.csv`: semantic tests U1–U7, candidate score, suggested decision, cross-source support, and event clustering | `uji_semantik.csv`, `klaster.csv`, `klaster_anggota.csv`, `dukungan_lintas_sumber.csv`, screening template | 2.5 |
| 5 | `tahap4_validasi_pakar.py buat --pakar P1 --min-dok 2` (all clusters) and `buat --pakar P2 --min-dok 2 --sampel 80` (stratified sample); after screening, `rekap --lembar <completed sheets>` | one screening workbook per researcher; agreement (Cohen's κ) and a consensus sheet for adjudication | 2.6, 3.2 |
| 6 | `tahap4_uji_semantik.py finalisasi --lembar <consensus sheet>`: screened risk instances | `o1_validated.csv`, `o1_anggota_kandidat.csv` | 2.6, 3.2 |
| 7 | `tahap5_literatur.py analisis --segmen segmen.csv --dokumen dokumen.csv`: support of the ontology concepts and concept pairs in the scholarly publications of the corpus | concept coverage, relations, candidate definitions (summarised in `data/ontology_literature_support.xlsx`) | 2.3, 3.4 |
| 8 | `tahap5_6_ontologi_rkg.py ekspor-owl`, then `cq`, then `dataset`: OWL knowledge graph, competency queries and knowledge-based dataset | `rkg_risiko.owl`, `cq_rekap.csv`, `knowledge_based_dataset.csv` | 2.7, 3.4 |
| 9 | `cluster_conflicts_v2.py --tests uji_semantik.csv --members event_cluster_members.csv --rules claim_attribution_rules_v2.py --clusters event_clusters_517_summary.csv`: clusters proposed as containing conflicting claims | column added to the cluster table (158 of 517 clusters) | 2.6, 3.3 |
| 10 | `build_kg_v4_and_dataset.py --owl rkg_risiko.owl --dataset knowledge_based_dataset.csv --instances screened_risk_instances_191.csv --claims candidate_claim_attribution.csv --out-owl … --out-dataset …`: final graph and dataset, with the revised claim attribution and the verified conflict status | final knowledge graph (17,858 triples) and dataset (190 rows) | 2.6, 2.7, 3.3, 3.4 |
| 11 | `cek_recall.py sampel --segmen segmen.csv --dokumen dokumen.csv --g0 g0_kualifikasi.xlsx --kandidat <candidate records>` draws the stratified sample of 200 sentences (C = candidate sentences, 80; U1 = non-candidate sentences with an event trigger, 60; U2 = non-candidate sentences with a domain keyword only, 30; U3 = other, 30; seed 2026); after labelling, `cek_recall.py hitung` | labelling sheet and hidden key; sentence-level precision (Wilson interval), stratum-weighted recall and the domain-keyword baseline (Jeffreys intervals, 20,000 Monte Carlo draws, seed 2026): `hasil_recall.txt`, `keyword_baseline.json` | 3.2 |
| 12 | `shared_origin.py --segments … --meta … --pkg … --threshold 0.3`: families of supporting documents that share a report | `shared_origin_by_instance.csv` | 2.6, 3.2 |
| 13 | `score_practitioner_tasks.py --worksheets <folder> --out <folder>`: scoring of the practitioner worksheets against the answer key | task scores, questionnaire ratings, open answers | 2.8, 3.5; Table 6 |

`sim_ontologi.py` is a module that the other scripts import. It computes the ontology-based similarity (Sim1–Sim3 and their weighted combination, after Han, 2021). It also has two commands of its own: `info` and `sensitivitas`, which tests the sensitivity of the similarity weights.

The scripts have further commands that are not needed for the results in the article:

- `tahap3_ekstraksi_kandidat.py evaluasi` and `kesepakatan`, for a gold-standard annotation;
- `tahap4_uji_semantik.py kappa` and `akurasi`.

The precision and recall reported in the article come from step 11, and the screening agreement from step 5.

## Public files in this release
The knowledge graph and the dataset in `../ontology/` and `../data/` were derived from the outputs of step 10 by:

- removing the representative sentences, the competing-claim texts and the `Teks` column;
- adding English labels and an ontology header.

See `../README.md`.

## Main parameters (set in the code)

| Parameter | Value | Location |
|---|---|---|
| Candidate score | 0.25·U2 + 0.20·U3 + 0.15·U4 + 0.10·U5 + 0.30·U6 | `BOBOT_SKOR`, `tahap4_uji_semantik.py` |
| Strength of relation evidence (U3) | causal 1.0; co-occurrence 0.6; across sentences 0.4 | `NILAI_BUKTI`, `tahap4_uji_semantik.py` |
| Minimum case similarity for supporting evidence | 0.75 | `AMBANG_SIM_KASUS`, `tahap4_uji_semantik.py` |
| Event clustering | new cluster after a gap of more than 3 days; at most 14 days per cluster | `JEDA_HARI_KLASTER`, `RENTANG_MAKS_KLASTER`, `tahap4_uji_semantik.py` |
| Low OCR confidence | below 60 | `OCR_RENDAH`, `tahap3_ekstraksi_kandidat.py` and `tahap4_uji_semantik.py` |
| Similarity weights α, β, γ | 0.3333, 0.3333, 0.3334 | `similarity` section of the ontology configuration YAML |
| Shared-origin threshold | 5-gram Jaccard ≥ 0.30 | `--threshold`, `shared_origin.py` |

## Inputs not in this release
The following inputs are available from the corresponding author on reasonable request:

| Input | Needed by | Why it is not included |
|---|---|---|
| Source corpus and its `segmen.csv` and `dokumen.csv` | steps 1–4, 7, 11, 12 | Copyrighted news; personal data in primary records |
| `claim_attribution_rules_v2.py` (claim attribution rules) | steps 9–10 | Its actor lexicon lists names of quoted persons |
| Candidate records, cluster tables, screening workbooks, screened instances and attributed claims | steps 5–6, 9–10, 12 | They contain source sentences and names of quoted persons |
| Completed practitioner worksheets | step 13 | They record the participants' positions |
| `config/sinonim_literatur_en.yaml` (English synonyms of the concepts) | step 7 | Working file of the literature analysis |
