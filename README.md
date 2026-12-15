# Data, code and validation records

**Manuscript:** *Repetition and Contestation in Multisource Evidence of a Land Acquisition Conflict: An Evidence-Linked Knowledge Graph Approach*, submitted to the *Journal of Social Computing*.

This repository holds the materials behind the manuscript: the ontology, knowledge graph, dataset and pipeline code, and the de-identified records that reproduce the validation figures. It contains no text from the source documents and no names of persons. On acceptance, it will be archived in Zenodo with a DOI.

## Contents

The repository has two parts.

1. `00_public_release/`: the ontology, knowledge graph, knowledge-based dataset and pipeline code. Data are released under CC BY 4.0 and code under the MIT License. See `00_public_release/README.md`.
2. Folders `01`–`05`: the records behind the validation figures in the manuscript, so that reviewers can recompute them:

- screening agreement;
- sentence-level precision and recall, and the keyword baseline;
- shared-origin reports;
- claim attribution and verified conflicting claims;
- the practitioner evaluation.

The repository contains no text from the source documents and no names of persons. Records are identified only by codes (cluster, risk instance, segment, candidate and participant IDs), which also appear in `00_public_release/`. All column names, codes and categories are in English. Section, table and figure numbers refer to the manuscript.

## How to check the figures

From this folder, run:

```
python reproduce_validation.py
```

It needs Python 3.8 or later, pandas, numpy and scipy. It prints every figure listed in the table below, computed from the files in this repository. The output matches the manuscript.

| Figure in the manuscript | Section | File |
|---|---|---|
| 225 screened clusters: 86 Pass, 123 Conditional Pass, 16 Rework; rule-based suggestion vs consensus | 3.2; Tables 3–4 | `01_screening/screened_clusters_225.csv` |
| Agreement 95.0% and Cohen's κ = 0.91 on 80 jointly assessed clusters; κ per criterion K1–K5 | 2.6, 3.2 | `01_screening/screener_scores_K1_K5.csv` |
| Mean K2 vs number of documents (Spearman ρ = 0.73) and vs number of source categories (ρ = 0.33), *n* = 225 | 3.2 | both files in `01_screening/` |
| Precision of candidate sentences 85.0% (95% CI 75.6–91.2%); stratum-weighted recall 33.6% (17.7–41.0%) | 3.2 | `02_recall_and_baseline/` |
| Keyword baseline: 216,081 sentences flagged; precision 13.2% (10.0–22.3%); recall 93.6% (60.3–96.6%) | 3.2 | `02_recall_and_baseline/` |
| Shared-origin reports in 82 of 191 instances (42.9%); mean 22.1% of documents in shared families; medians 4 documents vs 3 origins; 12 single-origin instances; no family spans source categories | 2.6, 3.2 | `03_shared_origin/shared_origin_by_instance.csv` |
| Attribution sample: 73 of 100 claims correctly attributed | 2.4, 3.3 | `04_claims_and_conflicts/attribution_sample_100.csv` |
| 110 proposed conflicts, 30 verified (15.71% of 191 instances) | 2.6, 3.3 | `04_claims_and_conflicts/conflict_status_191_instances.csv` |
| Task scores, claims listed, recognition of the repeated quotation, Scenario B "70–80%" claim; PU 3.34 (SD 0.76), EU 3.19 (SD 0.88) | 2.8, 3.5; Table 6 | `05_practitioner_evaluation/` |

## Files

### 00_public_release
| Folder | Content | Manuscript |
|---|---|---|
| `ontology/` | Ontology and knowledge graph (191 risk instances; RDF/XML and Turtle), English and Indonesian labels, SPARQL competency queries CQ1–CQ6 with their expected results, extraction patterns | Sections 2.3, 2.7, 3.4; Tables 1, 5; Figs. 2–3 |
| `data/` | Knowledge-based dataset (190 instances) and literature support of the ontology concepts | Sections 2.7, 3.4 |
| `code/` | Pipeline code, including the recall and shared-origin scripts | Section 2 |
| `docs/` | English data dictionary | — |

The representative sentences and competing-claim texts are left out of the graph and dataset, as they will be in the public deposit (see `00_public_release/README.md`).

### 01_screening
`screened_clusters_225.csv`: one row per cluster supported by at least two documents.

| Column | Meaning |
|---|---|
| `cluster_id` | Event cluster ID |
| `risk_event` | Risk event concept(s), with the class names of Fig. 3 |
| `n_documents` | Number of supporting documents |
| `n_source_categories`, `source_categories` | Number and names of source categories: news media, primary institutional record, court decision, civil-society report |
| `rule_based_suggestion` | Suggestion of the cluster-level rule (Section 2.5): Pass, Conditional Pass or Rework |
| `consensus_decision` | Final decision after screening and adjudication |
| `merged_into_cluster` | Cluster into which this cluster was merged, if any |
| `risk_instance_id` | Resulting risk instance (blank for Rework or merged clusters) |

`screener_scores_K1_K5.csv`: one row per screener and cluster. P1 screened all 225 clusters. P2 screened a random sample of 80, stratified by priority.

| Column | Meaning |
|---|---|
| `screener` | P1 or P2 |
| `priority` | A = rule-based suggestion Pass or Conditional Pass; B = Rework (Section 2.5) |
| `K1_semantic_accuracy` … `K5_consistency_traceability` | Criterion scores, 1–4 (Section 2.6) |
| `derived_decision` | Decision derived from the scores |

### 02_recall_and_baseline
`recall_sample_200_labels.csv`: the stratified random sample of 200 case-evidence sentences.

| Column | Meaning |
|---|---|
| `stratum` | C = candidate sentence; U1 = non-candidate with an event trigger; U2 = non-candidate with a domain keyword only; U3 = other |
| `segment_id`, `sentence_in_segment` | Location of the sentence in the corpus |
| `source_category` | Category of the source document |
| `domain_keyword_match` | 1 if the sentence matches the domain-keyword pattern of the baseline (`RX_DOMAIN` in `00_public_release/code/cek_recall.py`) |
| `label_reports_risk_event` | Annotator's label: 1 = reports a land acquisition risk event in the case; 0 = does not. The annotator labelled the sentences without seeing the stratum. |

`strata_sizes.json`: number of sentences per stratum, the sample quota, the random seed, and the number of sentences per stratum that match the domain-keyword pattern. These counts are used to weight recall and the keyword baseline.

### 03_shared_origin
`shared_origin_by_instance.csv`: for each of the 191 risk instances, the number of supporting documents, the number of independent origins (families of documents that share a report), the documents in shared families, the size of the largest family, the source categories, and whether a family spans source categories. Documents were placed in the same family when they share a 5-gram Jaccard similarity of at least 0.30 after outlet templates were removed, an identical claim sentence of at least 10 words, or a quotation of at least 8 words (Section 2.6; `00_public_release/code/shared_origin.py`).

### 04_claims_and_conflicts
`attribution_sample_100.csv`: the stratified sample of 100 attributed claims, with the claim type, the actor group assigned by the revised rules (MEDIA, RES = residents, GOV = government, CSO = civil society, JUD = judiciary) and whether the attribution was judged correct.

`conflict_status_191_instances.csv`: for each risk instance, the risk event, source categories, claim provenance (actor group and number of attributed claims), whether conflicting claims were proposed by the initial and revised rules, whether they were submitted for verification, and the verified status used in the manuscript and the knowledge graph.

### 05_practitioner_evaluation
| File | Content |
|---|---|
| `practitioner_task_scores.csv` | Scores per participant and session: scenario, condition (graph view or documents), Task 1 accuracy, Task 2 completeness, Task 3 accuracy, number of claims listed, recognition of the repeated quotation, and finding the "70–80%" claim in Scenario B |
| `practitioner_questionnaire.csv` | Ratings of the six items (1–5) |
| `questionnaire_items_EN.csv` | Wording of the six items, translated from the Indonesian worksheet |
| `practitioner_open_answers_EN.csv` | Answers to the three open questions, translated into English by the authors from the Indonesian originals |

Tasks (Section 2.8): Task 1, identify who made which claims; Task 2, trace the supporting passages; Task 3, identify the information that still required verification and why. Participants are identified by code only. Their profile is summarised in Section 2.8.

## Licences

The records in folders `01`–`05` are released under CC BY 4.0, like the data in `00_public_release/` (see `00_public_release/LICENSE-DATA.txt`); the scripts are released under the MIT License (see `00_public_release/LICENSE-CODE.txt`).

## Available from the corresponding author on request
The following records contain excerpts of copyrighted news or names of quoted persons and are not included in this repository:

- the source sentences behind the recall sample, the attribution sample and the conflict verification notes;
- the candidate records with claim attribution;
- the full screening notes;
- the document register;
- the Indonesian originals of the evaluation materials.
