# Evidence-linked land acquisition risk knowledge graph: Bener Dam–Wadas case (public release)

Version 1.0

Data and code accompanying the article:

> A. Kristanto, Suyoto, P. Mudjihartono, and B. L. Sinaga, Repetition and contestation in multisource evidence of a land acquisition conflict: An evidence-linked knowledge graph approach, *Journal of Social Computing* (submitted).

Section, table and figure numbers below refer to that manuscript.

## Folder structure

```
RKG_Wadas_public/
├── README.md
├── LICENSE-DATA.txt          CC BY 4.0 (ontology, knowledge graph, data, documentation)
├── LICENSE-CODE.txt          MIT (code)
├── ontology/
│   ├── risk_knowledge_graph_public.owl   RDF/XML
│   ├── risk_knowledge_graph_public.ttl   Turtle (same content)
│   ├── competency_queries.rq             SPARQL competency questions with expected results
│   └── extraction_patterns_ontologi_risiko.yaml
├── data/
│   ├── knowledge_based_dataset_190_public.csv
│   └── ontology_literature_support.xlsx
├── code/                     pipeline scripts, README_pipeline_EN.md, requirements.txt
└── docs/
    └── data_dictionary_EN.xlsx
```

## Contents

| File | Content | Article |
|---|---|---|
| `ontology/risk_knowledge_graph_public.owl`, `.ttl` | Domain ontology (66 classes; 68 in Protégé including two structural classes) with the 191 screened risk instances, their source, event, impact, actor and response elements, source categories, claim provenance by actor group, verified conflict status, segment provenance and evidence links. 17,754 RDF triples. | Sections 2.3, 2.7, 3.4; Tables 1, 5; Figs. 2–3 |
| `ontology/competency_queries.rq` | SPARQL queries for the six competency questions, with the results they return on this release (CQ1 281 combinations; CQ2 30; CQ3 4 groups; CQ4 25; CQ5 51; CQ6 191). | Table 5 |
| `ontology/extraction_patterns_ontologi_risiko.yaml` | Ontology configuration used for extraction: classes, parents and the Indonesian synonym patterns (regular expressions) of the 35 operational concepts. | Sections 2.3–2.4 |
| `data/knowledge_based_dataset_190_public.csv` | One row per risk instance (190): `Risk_Instance_ID`, `Group_ID` (157 source-document groups, for document-grouped splitting), `Class_Label` / `Class_Label_Nama` (level-3 Risk Event group: refusal 66, objection and dispute 57, conflict 43, process disruption 24) and binary indicators `f_*` for risk sources, impacts, actors, primary/secondary sources, claiming actor groups and verified conflicting claims. | Sections 2.7, 3.4 |
| `data/ontology_literature_support.xlsx` | Literature support of the operational concepts and concept pairs, and the list of the 241 scholarly publications. | Sections 2.3, 3.4 |
| `code/` | Pipeline code: corpus extraction and qualification, candidate extraction and claim attribution, semantic tests and clustering, screening agreement, ontology and graph construction, recall estimation and keyword baseline (`cek_recall.py`), shared-origin analysis (`shared_origin.py`) and scoring of the practitioner evaluation (`score_practitioner_tasks.py`). `README_pipeline_EN.md` gives the order of the scripts, their inputs and outputs, and the main parameters; `requirements.txt` lists the Python packages. | Section 2 |
| `docs/data_dictionary_EN.xlsx` | English description of the columns, codes and ontology classes. Some entries describe files that are available only on request (see below). | — |

## Language and identifiers

Class, property and individual identifiers are in Indonesian, as produced by the pipeline (for example `PR_Tolak_Pengukuran`, `berdampak_pada`). Every class and property carries two labels: an Indonesian label (`rdfs:label` with `@id`) and an English label (`@en`) with the name used in the article (for example *Refusal of land measurement*, *hasImpact*). In Protégé, choose *View → Render by label (rdfs:label)* and the `en` language to display the English names.

The extraction patterns (`ontology/extraction_patterns_ontologi_risiko.yaml`) are Indonesian regular expressions, because they match Indonesian text; their comments are in English. In the code, all comments, docstrings, help texts and printed messages are in English. Identifiers, command names, file names and column names remain in Indonesian, as produced by the pipeline, so that the code runs unchanged; `code/README_pipeline_EN.md` describes every script and command in English.

## Namespace

The graph uses the local namespace `http://example.org/risiko-pengadaan-tanah#`. It is not resolvable and serves only to identify the terms within this release. The ontology header (`owl:Ontology`) records the title, version, creators, licence and the article to cite.

## Omitted from this release

To protect the personal data of persons quoted in the sources and the copyright of the source texts, this release contains no text taken from the source documents:

- In the knowledge graph, the properties `kalimat_representatif` (representative sentence; *representativeSentence*) and `klaim_tandingan` (text of competing claims; *competingClaims*) are declared but not populated. In the full graph they hold 191 and 30 values (17,858 triples in total). Each instance remains traceable through `segmen_provenance` (segment IDs) and `didukung_evidence` (document IDs).
- In the dataset, the column `Teks` (representative text) was removed.

The de-identified records behind the validation figures (screening decisions and scores, recall labels, shared-origin results, the claim attribution sample, conflict status and the practitioner evaluation) are in folders `01`–`05` of this repository. The full graph and dataset with representative sentences, the candidate records with claim attribution, the full list of 517 event clusters, the screening notes and the source sentences behind the recall and attribution samples are available from the corresponding author on reasonable request. The source documents are not redistributed: news articles are protected by copyright, and primary institutional records contain personal data of landholders.

The code requires the source corpus to run and is provided for transparency. The claim attribution rules (`claim_attribution_rules_v2.py`), used by `cluster_conflicts_v2.py` and `build_kg_v4_and_dataset.py`, are not included because their actor lexicon lists names of quoted persons; they are available on request.

## Licences

- Ontology, knowledge graph, data and documentation: Creative Commons Attribution 4.0 International (CC BY 4.0), see `LICENSE-DATA.txt`.
- Code in `code/`: MIT License, see `LICENSE-CODE.txt`.

Please cite the article above and this record.

## Contact

Andri Kristanto (corresponding author), Doctoral Program in Information Technology, Faculty of Technology and Industry, Universitas Atma Jaya Yogyakarta, Yogyakarta 55281, Indonesia. E-mail: 259313507@students.uajy.ac.id
