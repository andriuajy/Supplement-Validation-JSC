#!/usr/bin/env python3
"""
tahap5_6_ontologi_rkg.py - Ontology export, competency questions and knowledge-based dataset
(Sections 2.7 and 3.4).

Commands:
  ekspor-owl  Ontology (YAML) + screened risk instances -> risk knowledge graph in RDF/OWL that opens
              in Protege (classes, object properties with domain and range, datatype properties and
              individuals, after Han 2021).
  cq          Run the competency questions (SPARQL) on the graph to test whether it can answer questions
              on risk chains, conflicting claims and provenance.
  dataset     Build the knowledge-based dataset: one row per risk instance, labelled with a level of the
              ontology.

Methodological notes:
  - The ontology concepts, classes and relations were formulated by the researchers (Section 2.3) and
    written to config/ontologi_risiko.yaml. This script only exports and queries that ontology.
  - The class labels of the dataset are taken from the ontology, not produced by a machine learning model.

Usage:
  python tahap5_6_ontologi_rkg.py ekspor-owl
  python tahap5_6_ontologi_rkg.py cq
  python tahap5_6_ontologi_rkg.py dataset --target Peristiwa_Risiko --level 3
"""
import argparse
import re
import sys
from pathlib import Path

import pandas as pd

from sim_ontologi import Ontologi, parse_konsep

BASE = Path(__file__).resolve().parent
O1_DEFAULT = BASE / "output" / "tahap4" / "o1_validated.csv"
ANGGOTA_DEFAULT = BASE / "output" / "tahap4" / "o1_anggota_kandidat.csv"
KANDIDAT_DEFAULT = BASE / "output" / "tahap4" / "uji_semantik.csv"
OUT_DEFAULT = BASE / "output" / "tahap5_6"


def _rdf():
    try:
        import rdflib  # noqa: F401
    except ImportError:
        sys.exit('The rdflib package is not installed. Run:  python -m pip install rdflib')
    from rdflib import OWL, RDF, RDFS, XSD, Graph, Literal, Namespace
    return Graph, Literal, Namespace, RDF, RDFS, OWL, XSD


def safe_id(s):
    return re.sub(r"[^A-Za-z0-9_\-]", "_", str(s))


# ----------------------------------------------------------------------------- OWL export
def bangun_graf(o, o1):
    Graph, Literal, Namespace, RDF, RDFS, OWL, XSD = _rdf()
    EX = Namespace(o.meta.get("namespace", "http://example.org/risiko#"))
    g = Graph()
    g.bind("rk", EX)
    g.bind("owl", OWL)
    # classes and hierarchy (Han 2021, 5.1)
    for cid, k in o.kelas.items():
        g.add((EX[cid], RDF.type, OWL.Class))
        g.add((EX[cid], RDFS.label, Literal(k["label"], lang="id")))
        if k["induk"]:
            g.add((EX[cid], RDFS.subClassOf, EX[k["induk"]]))
        if k.get("definisi"):                      # definitions from the literature analysis (tahap5_literatur.py)
            from rdflib.namespace import DCTERMS, SKOS
            g.add((EX[cid], SKOS.definition, Literal(k["definisi"])))
            if k.get("sumber_definisi"):
                g.add((EX[cid], DCTERMS.source, Literal(k["sumber_definisi"])))
    for extra in ("Risk_Instance", "Evidence"):
        g.add((EX[extra], RDF.type, OWL.Class))
    # object properties with domain and range (Han 2021, 5.2)
    for rid, r in o.relasi.items():
        g.add((EX[rid], RDF.type, OWL.ObjectProperty))
        g.add((EX[rid], RDFS.domain, EX[r["domain"]]))
        g.add((EX[rid], RDFS.range, EX[r["range"]]))
        g.add((EX[rid], RDFS.label, Literal(r.get("label", rid), lang="id")))
    for rid, dom, rng in (("punya_elemen", "Risk_Instance", "Konsep_Risiko"), ("didukung_evidence", "Risk_Instance", "Evidence")):
        g.add((EX[rid], RDF.type, OWL.ObjectProperty))
        g.add((EX[rid], RDFS.domain, EX[dom]))
        g.add((EX[rid], RDFS.range, EX[rng]))
    # datatype properties (Han 2021, 5.3)
    dprops = ["kalimat_representatif", "lokasi", "waktu_awal", "impact_status", "claims_provenance",
              "conflicting_claims", "klaim_tandingan", "validated_by", "tanggal_validasi", "segmen_provenance", "source_type"]
    for dp in dprops:
        g.add((EX[dp], RDF.type, OWL.DatatypeProperty))
        g.add((EX[dp], RDFS.range, XSD.string))
    # individuals (Han 2021, 5.4): each risk instance -> linked Source/Event/Impact/Actor element individuals
    for _, r in o1.iterrows():
        ri = EX[safe_id(r["Risk_Instance_ID"])]
        g.add((ri, RDF.type, EX["Risk_Instance"]))
        g.add((ri, RDF.type, OWL.NamedIndividual))
        for dp, col in (("kalimat_representatif", "Kalimat_Representatif"), ("lokasi", "Lokasi"), ("waktu_awal", "Waktu_Awal"),
                        ("impact_status", "Impact_Status"), ("claims_provenance", "Claims_Provenance"),
                        ("conflicting_claims", "Conflicting_Claims"), ("klaim_tandingan", "Klaim_Tandingan"),
                        ("validated_by", "Validated_By"), ("tanggal_validasi", "Tanggal_Validasi"),
                        ("segmen_provenance", "Segmen_Provenance"), ("source_type", "Source_Types")):
            v = str(r.get(col, "")).strip()
            if v:
                g.add((ri, EX[dp], Literal(v)))
        el = {}
        for att, col in (("src", "Risk_Source_Konsep"), ("evt", "Risk_Event_Konsep"), ("imp", "Risk_Impact_Konsep"),
                         ("akt", "Aktor_Konsep"), ("rsp", "Respons_Konsep")):
            el[att] = []
            for c in parse_konsep(r.get(col)):
                if c not in o.kelas:
                    continue
                ind = EX[f"{safe_id(r['Risk_Instance_ID'])}__{att}__{c}"]
                g.add((ind, RDF.type, EX[c]))
                g.add((ind, RDF.type, OWL.NamedIndividual))
                g.add((ri, EX["punya_elemen"], ind))
                el[att].append(ind)
        for s in el["src"]:
            for e in el["evt"]:
                g.add((s, EX["menyebabkan"], e))
        for e in el["evt"]:
            for i in el["imp"]:
                g.add((e, EX["berdampak_pada"], i))
            for a in el["akt"]:
                g.add((e, EX["melibatkan_aktor"], a))
            for m in el["rsp"]:
                g.add((e, EX["direspons_dengan"], m))
        for ev in parse_konsep(r.get("Supporting_Evidence")):
            evn = EX[f"EV_{safe_id(ev)}"]
            g.add((evn, RDF.type, EX["Evidence"]))
            g.add((evn, RDFS.label, Literal(ev)))
            g.add((ri, EX["didukung_evidence"], evn))
    return g, EX


def cmd_ekspor(args):
    o = Ontologi(args.ontologi)
    o1 = pd.read_csv(args.o1, dtype=str, encoding="utf-8-sig").fillna("")
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    g, _ = bangun_graf(o, o1)
    g.serialize(out / "rkg_risiko.ttl", format="turtle")
    g.serialize(out / "rkg_risiko.owl", format="xml")
    print(f"Knowledge graph: {len(g)} triples, {len(o1)} risk instances")
    print(f"Saved: {out / 'rkg_risiko.owl'} (opens in Protege) and rkg_risiko.ttl")


# ----------------------------------------------------------------------------- competency questions
CQ = [
    ("CQ1", "Risk Event apa saja beserta Risk Source dan Risk Impact-nya?", """
        SELECT ?ri ?src_kelas ?evt_kelas ?imp_kelas WHERE {
          ?ri a rk:Risk_Instance ; rk:punya_elemen ?e .
          ?e a ?evt_kelas . ?evt_kelas rdfs:subClassOf* rk:Peristiwa_Risiko .
          OPTIONAL { ?s rk:menyebabkan ?e . ?s a ?src_kelas . ?src_kelas rdfs:subClassOf* rk:Sumber_Risiko }
          OPTIONAL { ?e rk:berdampak_pada ?i . ?i a ?imp_kelas . ?imp_kelas rdfs:subClassOf* rk:Dampak_Risiko }
          FILTER(?evt_kelas != rk:Peristiwa_Risiko)
        } ORDER BY ?ri"""),
    ("CQ2", "Risk instance mana yang memuat klaim yang saling bertentangan (provenance klaim)?", """
        SELECT ?ri ?klaim ?tandingan WHERE {
          ?ri a rk:Risk_Instance ; rk:conflicting_claims "Ya" .
          OPTIONAL { ?ri rk:claims_provenance ?klaim } OPTIONAL { ?ri rk:klaim_tandingan ?tandingan }
        }"""),
    ("CQ3", "Berapa risk instance per kelompok peristiwa (memanfaatkan hierarki taxonomy)?", """
        SELECT ?kelompok (COUNT(DISTINCT ?ri) AS ?jumlah) WHERE {
          ?ri rk:punya_elemen ?e . ?e a ?k . ?k rdfs:subClassOf+ ?kelompok .
          ?kelompok rdfs:subClassOf rk:Peristiwa_Risiko .
        } GROUP BY ?kelompok ORDER BY DESC(?jumlah)"""),
    ("CQ4", "Risk instance mana yang didukung lebih dari satu evidence (triangulasi)?", """
        SELECT ?ri (COUNT(DISTINCT ?ev) AS ?n_evidence) WHERE {
          ?ri rk:didukung_evidence ?ev .
        } GROUP BY ?ri HAVING (COUNT(DISTINCT ?ev) > 1)"""),
    ("CQ5", "Respons/mitigasi apa yang pernah tercatat untuk tiap jenis peristiwa?", """
        SELECT ?evt_kelas ?rsp_kelas WHERE {
          ?e rk:direspons_dengan ?m . ?e a ?evt_kelas . ?m a ?rsp_kelas .
          ?evt_kelas rdfs:subClassOf* rk:Peristiwa_Risiko . ?rsp_kelas rdfs:subClassOf* rk:Respons_Mitigasi .
          FILTER(?evt_kelas != owl:NamedIndividual && ?rsp_kelas != owl:NamedIndividual)
        }"""),
    ("CQ6", "Dari evidence mana sebuah risk instance berasal (traceability ke segmen)?", """
        SELECT ?ri ?segmen WHERE { ?ri a rk:Risk_Instance ; rk:segmen_provenance ?segmen . }"""),
]


def cmd_cq(args):
    o = Ontologi(args.ontologi)
    o1 = pd.read_csv(args.o1, dtype=str, encoding="utf-8-sig").fillna("")
    g, EX = bangun_graf(o, o1)
    pref = f"PREFIX rk: <{EX}>\nPREFIX rdfs: <http://www.w3.org/2000/01/rdf-schema#>\nPREFIX owl: <http://www.w3.org/2002/07/owl#>\n"
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    lines, rekap = [], []
    short = lambda v: str(v).replace(str(EX), "") if v is not None else ""
    for cid, tanya, q in CQ:
        res = list(g.query(pref + q))
        lines.append(f"\n=== {cid}: {tanya}  ({len(res)} jawaban)")
        for row in res[:args.maks]:
            lines.append("  " + " | ".join(short(v) for v in row))
        rekap.append({"CQ": cid, "Pertanyaan": tanya, "Jumlah_Jawaban": len(res), "Terjawab": len(res) > 0})
    txt = "\n".join(lines)
    (out / "cq_hasil.txt").write_text(txt, encoding="utf-8")
    pd.DataFrame(rekap).to_csv(out / "cq_rekap.csv", index=False, encoding="utf-8-sig")
    print(txt)
    print(f"\nCompetency questions answered: {sum(r['Terjawab'] for r in rekap)}/{len(rekap)} -> {out / 'cq_rekap.csv'}")


# ----------------------------------------------------------------------------- dataset
def leluhur_level(o, c, level):
    """Return the ancestor of a concept at a given level (root = 1); a shallower concept is returned as is."""
    p = list(reversed(o.jalur_ke_root(c)))
    return p[level - 1] if len(p) >= level else c


def cmd_dataset(args):
    o = Ontologi(args.ontologi)
    o1 = pd.read_csv(args.o1, dtype=str, encoding="utf-8-sig").fillna("")
    agt = pd.read_csv(args.anggota, dtype=str, encoding="utf-8-sig").fillna("")
    kand = pd.read_csv(args.kandidat, dtype=str, encoding="utf-8-sig").fillna("")
    kol_target = {"Peristiwa_Risiko": "Risk_Event_Konsep", "Sumber_Risiko": "Risk_Source_Konsep", "Dampak_Risiko": "Risk_Impact_Konsep"}[args.target]
    teks = agt.merge(kand[["Candidate_ID", "Kalimat", "Final_Doc_ID"]], on="Candidate_ID", how="left")
    teks_ri = teks.groupby("Risk_Instance_ID")["Kalimat"].apply(lambda s: " ".join(list(dict.fromkeys(x for x in s if x))[:30]))
    grup_ri = teks.groupby("Risk_Instance_ID")["Final_Doc_ID"].agg(lambda s: sorted(x for x in s if x)[0] if any(s) else "")
    rows, dibuang = [], []
    for _, r in o1.iterrows():
        kon = parse_konsep(r[kol_target])
        labels = sorted({leluhur_level(o, c, args.level) for c in kon if c in o.kelas})
        if len(labels) != 1:
            dibuang.append({"Risk_Instance_ID": r["Risk_Instance_ID"], "Alasan": "tanpa label" if not labels else f"multi-label {labels}"})
            continue
        fitur = {}
        for att, col in (("SR", "Risk_Source_Konsep"), ("DR", "Risk_Impact_Konsep"), ("PR", "Risk_Event_Konsep"), ("AK", "Aktor_Konsep")):
            if col == kol_target:
                continue                                  # keep the label out of the features (prevents label leakage)
            for c in parse_konsep(r[col]):
                if c in o.kelas:
                    fitur[f"f_{att}_{leluhur_level(o, c, 3)}"] = 1
        for ct in re.findall(r"(Resident_Claim|Agency_Claim|CSO_Claim|Document_Statement|Reported_By_Media|Judicial_Statement)", r["Claims_Provenance"]):
            fitur[f"f_CLAIM_{ct}"] = 1
        for st in parse_konsep(r["Source_Types"]):
            fitur[f"f_SRCTYPE_{st}"] = 1
        fitur["f_konflik_klaim"] = int(r["Conflicting_Claims"] == "Ya")
        rows.append({"Risk_Instance_ID": r["Risk_Instance_ID"], "Group_ID": grup_ri.get(r["Risk_Instance_ID"], r["Evidence_Utama"]) or r["Evidence_Utama"],
                     "Teks": teks_ri.get(r["Risk_Instance_ID"], r["Kalimat_Representatif"]),
                     "Class_Label": labels[0], "Class_Label_Nama": o.label(labels[0]), **fitur})
    ds = pd.DataFrame(rows).fillna(0)
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    ds.to_csv(out / "knowledge_based_dataset.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(dibuang).to_csv(out / "dataset_dibuang.csv", index=False, encoding="utf-8-sig")
    print(f"Knowledge-based dataset: {len(ds)} risk instances, {sum(c.startswith('f_') for c in ds.columns)} semantic features")
    print(f"Target = {args.target}, label level = {args.level}")
    if len(ds):
        print("Class distribution:\n" + ds["Class_Label"].value_counts().to_string())
    if dibuang:
        print(f"[INFO] {len(dibuang)} risk instances were not included in the dataset (see dataset_dibuang.csv)")
    print(f"Saved: {out / 'knowledge_based_dataset.csv'}")


def main():
    ap = argparse.ArgumentParser(description="Ontology, knowledge graph, competency questions and dataset (Sections 2.7, 3.4)")
    ap.add_argument("--ontologi", default=str(BASE / "config" / "ontologi_risiko.yaml"))
    ap.add_argument("--o1", default=str(O1_DEFAULT))
    ap.add_argument("--output", default=str(OUT_DEFAULT))
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("ekspor-owl")
    c = sub.add_parser("cq")
    c.add_argument("--maks", type=int, default=20, help="maximum number of answer rows shown per competency question")
    d = sub.add_parser("dataset")
    d.add_argument("--target", default="Peristiwa_Risiko", choices=["Peristiwa_Risiko", "Sumber_Risiko", "Dampak_Risiko"])
    d.add_argument("--level", type=int, default=3, help="ontology level used as the class label (root = 1)")
    d.add_argument("--anggota", default=str(ANGGOTA_DEFAULT))
    d.add_argument("--kandidat", default=str(KANDIDAT_DEFAULT))
    args = ap.parse_args()
    {"ekspor-owl": cmd_ekspor, "cq": cmd_cq, "dataset": cmd_dataset}[args.cmd](args)


if __name__ == "__main__":
    main()
