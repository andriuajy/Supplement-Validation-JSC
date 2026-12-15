"""
Build the final knowledge graph (v4) and the knowledge-based dataset (190 rows)
from the outputs of the pipeline (tahap5_6_ontologi_rkg.py) and the claim
attribution and conflict verification of Sections 2.6 and 3.3.

What changes from the pipeline outputs
  Knowledge graph (rkg_risiko.owl -> risk_knowledge_graph_v4.owl), per risk instance:
    rk:claims_provenance   claim provenance under the revised attribution rules
                           (claim_attribution_rules_v2.py), with the actor groups
                           written as claim types (GOV -> Agency_Claim, ...)
    rk:conflicting_claims  verified conflict status ('Ya' for the 30 confirmed instances)
    rk:klaim_tandingan     for the 30 confirmed instances only: the first attributed
                           sentence of each non-media actor group, in candidate order,
                           cut at 200 characters and joined with ' || '; when the revised
                           rules attribute no such sentence, the text of the initial rules
    rk:jenis_sumber        source categories of the supporting documents (new property)
    rk:validated_by        researcher codes (P1; P1; P2)
  Dataset (knowledge_based_dataset.csv -> knowledge_based_dataset_190.csv):
    f_CLAIM_*              one indicator per actor group of the revised attribution
                           (MEDIA, RES, GOV, CSO, JUD, LEG), replacing the claim-type indicators
    f_konflik_klaim        verified conflict status

Inputs
  --owl        pipeline output tahap5_6/rkg_risiko.owl
  --dataset    pipeline output tahap5_6/knowledge_based_dataset.csv
  --instances  02_extraction_screening/screened_risk_instances_191.csv
  --claims     02_extraction_screening/candidate_claim_attribution.csv
  (files under 02_extraction_screening/ are available from the corresponding author on request)
Outputs
  --out-owl, --out-dataset

Usage
  python build_kg_v4_and_dataset.py --owl rkg_risiko.owl --dataset knowledge_based_dataset.csv \
      --instances screened_risk_instances_191.csv --claims candidate_claim_attribution.csv \
      --out-owl risk_knowledge_graph_v4.owl --out-dataset knowledge_based_dataset_190.csv
"""
import argparse
import re

import pandas as pd
import rdflib
from rdflib.namespace import OWL, RDF, RDFS, XSD

RK = rdflib.Namespace('http://example.org/risiko-pengadaan-tanah#')
GROUP_TO_CLAIM = {'MEDIA': 'Reported_By_Media', 'JUD': 'Judicial_Statement', 'CSO': 'CSO_Claim',
                  'GOV': 'Agency_Claim', 'RES': 'Resident_Claim', 'LEG': 'Legislator_Claim'}
GROUPS = ['MEDIA', 'RES', 'GOV', 'CSO', 'JUD', 'LEG']


def as_claim_types(text):
    """'GOV(2);MEDIA(1)' -> 'Agency_Claim(2);Reported_By_Media(1)'."""
    return re.sub(r'\b(MEDIA|JUD|CSO|GOV|RES|LEG)\(', lambda m: GROUP_TO_CLAIM[m.group(1)] + '(', text)


def competing_claims(ri, claims, fallback):
    g = claims[(claims.Risk_Instance_ID == ri) & (claims.Kelompok_Aktor_v2 != 'MEDIA')]
    g = g.drop_duplicates('Kelompok_Aktor_v2')
    text = ' || '.join(f'[{GROUP_TO_CLAIM[k]}:{p}] {str(t)[:200]}'
                       for k, p, t in g[['Kelompok_Aktor_v2', 'Pembicara_v2', 'Kalimat']].itertuples(index=False))
    return text if text else fallback


def build_graph(owl_in, inst, claims):
    g = rdflib.Graph()
    g.parse(owl_in)
    g.add((RK.jenis_sumber, RDF.type, OWL.DatatypeProperty))
    g.add((RK.jenis_sumber, RDFS.range, XSD.string))
    for r in inst.itertuples(index=False):
        s = RK[r.Risk_Instance_ID]
        for p in (RK.claims_provenance, RK.conflicting_claims, RK.klaim_tandingan, RK.jenis_sumber, RK.validated_by):
            g.remove((s, p, None))
        g.add((s, RK.claims_provenance, rdflib.Literal(as_claim_types(r.Claims_Provenance_v2))))
        g.add((s, RK.conflicting_claims, rdflib.Literal(r.Conflicting_Claims_Verified)))
        g.add((s, RK.jenis_sumber, rdflib.Literal(r.Jenis_Sumber)))
        g.add((s, RK.validated_by, rdflib.Literal(r.Screened_By)))
        if r.Conflicting_Claims_Verified == 'Ya':
            g.add((s, RK.klaim_tandingan,
                   rdflib.Literal(competing_claims(r.Risk_Instance_ID, claims, r.Klaim_Tandingan_Rule_v1))))
    return g


def build_dataset(ds_in, inst, claims):
    d = pd.read_csv(ds_in)
    groups = claims.groupby('Risk_Instance_ID').Kelompok_Aktor_v2.apply(set)
    verified = set(inst.loc[inst.Conflicting_Claims_Verified == 'Ya', 'Risk_Instance_ID'])
    d = d.drop(columns=[c for c in d.columns if c.startswith('f_CLAIM_')])
    d['f_konflik_klaim'] = d.Risk_Instance_ID.isin(verified).astype(int)
    for k in GROUPS:
        d['f_CLAIM_' + k] = d.Risk_Instance_ID.map(lambda ri: int(k in groups.get(ri, set())))
    for c in [c for c in d.columns if c.startswith('f_')]:
        d[c] = pd.to_numeric(d[c]).astype(int)
    return d


def main():
    ap = argparse.ArgumentParser()
    for a in ('--owl', '--dataset', '--instances', '--claims', '--out-owl', '--out-dataset'):
        ap.add_argument(a, required=True)
    a = ap.parse_args()
    inst = pd.read_csv(a.instances)
    claims = pd.read_csv(a.claims)
    g = build_graph(a.owl, inst, claims)
    g.serialize(a.out_owl, format='xml')
    d = build_dataset(a.dataset, inst, claims)
    d.to_csv(a.out_dataset, index=False)
    print('triples:', len(g), '| conflicting instances:',
          len(set(g.subjects(RK.conflicting_claims, rdflib.Literal('Ya')))), '| dataset rows:', len(d))


if __name__ == '__main__':
    main()
