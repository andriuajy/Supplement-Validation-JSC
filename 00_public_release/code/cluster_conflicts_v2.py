"""
Conflicting-claim proposals at cluster level (Section 3.3: 158 of 517 clusters).

A cluster is proposed as containing conflicting claims when
  (a) any member candidate has a competing claim in its context
      (column Klaim_Tandingan_Konteks of the semantic tests; initial rules), or
  (b) its member candidates, attributed with the revised rules
      (02_extraction_screening/claim_attribution_rules_v2.py), hold claims from
      opposing sides: GOV or JUD on one side and RES or CSO on the other.

Inputs
  --tests      pipeline output tahap4/uji_semantik.csv (all 12,052 candidates with
               sentence, context and Klaim_Tandingan_Konteks; not redistributed)
  --members    02_extraction_screening/event_cluster_members.csv
  --rules      02_extraction_screening/claim_attribution_rules_v2.py
  --clusters   02_extraction_screening/event_clusters_517_summary.csv (updated in place
               with the column Usulan_Klaim_Bertentangan_v2)
  (files under 02_extraction_screening/ are available from the corresponding author on request)
"""
import argparse
import importlib.util
import sys

import pandas as pd


def load_rules(path):
    spec = importlib.util.spec_from_file_location('rules_v2', path)
    mod = importlib.util.module_from_spec(spec)
    argv, sys.argv = sys.argv, [path]
    spec.loader.exec_module(mod)
    sys.argv = argv
    return mod


def main():
    ap = argparse.ArgumentParser()
    for a in ('--tests', '--members', '--rules', '--clusters'):
        ap.add_argument(a, required=True)
    a = ap.parse_args()
    rules = load_rules(a.rules)
    tests = pd.read_csv(a.tests, low_memory=False)
    tests['Kelompok_Aktor_v2'] = tests.apply(rules.attribute, axis=1, result_type='expand')[0]
    m = pd.read_csv(a.members).merge(
        tests[['Candidate_ID', 'Kelompok_Aktor_v2', 'Klaim_Tandingan_Konteks']], on='Candidate_ID')

    def proposed(g):
        groups = set(g.Kelompok_Aktor_v2)
        opposing = bool(groups & {'GOV', 'JUD'} and groups & {'RES', 'CSO'})
        return 'Ya' if opposing or g.Klaim_Tandingan_Konteks.notna().any() else 'Tidak'

    flag = m.groupby('Klaster_ID').apply(proposed).rename('Usulan_Klaim_Bertentangan_v2')
    c = pd.read_csv(a.clusters)
    c = c.drop(columns=[x for x in c.columns if x == 'Usulan_Klaim_Bertentangan_v2'])
    col = c.columns.get_loc('Usulan_Klaim_Bertentangan_Aturan_Lama') + 1
    c.insert(col, 'Usulan_Klaim_Bertentangan_v2', c.Klaster_ID.map(flag).fillna('Tidak'))
    c.to_csv(a.clusters, index=False)
    n = (c.Usulan_Klaim_Bertentangan_v2 == 'Ya').sum()
    print(f'proposed: {n} of {len(c)} clusters ({n / len(c):.2%})')


if __name__ == '__main__':
    main()
