"""
Scoring of the practitioner task-based evaluation (Sections 2.8 and 3.5, Table 6).

Reads the completed participant worksheets (one Word file per participant and session,
named Pxx_SesiN_SkenarioX_<TampilanGraf|DokumenBiasa>.docx; not redistributed because
they hold the participants' positions) and writes
  practitioner_task_scores.csv     task scores per participant and session
  practitioner_questionnaire.csv   PU1-PU4 and EU1-EU2 (1-5), from the second session
  practitioner_profile.csv         participant profile, without positions
  practitioner_open_answers_ID.csv answers to the three short open questions

Scoring (answer key fixed before the first session; researcher_protocol_and_answer_key_ID.docx):
  Task 1 (claim holders, 3 key items), Task 2 (supporting segments, 3 key items) and
  Task 3 (items requiring verification, 4 key items) are scored as the share of key items
  that the participant's answers contain, by the keyword rules in score().
  Manual correction, after reading the answers: P01, Scenario B, Tasks 1 and 2 = 2/3.
  recognised_repeated_quotation: Task 3 notes that two reports repeat one quotation.
  found_70_80_claim (Scenario B only): Task 1 lists the "70-80% agreed" claim.

Usage
  python score_practitioner_tasks.py --worksheets <folder> --out <folder>
"""
import argparse
import glob
import os
import re
import zipfile
from xml.etree import ElementTree as ET

import pandas as pd

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
INCLUDED = ['P01', 'P02', 'P03', 'P04', 'P05', 'P08', 'P09', 'P10']  # P06, P07: consent not completed
SCENARIO = {'A': 'A (RI-KL-00116)', 'B': 'B (RI-KL-00242)'}
CONDITION = {'TampilanGraf': 'graph view', 'DokumenBiasa': 'documents'}
MANUAL = {('P01', 'B'): {'t1': 2 / 3, 't2': 2 / 3}}


def tables(path):
    root = ET.fromstring(zipfile.ZipFile(path).read('word/document.xml'))
    return [[[' '.join(''.join(t.text or '' for t in p.iter(W + 't')) for p in tc.iter(W + 'p')).strip()
              for tc in tr.findall(W + 'tc')] for tr in tb.iter(W + 'tr')] for tb in root.iter(W + 'tbl')]


def read_worksheet(path):
    P, S, Sk, Kond = re.search(r'(P\d\d)_Sesi(\d)_Skenario(\w)_(\w+?)\.docx', path).groups()
    T = tables(path)
    kv = {r[0]: r[1] for t in T for r in t if len(r) == 2}
    pick = lambda head, n=None: [t for t in T if t and t[0][:len(head)] == head and (n is None or len(t[0]) == n)][-1]
    filled = lambda t: [r[1:] for r in t[1:] if any(x.strip() for x in r[1:])]
    q = [t for t in T if t and t[0][:1] == ['Kode']]
    ps = [t for t in T if t and t[0][:2] == ['No', 'Pertanyaan']]
    return dict(P=P, sesi=int(S), skenario=Sk, kondisi=Kond, kv=kv,
                t1=filled(pick(['No', 'Pembuat klaim (pihak)'])),
                t2=filled(pick(['No', 'Klaim (nomor dari Tugas 1)'])),
                t3=filled(pick(['No', 'Klaim / informasi'], 4)),
                kues={r[0]: r[2] for r in q[0][1:]} if q else {},
                singkat=[r[2] for r in ps[0][1:]] if ps else [])


def low(xs):
    return ' '.join(' '.join(x).lower() for x in xs)


def has(s, *ws):
    return any(w in s for w in ws)


def score(r):
    t1, t2, t3 = low(r['t1']), low(r['t2']), low(r['t3'])
    if r['skenario'] == 'A':
        k1 = [has(t1, 'penggugat', 'dalil'), has(t1, 'hifdzil', 'kuasa hukum'),
              has(t1, 'media') or ('0681' in t2 and has(t2, 'hifdzil', 'kuasa hukum'))]
        k2 = [has(t2, 's0011') or ('0845' in t2 and has(t2, 'dalil')),
              has(t2, '0845-s0013') or ('0845' in t2 and has(t2, 'hifdzil', 'kuasa hukum')), has(t2, '0681')]
        k3 = [has(t3, 'salinan putusan', 'putusan pn', 'naskah putusan', 'putusan resmi', 'putusan pengadilan',
                  'putusan kasasi', 'berkas gugatan'),
              has(t3, 'sama', 'mengulang', 'serupa', 'independen', 'ulang'),
              has(t3, 'pokok gugatan', 'tuntutan', 'pokok perkara'),
              has(t3, ' pk', 'peninjauan kembali', 'rencana pk')]
        repeated = k3[1]
    else:
        k1 = [has(t1, 'jarot'), ('4089' in t2 and has(t2, 'jarot')) or has(t1, 'dikutip ulang'),
              has(t1, 'opini') and has(t1, 'pengadilan')]
        k2 = ['4062' in t2, '4089' in t2 and (has(t2, 's0018') or has(t2, 'jarot')),
              '2316' in t2 and has(t2, 's0014', 'opini')]
        k3 = [has(t3, 'setuju'), has(t3, 'menolak', '307'),
              has(t3, 'memotori', 'provokator', 'penyebab kericuhan', 'pihak yang disebut'),
              has(t3, 'sama', 'mengulang', 'dua berita')]
        repeated = k3[3]
    out = dict(t1=sum(k1) / 3, t2=sum(k2) / 3, t3=sum(k3) / 4, n=len(r['t1']), rep=int(repeated),
               f70=int(has(t1, '70')) if r['skenario'] == 'B' else None)
    out.update(MANUAL.get((r['P'], r['skenario']), {}))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--worksheets', required=True)
    ap.add_argument('--out', required=True)
    a = ap.parse_args()
    files = sorted(glob.glob(os.path.join(a.worksheets, '*P[01][0-9]_Sesi*.docx')),
                   key=lambda f: re.search(r'P\d\d_Sesi\d', f).group())
    recs = [read_worksheet(f) for f in files]
    recs = [r for r in recs if r['P'] in INCLUDED]
    scores, quest, prof, opn = [], [], [], []
    for r in recs:
        s = score(r)
        scores.append(dict(participant=r['P'], session=r['sesi'], scenario=SCENARIO[r['skenario']],
                           condition=CONDITION[r['kondisi']], task1_accuracy=round(s['t1'], 3),
                           task2_completeness=round(s['t2'], 3), task3_accuracy=round(s['t3'], 3),
                           claims_listed=s['n'], recognised_repeated_quotation=s['rep'], found_70_80_claim=s['f70']))
        if r['sesi'] == 1:
            kv = r['kv']
            get = lambda key: next((v for k, v in kv.items() if key in k), None)
            prof.append(dict(participant=r['P'], agency=get('Instansi'),
                             experience_in_land_acquisition=(get('Lama pengalaman') or '').replace('–', '-'),
                             cases_handled=get('Pernah menangani'),
                             used_land_information_system=get('sistem informasi'),
                             involved_in_bener_dam=get('Bendungan Bener'),
                             consent=get('bersedia')))
        if r['sesi'] == 2:
            quest.append(dict(participant=r['P'], **{k: int(v) for k, v in r['kues'].items()}))
            opn.append(dict(participant=r['P'], Q1_where_helpful=r['singkat'][0],
                            Q2_missing_information=r['singkat'][1], Q3_use_in_work=r['singkat'][2]))
    os.makedirs(a.out, exist_ok=True)
    pd.DataFrame(scores).sort_values(['participant', 'session']).to_csv(
        os.path.join(a.out, 'practitioner_task_scores.csv'), index=False)
    for name, rows in (('practitioner_questionnaire.csv', quest), ('practitioner_profile.csv', prof),
                       ('practitioner_open_answers_ID.csv', opn)):
        pd.DataFrame(rows).sort_values('participant').to_csv(os.path.join(a.out, name), index=False)
    print(f'{len(recs)} worksheets of {len(prof)} participants scored')


if __name__ == '__main__':
    main()
