"""Shared-origin (origin family) analysis for the screened risk instances.

Two supporting documents of an instance are linked when
  (a) a claim sentence of >= 10 words is identical after normalisation,
  (b) they reproduce the same direct quotation of >= 8 words, or
  (c) their texts overlap with Jaccard >= THRESHOLD on word 5-grams, after removing
      outlet templates (5-grams in >= 3 documents of the same outlet) and phrases in
      >= 100 documents; same-outlet pairs below 0.50 also need headline Jaccard >= 0.50.
Linked documents are merged transitively (union-find); each family is one origin.

Usage:
  python shared_origin.py --segments seg.pkl --meta docmeta.csv --pkg <Data_Package dir>
         [--threshold 0.3] --out shared_origin_by_instance.csv
segments: Segment_ID, Doc_ID, Text_Raw for case-evidence segments (qualified corpus)
meta:     Doc_ID, outlet, Judul_Berita
pkg:      folder holding 02_extraction_screening/ (screened instances and cluster members;
          available from the corresponding author on request)
"""
import argparse
import hashlib
import re
from collections import defaultdict

import numpy as np
import pandas as pd
import scipy.sparse as sp


def norm(s):
    return re.sub(r"[^0-9a-z]+", " ", str(s).lower()).split()


QRX = re.compile(r'["“”„‟«»]([^"“”„‟«»]{20,})["“”„‟«»]')


def quotes(s):
    return {" ".join(norm(q)) for q in QRX.findall(str(s)) if len(norm(q)) >= 8}


def h(x):
    return int.from_bytes(hashlib.blake2b(x.encode(), digest_size=8).digest(), "little")


class UF:
    """Union-find over document IDs; f() returns the family root, u() merges two families."""

    def __init__(self, xs):
        self.p = {x: x for x in xs}

    def f(self, x):
        while self.p[x] != x:
            self.p[x] = self.p[self.p[x]]
            x = self.p[x]
        return x

    def u(self, a, b):
        self.p[self.f(a)] = self.f(b)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--segments", required=True)
    ap.add_argument("--meta", required=True)
    ap.add_argument("--pkg", required=True)
    ap.add_argument("--threshold", type=float, default=0.3)
    ap.add_argument("--out", default="shared_origin_by_instance.csv")
    a = ap.parse_args()
    D = a.pkg.rstrip("/") + "/02_extraction_screening/"
    mem = pd.read_csv(D + "event_cluster_members.csv")
    cand = pd.read_csv(D + "candidate_claim_attribution.csv", usecols=["Candidate_ID", "Kalimat"])
    inst = pd.read_csv(D + "screened_risk_instances_191.csv")
    m = mem.merge(cand, on="Candidate_ID", how="left")
    m["nk"] = m.Kalimat.map(lambda s: " ".join(norm(s)))
    m["q"] = m.Kalimat.map(quotes)
    docs = set(m.Evidence_ID)

    seg = pd.read_pickle(a.segments) if a.segments.endswith(".pkl") else pd.read_csv(a.segments)
    seg = seg[seg.Doc_ID.isin(docs)]
    txt = seg.sort_values("Segment_ID").groupby("Doc_ID").Text_Raw.apply(lambda s: " ".join(s.fillna("").astype(str)))
    ids = list(txt.index)
    pos = {d: i for i, d in enumerate(ids)}
    # hashed word 5-grams of each document
    sh = [np.unique(np.array([h(" ".join(w[i:i + 5])) for i in range(max(1, len(w) - 4))], dtype=np.uint64))
          for w in (norm(t) for t in txt.values)]
    meta = pd.read_csv(a.meta).drop_duplicates("Doc_ID").set_index("Doc_ID")
    out = meta.outlet.reindex(ids).fillna("NA").values
    tt = meta.Judul_Berita.reindex(ids).fillna("").map(lambda s: set(norm(s)))

    # drop outlet templates (5-grams in >= 3 documents of the same outlet) and phrases in >= 100 documents
    allh = np.concatenate(sh)
    u, inv = np.unique(allh, return_inverse=True)
    rows = np.repeat(np.arange(len(ids)), [len(x) for x in sh])
    tmpl = pd.DataFrame({"o": out[rows], "s": inv}).groupby(["o", "s"]).size()
    bp = set(tmpl[tmpl >= 3].index)
    keep = np.array([(o, s) not in bp for o, s in zip(out[rows], inv)])
    keep &= np.bincount(inv, minlength=len(u))[inv] < 100
    A = sp.csr_matrix((np.ones(keep.sum(), np.float32), (rows[keep], inv[keep])), shape=(len(ids), len(u)))
    # pairwise Jaccard on the remaining 5-grams
    n = np.asarray(A.sum(1)).ravel()
    I = (A @ A.T).toarray()
    J = I / np.maximum(n[:, None] + n[None, :] - I, 1)
    np.fill_diagonal(J, 0)

    def linked(i, j, th):
        """Rule (c); a same-outlet pair below 0.50 also needs headline Jaccard >= 0.50."""
        if J[i, j] < th:
            return False
        if out[i] == out[j] and J[i, j] < 0.5:
            return len(tt.iloc[i] & tt.iloc[j]) / max(1, len(tt.iloc[i] | tt.iloc[j])) >= 0.5
        return True

    res = []
    for r in inst.itertuples():
        rows_ = m[m.Klaster_ID.isin(r.Klaster_Asal.split(";"))]
        dset = sorted(set(rows_.Evidence_ID))
        uf = UF(dset)
        # rules (a) identical claim sentence of >= 10 words and (b) shared quotation of >= 8 words
        for key in ["nk", "q"]:
            invx = defaultdict(set)
            for d, v in zip(rows_.Evidence_ID, rows_[key]):
                for s in ([v] if key == "nk" else v):
                    if key == "nk" and len(s.split()) < 10:
                        continue
                    invx[s].add(d)
            for ds in invx.values():
                ds = sorted(ds)
                for x in ds[1:]:
                    uf.u(x, ds[0])
        # rule (c) text overlap
        ii = [pos[d] for d in dset if d in pos]
        for x in range(len(ii)):
            for y in range(x + 1, len(ii)):
                if linked(ii[x], ii[y], a.threshold):
                    uf.u(ids[ii[x]], ids[ii[y]])
        fam = pd.Series({d: uf.f(d) for d in dset})
        vc = fam.value_counts()
        cat = rows_.drop_duplicates("Evidence_ID").set_index("Evidence_ID").Kategori_Sumber
        famcats = cat.groupby(fam.reindex(cat.index).values).apply(lambda s: len(set(s)))
        res.append(dict(Risk_Instance_ID=r.Risk_Instance_ID, Supporting_Documents=len(fam),
                        Independent_Origins=fam.nunique(),
                        Documents_In_Shared_Families=int((fam.map(vc) > 1).sum()),
                        Largest_Family=int(vc.max()), Source_Categories=cat.nunique(),
                        Category_List=";".join(sorted(cat.unique())),
                        Family_Spans_Categories=int((famcats > 1).any())))
    pd.DataFrame(res).to_csv(a.out, index=False)
    print("written", a.out)


if __name__ == "__main__":
    main()
