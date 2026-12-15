"""Reproduce the validation figures reported in the manuscript from the files in this supplement.

Usage:  python reproduce_validation.py            (run from this folder)
Needs:  Python 3.8+, pandas, numpy, scipy
"""
import json
import random
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.stats import spearmanr

HERE = Path(__file__).resolve().parent


def wilson(k, n, z=1.96):
    p = k / n
    d = 1 + z * z / n
    c = (p + z * z / (2 * n)) / d
    h = z * ((p * (1 - p) / n + z * z / (4 * n * n)) ** 0.5) / d
    return c - h, c + h


def cohen_kappa(a, b):
    a, b = list(a), list(b)
    cats = sorted(set(a) | set(b))
    n = len(a)
    po = sum(x == y for x, y in zip(a, b)) / n
    pe = sum((a.count(c) / n) * (b.count(c) / n) for c in cats)
    return (po - pe) / (1 - pe), po


def section(title):
    print("\n" + title)
    print("-" * len(title))


# 1. Screening agreement (Section 3.2, Tables 3-4)
section("1. Screening of the 225 multi-document clusters")
cl = pd.read_csv(HERE / "01_screening/screened_clusters_225.csv")
sc = pd.read_csv(HERE / "01_screening/screener_scores_K1_K5.csv")
print("Consensus decisions:", cl["consensus_decision"].value_counts().to_dict())
print(pd.crosstab(cl["rule_based_suggestion"], cl["consensus_decision"], margins=True))
p1 = sc[sc.screener == "P1"].set_index("cluster_id")
p2 = sc[sc.screener == "P2"].set_index("cluster_id")
both = p2.index
k, po = cohen_kappa(p1.loc[both, "derived_decision"], p2.loc[both, "derived_decision"])
print(f"Derived decision, {len(both)} jointly assessed clusters: agreement {po:.1%}, Cohen's kappa = {k:.3f}")
for col in [c for c in sc.columns if c.startswith("K")]:
    k, po = cohen_kappa(p1.loc[both, col] >= 3, p2.loc[both, col] >= 3)
    print(f"  {col} (score >= 3): agreement {po:.1%}, kappa = {k:.3f}")
k2 = sc.groupby("cluster_id")["K2_source_support"].mean()
m = cl.set_index("cluster_id").join(k2)
print(f"Mean K2 vs number of documents: Spearman rho = {spearmanr(m.K2_source_support, m.n_documents).correlation:.2f}")
print(f"Mean K2 vs number of source categories: Spearman rho = "
      f"{spearmanr(m.K2_source_support, m.n_source_categories).correlation:.2f}  (n = {len(m)} clusters)")

# 2. Precision, recall and keyword baseline (Section 3.2)
section("2. Sentence-level precision, recall and keyword baseline")
rs = pd.read_csv(HERE / "02_recall_and_baseline/recall_sample_200_labels.csv")
st = json.loads((HERE / "02_recall_and_baseline/strata_sizes.json").read_text())
N, Nk = st["stratum_sizes_sentences"], st["sentences_matching_domain_keywords_per_stratum"]
lab = {s: g["label_reports_risk_event"].tolist() for s, g in rs.groupby("stratum")}
for s in ["C", "U1", "U2", "U3"]:
    print(f"  {s}: {sum(lab[s])} of {len(lab[s])} sentences report a risk event (stratum size {N[s]:,})")
kc, nc = sum(lab["C"]), len(lab["C"])
lo, hi = wilson(kc, nc)
print(f"Precision of candidate sentences: {kc}/{nc} = {kc / nc:.1%} (95% Wilson CI {lo:.1%}-{hi:.1%})")


def recall(p):
    tp = N["C"] * p["C"]
    return tp / (tp + sum(N[s] * p[s] for s in ["U1", "U2", "U3"]))


p = {s: sum(v) / len(v) for s, v in lab.items()}
rnd = random.Random(st["random_seed"])
sim = sorted(recall({s: rnd.betavariate(sum(v) + 0.5, len(v) - sum(v) + 0.5) for s, v in lab.items()})
             for _ in range(20000))
print(f"Stratum-weighted recall: {recall(p):.1%} (95% interval {sim[500]:.1%}-{sim[19499]:.1%}; "
      f"Jeffreys posterior, Monte Carlo, 20,000 draws, seed {st['random_seed']})")

# keyword baseline: a sentence is flagged when it matches the domain-keyword pattern
ev_tot = sum(N[s] * p[s] for s in N)
pk = {s: (g.loc[g.domain_keyword_match == 1, "label_reports_risk_event"].mean()
          if (g.domain_keyword_match == 1).any() else 0.0) for s, g in rs.groupby("stratum")}
ev_k = sum(Nk[s] * pk[s] for s in N)
rng = np.random.default_rng(st["random_seed"])
tot, evk = np.zeros(20000), np.zeros(20000)
for s in N:  # Jeffreys posterior per stratum x keyword-match cell
    for dm in (1, 0):
        g = rs[(rs.stratum == s) & (rs.domain_keyword_match == dm)]
        n, k = len(g), int(g.label_reports_risk_event.sum())
        nc = Nk[s] if dm else N[s] - Nk[s]
        if nc == 0 or n == 0:
            continue
        draw = rng.beta(k + 0.5, n - k + 0.5, 20000)
        tot += nc * draw
        if dm:
            evk += nc * draw
plo, phi = np.percentile(evk / sum(Nk.values()), [2.5, 97.5])
rlo, rhi = np.percentile(evk / tot, [2.5, 97.5])
print(f"Keyword baseline: {sum(Nk.values()):,} sentences flagged; precision {ev_k / sum(Nk.values()):.1%} "
      f"(95% interval {plo:.1%}-{phi:.1%}); recall {ev_k / ev_tot:.1%} (95% interval {rlo:.1%}-{rhi:.1%})")

# 3. Shared origin (Sections 2.6, 3.2)
section("3. Shared-origin reports among supporting documents (threshold 0.30)")
so = pd.read_csv(HERE / "03_shared_origin/shared_origin_by_instance.csv")
shared = so.documents_in_shared_families > 0
print(f"Instances with shared-origin reports: {shared.sum()} of {len(so)} ({shared.mean():.1%})")
print(f"Mean share of documents in shared families: {(so.documents_in_shared_families / so.supporting_documents).mean():.1%}")
print(f"Median supporting documents {so.supporting_documents.median():.0f}; median independent origins "
      f"{so.independent_origins.median():.0f}")
print(f"Instances whose documents all share one origin: {(so.independent_origins == 1).sum()}")
print(f"Families spanning source categories: {so.family_spans_categories.sum()}")

# 4. Claim attribution and conflicts (Sections 2.6, 3.3)
section("4. Claim attribution and conflicting claims")
att = pd.read_csv(HERE / "04_claims_and_conflicts/attribution_sample_100.csv")
print(f"Attribution sample: {(att.attribution_correct == 'Yes').sum()} of {len(att)} correct")
print(att.groupby("actor_group_assigned")["attribution_correct"].apply(lambda x: f"{(x == 'Yes').sum()}/{len(x)}").to_dict())
cf = pd.read_csv(HERE / "04_claims_and_conflicts/conflict_status_191_instances.csv")
nv, npr = (cf.verified_conflicting_claims == "Yes").sum(), (cf.proposed_for_verification == "Yes").sum()
print(f"Proposed conflicts {npr}; verified {nv} ({nv / len(cf):.2%} of {len(cf)} instances)")

# 5. Practitioner evaluation (Section 3.5, Table 6)
section("5. Practitioner evaluation (eight participants)")
ts = pd.read_csv(HERE / "05_practitioner_evaluation/practitioner_task_scores.csv")
print(ts.groupby("condition")[["task1_accuracy", "task2_completeness", "task3_accuracy", "claims_listed",
                                "recognised_repeated_quotation"]].mean().round(3).to_string())
b = ts[ts.scenario.str.startswith("B")]
print("Scenario B, found the '70-80%' claim:", b.groupby("condition")["found_70_80_claim"].sum().to_dict(),
      "of", b.groupby("condition").size().to_dict())
q = pd.read_csv(HERE / "05_practitioner_evaluation/practitioner_questionnaire.csv")
pu, eu = q[["PU1", "PU2", "PU3", "PU4"]].mean(axis=1), q[["EU1", "EU2"]].mean(axis=1)
print(f"Perceived usefulness {pu.mean():.2f} (SD {pu.std():.2f}); ease of use {eu.mean():.2f} (SD {eu.std():.2f}); "
      f"PU3 {q.PU3.mean():.2f}; EU2 {q.EU2.mean():.2f}")
