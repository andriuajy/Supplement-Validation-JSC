#!/usr/bin/env python3
"""
sim_ontologi.py
===============
Shared module: loads the ontology (config/ontologi_risiko.yaml) and computes the
ONTOLOGY-BASED SEMANTIC SIMILARITY OF CONCEPTS following Han (2021),
"Ontology-Based Risk Knowledge Construction for Integrated Pipeline Corridors",
Discrete Dynamics in Nature and Society, Article ID 6255430.

  Sim1 (semantic distance, Eq. 1):
      1                         if Dist(x,y) = 0
      2N / (Dist(x,y) + 2N)     if Dist(x,y) is finite
      0                         if x and y share no ancestor (Dist = infinity)
      Dist = shortest path length x->LCA plus y->LCA; N = depth of the LCA
      (N is read as the depth of the lowest common ancestor; this form is identical
       to Wu & Palmer: 2*depth(LCA) / (depth(x)+depth(y)) ).

  Sim2 (hierarchy, Eq. 2):
      1                                         if x = y
      (L(x)+L(y)) / (|L(x)-L(y)| + 2*L(z))       if x != y,  L(z) = deepest level of the ontology

  Sim3 (overlap, Eq. 3):
      |N(x) ∩ N(y)| / |N(x) ∪ N(y)|,  N(.) = set of nodes from the concept up to the root

  Combined similarity (Eq. 4):
      Sim = alpha*Sim1 + beta*Sim2 + gamma*Sim3,   alpha+beta+gamma = 1

Used in this study for the similarity between candidates when searching for cross-source
support and conflicts (semantic tests, Section 2.5).

Usage:
  python sim_ontologi.py info
  python sim_ontologi.py uji PR_Tolak_Ganti_Kerugian PR_Tolak_Pengukuran
  python sim_ontologi.py sensitivitas --kasus output/tahap4/o1_validated.csv
"""
import argparse
import re
import sys
from collections import defaultdict
from pathlib import Path

import yaml

BASE = Path(__file__).resolve().parent
DEFAULT_ONTO = BASE / "config" / "ontologi_risiko.yaml"

CABANG_UTAMA = ("Sumber_Risiko", "Peristiwa_Risiko", "Dampak_Risiko", "Respons_Mitigasi", "Aktor", "Regulasi")


class Ontologi:
    def __init__(self, path=DEFAULT_ONTO):
        self.path = Path(path)
        data = yaml.safe_load(self.path.read_text(encoding="utf-8"))
        self.meta = data.get("meta", {})
        self.kelas = {}
        for k in data["kelas"]:
            self.kelas[k["id"]] = {
                "label": k.get("label", k["id"]),
                "induk": k.get("induk"),
                "sinonim": k.get("sinonim", []) or [],
                "klaim": k.get("klaim"),
                "definisi": k.get("definisi", ""),
                "sumber_definisi": k.get("sumber_definisi", "") or k.get("sumber_literatur", ""),
            }
        for cid, k in self.kelas.items():
            if k["induk"] and k["induk"] not in self.kelas:
                raise ValueError(f"Class '{cid}' has parent '{k['induk']}', which is not defined")
        self.relasi = {r["id"]: r for r in data.get("relasi", [])}
        pd_ = data.get("penanda_domain", []) or []
        self.rx_domain = re.compile(r"(?<![\w])(" + "|".join(pd_) + r")(?![\w])", re.I) if pd_ else None
        sim = data.get("similarity", {})
        self.alpha = float(sim.get("alpha_jarak", 1 / 3))
        self.beta = float(sim.get("beta_hierarki", 1 / 3))
        self.gamma = float(sim.get("gamma_overlap", 1 / 3))
        self.bobot_atribut = sim.get("bobot_atribut", {}) or {}
        self._cache_path = {}
        self._cache_sim = {}
        self.level_max = max(self.level(c) for c in self.kelas)   # L(z)
        # synonym patterns -> (regex, concept), sorted by pattern length, longest first (longest match)
        pats = []
        for cid, k in self.kelas.items():
            for s in k["sinonim"]:
                pats.append((len(s), cid, re.compile(r"(?<![\w/])" + s + r"(?![\w])", re.I)))
        pats.sort(key=lambda t: -t[0])
        self._pola = [(cid, rx) for _n, cid, rx in pats]

    # ------------------------------------------------------------------ structure
    def jalur_ke_root(self, c):
        """[c, parent(c), ..., root], including the concept itself."""
        if c in self._cache_path:
            return self._cache_path[c]
        out, cur, seen = [], c, set()
        while cur is not None:
            if cur in seen:
                raise ValueError(f"Cycle in the hierarchy near '{cur}'")
            seen.add(cur)
            out.append(cur)
            cur = self.kelas[cur]["induk"]
        self._cache_path[c] = out
        return out

    def level(self, c):
        """Depth of a concept; root = 1."""
        return len(self.jalur_ke_root(c))

    def cabang(self, c):
        """Main branch (Sumber_Risiko / Peristiwa_Risiko / ...) that contains the concept, or None."""
        for n in self.jalur_ke_root(c):
            if n in CABANG_UTAMA:
                return n
        return None

    def adalah_turunan(self, c, induk):
        return induk in self.jalur_ke_root(c)

    def lca(self, x, y):
        px = self.jalur_ke_root(x)
        sy = set(self.jalur_ke_root(y))
        for n in px:
            if n in sy:
                return n
        return None

    def dist(self, x, y):
        a = self.lca(x, y)
        if a is None:
            return float("inf"), None
        return self.jalur_ke_root(x).index(a) + self.jalur_ke_root(y).index(a), a

    # ------------------------------------------------------------------ Han (2021), Eqs. 1-4
    def sim1_jarak(self, x, y):
        d, a = self.dist(x, y)
        if d == 0:
            return 1.0
        if d == float("inf"):
            return 0.0
        n = self.level(a)
        return (2 * n) / (d + 2 * n)

    def sim2_hierarki(self, x, y):
        if x == y:
            return 1.0
        lx, ly = self.level(x), self.level(y)
        return (lx + ly) / (abs(lx - ly) + 2 * self.level_max)

    def sim3_overlap(self, x, y):
        nx, ny = set(self.jalur_ke_root(x)), set(self.jalur_ke_root(y))
        return len(nx & ny) / len(nx | ny)

    def sim(self, x, y, alpha=None, beta=None, gamma=None):
        a = self.alpha if alpha is None else alpha
        b = self.beta if beta is None else beta
        g = self.gamma if gamma is None else gamma
        if abs(a + b + g - 1) > 1e-6:
            raise ValueError("alpha + beta + gamma must equal 1")
        if not x or not y or x not in self.kelas or y not in self.kelas:
            return 0.0
        kunci = (x, y, a, b, g)
        v = self._cache_sim.get(kunci)
        if v is None:
            v = a * self.sim1_jarak(x, y) + b * self.sim2_hierarki(x, y) + g * self.sim3_overlap(x, y)
            self._cache_sim[kunci] = v
        return v

    def sim_himpunan(self, xs, ys, **w):
        """Similarity of two concept sets (e.g. several actors): mean of the best matches in both directions."""
        xs = [x for x in xs if x in self.kelas]
        ys = [y for y in ys if y in self.kelas]
        if not xs or not ys:
            return None                       # attribute not available -> not counted
        f = sum(max(self.sim(x, y, **w) for y in ys) for x in xs) / len(xs)
        b = sum(max(self.sim(y, x, **w) for x in xs) for y in ys) / len(ys)
        return (f + b) / 2

    def sim_kasus(self, kasus_a, kasus_b, bobot=None, **w):
        """
        Similarity of two cases (risk instances). case = {attribute: [concept, ...]} with the attributes
        Sumber_Risiko, Peristiwa_Risiko, Dampak_Risiko and Aktor. An attribute that is empty in either
        case is not counted and the remaining weights are renormalised (it is not scored as 0).
        Returns (score, details_per_attribute).
        """
        bobot = bobot or self.bobot_atribut
        tot, wsum, rinci = 0.0, 0.0, {}
        for att, wt in bobot.items():
            s = self.sim_himpunan(kasus_a.get(att, []), kasus_b.get(att, []), **w)
            rinci[att] = None if s is None else round(s, 4)
            if s is not None:
                tot += wt * s
                wsum += wt
        return (tot / wsum if wsum else 0.0), rinci

    # ------------------------------------------------------------------ text matching
    def cari_konsep(self, teks, cabang=None):
        """
        Find mentions of concepts in a text through their synonyms (longest match, no overlaps).
        Returns [(concept, start, end, matched_text)] in order of position.
        """
        hasil, terpakai = [], []
        for cid, rx in self._pola:
            if cabang and not self.adalah_turunan(cid, cabang):
                continue
            for m in rx.finditer(teks):
                s, e = m.span()
                if any(not (e <= a or s >= b) for a, b in terpakai):
                    continue
                terpakai.append((s, e))
                hasil.append((cid, s, e, m.group(0)))
        return sorted(hasil, key=lambda t: t[1])

    def label(self, c):
        return self.kelas.get(c, {}).get("label", c)


def parse_konsep(sel):
    """CSV cell 'A;B;C' -> ['A', 'B', 'C']."""
    if sel is None:
        return []
    s = str(sel).strip()
    if not s or s.lower() in ("nan", "-", "none"):
        return []
    return [x.strip() for x in s.split(";") if x.strip()]


def kasus_dari_baris(row):
    return {
        "Sumber_Risiko": parse_konsep(row.get("Risk_Source_Konsep")),
        "Peristiwa_Risiko": parse_konsep(row.get("Risk_Event_Konsep")),
        "Dampak_Risiko": parse_konsep(row.get("Risk_Impact_Konsep")),
        "Aktor": parse_konsep(row.get("Aktor_Konsep")),
    }


# =============================================================================
# CLI
# =============================================================================
def cmd_info(o, _args):
    print(f"Ontology : {o.meta.get('nama')} v{o.meta.get('versi')}")
    print(f"Classes  : {len(o.kelas)} | deepest level L(z) = {o.level_max}")
    print(f"Weights  : alpha={o.alpha} beta={o.beta} gamma={o.gamma}")
    per = defaultdict(int)
    for c in o.kelas:
        per[o.cabang(c) or "(root)"] += 1
    for k, v in per.items():
        print(f"  {k:<18} {v} classes")
    print("Relations:", ", ".join(f"{r['id']}({r['domain']}->{r['range']})" for r in o.relasi.values()))


def cmd_uji(o, args):
    x, y = args.x, args.y
    for c in (x, y):
        if c not in o.kelas:
            sys.exit(f"Concept '{c}' is not in the ontology")
    d, a = o.dist(x, y)
    print(f"x = {x} (level {o.level(x)}) | y = {y} (level {o.level(y)})")
    print(f"LCA = {a} (level {o.level(a) if a else '-'}) | Dist = {d}")
    print(f"Sim1 distance  = {o.sim1_jarak(x, y):.4f}")
    print(f"Sim2 hierarchy = {o.sim2_hierarki(x, y):.4f}")
    print(f"Sim3 overlap   = {o.sim3_overlap(x, y):.4f}")
    print(f"Sim combined   = {o.sim(x, y):.4f}  (alpha={o.alpha}, beta={o.beta}, gamma={o.gamma})")


def cmd_sensitivitas(o, args):
    """Stability of top-k retrieval under different choices of alpha/beta/gamma (Han 2021 does not fix their values)."""
    import pandas as pd
    df = pd.read_csv(args.kasus, dtype=str).fillna("")
    idcol = "Risk_Instance_ID" if "Risk_Instance_ID" in df.columns else "Candidate_ID"
    kasus = {r[idcol]: kasus_dari_baris(r) for _, r in df.iterrows()}
    ids = list(kasus)
    if len(ids) < 3:
        sys.exit("At least 3 cases are needed for the sensitivity test")
    k = min(args.k, len(ids) - 1)
    grid = [(a / 10, b / 10, round(1 - a / 10 - b / 10, 1)) for a in range(1, 9) for b in range(1, 9) if a + b <= 9]

    def topk(w):
        out = {}
        for q in ids:
            sc = sorted(((o.sim_kasus(kasus[q], kasus[c], alpha=w[0], beta=w[1], gamma=w[2])[0], c)
                         for c in ids if c != q), reverse=True)
            out[q] = {c for _s, c in sc[:k]}
        return out
    base = topk((o.alpha, o.beta, o.gamma))
    rows = []
    for w in grid:
        t = topk(w)
        jac = sum(len(base[q] & t[q]) / len(base[q] | t[q]) for q in ids) / len(ids)
        rows.append({"alpha": w[0], "beta": w[1], "gamma": w[2], f"jaccard_top{k}_vs_default": round(jac, 3)})
    res = pd.DataFrame(rows).sort_values(f"jaccard_top{k}_vs_default")
    out = Path(args.output) / "sensitivitas_bobot.csv"
    out.parent.mkdir(parents=True, exist_ok=True)
    res.to_csv(out, index=False, encoding="utf-8-sig")
    print(res.head(10).to_string(index=False))
    print(f"\nMean Jaccard = {res.iloc[:, 3].mean():.3f} (closer to 1 = retrieval is less sensitive to the weights)")
    print("Saved:", out)


def main():
    ap = argparse.ArgumentParser(description="Ontology-based semantic similarity (Han, 2021)")
    ap.add_argument("--ontologi", default=str(DEFAULT_ONTO))
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("info")
    u = sub.add_parser("uji")
    u.add_argument("x")
    u.add_argument("y")
    s = sub.add_parser("sensitivitas")
    s.add_argument("--kasus", required=True, help="CSV with the columns Risk_Source_Konsep, Risk_Event_Konsep, ...")
    s.add_argument("--k", type=int, default=5)
    s.add_argument("--output", default=str(BASE / "output" / "analisis"))
    args = ap.parse_args()
    o = Ontologi(args.ontologi)
    {"info": cmd_info, "uji": cmd_uji, "sensitivitas": cmd_sensitivitas}[args.cmd](o, args)


if __name__ == "__main__":
    main()
