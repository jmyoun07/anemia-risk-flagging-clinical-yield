import sys, numpy as np, pandas as pd
from statsmodels.stats.proportion import proportion_confint as pc
S = sys.argv[1]
def w(k, n):
    lo, hi = pc(k, n, method="wilson"); return f"{100*k/n:.1f} ({100*lo:.1f}-{100*hi:.1f}) [{k}/{n}]"
THR = {"A": (0.0797, 0.1948), "B": (0.0785, 0.1901)}
rng = np.random.default_rng(11)
for tier, sample in [("B", "paired_ab"), ("A", "tier_a_full")]:
    full = pd.read_csv(S + f"/repo/data/{sample}.csv.gz", low_memory=False)
    for cname, split, f in [("KN21-23", "temporal", "KNHANES_2023"), ("NHANES", "external", "NHANES_ANES")]:
        D = full[full.split == split].merge(pd.read_pickle(S + f"/data/pred_{tier}_{f}.pkl")[["pid", "p"]], on="pid")
        an = D.anemia == 1; ms = an & (D.hb < 11); lo, hi = THR[tier]; fl = D.p >= lo; hg = D.p >= hi
        chronic = (D.hypertension_history == 1) | (D.diabetes_history == 1) | (D.dyslipidemia_history == 1) | (D.kidney_history == 1)
        for gname, g in [("All", pd.Series(True, index=D.index)), ("Chronic", chronic), ("Diabetes", D.diabetes_history == 1),
                         ("Men+postmeno", (D.sex == 1) | (D.menopause == 1)), ("Age>=65", D.age >= 65)]:
            g = g.fillna(False).astype(bool)
            # tests per mod/sev case: bootstrap ratio CI for high-risk group and test-all
            idx = np.where(g)[0]; m = ms.to_numpy(); h = hg.to_numpy(); fv = fl.to_numpy()
            res = []
            for _ in range(1000):
                i = rng.choice(idx, len(idx)); res.append([len(i) / max(m[i].sum(), 1), h[i].sum() / max((h & m)[i].sum(), 1)])
            q = np.percentile(res, [2.5, 97.5], axis=0)
            print(tier, cname, gname, "| sens ms", w(int((fl & ms)[g].sum()), int(ms[g].sum())), "| sens all", w(int((fl & an)[g].sum()), int(an[g].sum())),
                  "| flagged %.1f" % (100 * fl[g].mean()), "| high PPV ms", w(int((hg & ms)[g].sum()), int(hg[g].sum())),
                  "| tests/ms all %.1f (%.1f-%.1f) high %.1f (%.1f-%.1f)" % (len(idx) / m[idx].sum(), q[0, 0], q[1, 0], h[idx].sum() / (h & m)[idx].sum(), q[0, 1], q[1, 1]))
