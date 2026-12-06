"""Post hoc: performance and yield of the frozen models in clinically defined target groups.
Usage: python target_groups.py <scratchpad> <results_in.xlsx> <results_out.xlsx>"""
import sys, numpy as np, pandas as pd
from sklearn.metrics import roc_auc_score
from statsmodels.stats.proportion import proportion_confint as pc
S, IN, OUT = sys.argv[1:4]
THR = {"A": (0.0797, 0.1948), "B": (0.0785, 0.1901)}
rng = np.random.default_rng(11)
rows = []
for tier, sample in [("A", "tier_a_full"), ("B", "paired_ab")]:
    full = pd.read_csv(S + f"/repo/data/{sample}.csv.gz", low_memory=False)
    for cname, split, f in [("KNHANES 2021-2023", "temporal", "KNHANES_2023"), ("NHANES", "external", "NHANES_ANES")]:
        D = full[full.split == split].merge(pd.read_pickle(S + f"/data/pred_{tier}_{f}.pkl")[["pid", "p"]], on="pid")
        an = (D.anemia == 1).to_numpy(); ms = an & (D.hb < 11).to_numpy(); lo, hi = THR[tier]
        fl = (D.p >= lo).to_numpy(); hg = (D.p >= hi).to_numpy(); p = D.p.to_numpy()
        chronic = ((D.hypertension_history == 1) | (D.diabetes_history == 1) | (D.dyslipidemia_history == 1) | (D.kidney_history == 1))
        groups = [("All adults", pd.Series(True, index=D.index)),
                  ("Chronic disease follow-up", chronic),
                  ("Diabetes", D.diabetes_history == 1),
                  ("Aged >=65 y", D.age >= 65),
                  ("Men and postmenopausal women", (D.sex == 1) | (D.menopause == 1))]
        for gname, g in groups:
            g = g.fillna(False).astype(bool).to_numpy(); idx = np.where(g)[0]
            boot = []
            for _ in range(1000):
                i = rng.choice(idx, len(idx))
                boot.append([len(i) / max(ms[i].sum(), 1), hg[i].sum() / max((hg & ms)[i].sum(), 1),
                             fl[i].sum() / max((fl & ms)[i].sum(), 1)])
            q = np.percentile(boot, [2.5, 97.5], axis=0)
            k, n = int((fl & ms)[g].sum()), int(ms[g].sum()); l, u = pc(k, n, method="wilson")
            ka, na = int((fl & an)[g].sum()), int(an[g].sum()); la, ua = pc(ka, na, method="wilson")
            rows.append(dict(tier=tier, cohort=cname, group=gname, n=int(g.sum()), anemia_pct=100 * an[g].mean(),
                             modsev_n=n, modsev_pct=100 * ms[g].mean(), auroc=roc_auc_score(an[g], p[g]),
                             flagged_pct=100 * fl[g].mean(), high_pct=100 * hg[g].mean(),
                             sens_all=100 * ka / na, sens_all_lo=100 * la, sens_all_hi=100 * ua,
                             sens_ms=100 * k / n, sens_ms_lo=100 * l, sens_ms_hi=100 * u, ms_flag_k=k,
                             tpc_all=len(idx) / ms[idx].sum(), tpc_all_lo=q[0, 0], tpc_all_hi=q[1, 0],
                             tpc_high=hg[idx].sum() / (hg & ms)[idx].sum(), tpc_high_lo=q[0, 1], tpc_high_hi=q[1, 1],
                             tpc_flag=fl[idx].sum() / (fl & ms)[idx].sum(), tpc_flag_lo=q[0, 2], tpc_flag_hi=q[1, 2]))
T = pd.DataFrame(rows)
pd.set_option("display.width", 250); print(T.round(1).to_string())
sheets = pd.read_excel(IN, sheet_name=None)
with pd.ExcelWriter(OUT) as w:
    for k, v in sheets.items():
        v.to_excel(w, sheet_name=k, index=False)
    T.to_excel(w, sheet_name="target_groups", index=False)
print("saved", OUT)
