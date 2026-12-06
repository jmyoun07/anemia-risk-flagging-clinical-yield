import sys, numpy as np, pandas as pd
from sklearn.metrics import roc_auc_score
S = sys.argv[1]
THR = {"A": (0.0797, 0.1948), "B": (0.0785, 0.1901)}
rows = []
for tier, sample in [("A", "tier_a_full"), ("B", "paired_ab")]:
    full = pd.read_csv(S + f"/repo/data/{sample}.csv.gz", low_memory=False)
    for cname, split, f in [("KN21-23", "temporal", "KNHANES_2023"), ("NHANES", "external", "NHANES_ANES")]:
        pr = pd.read_pickle(S + f"/data/pred_{tier}_{f}.pkl")
        D = full[full.split == split].merge(pr[["pid", "p"]], on="pid")
        if "egfr" not in D:
            sex = D.sex.to_numpy(); scr = D.creatinine; k = np.where(sex == 2, .7, .9); a = np.where(sex == 2, -.241, -.302)
            D["egfr"] = (142 * np.minimum(scr / k, 1) ** a * np.maximum(scr / k, 1) ** -1.2 * .9938 ** D.age * np.where(sex == 2, 1.012, 1)).where(scr > 0)
        an = D.anemia == 1; ms = an & (D.hb < 11); lo, hi = THR[tier]; fl = D.p >= lo; hg = D.p >= hi
        chronic = (D.hypertension_history == 1) | (D.diabetes_history == 1) | (D.dyslipidemia_history == 1) | (D.kidney_history == 1)
        groups = {"All": pd.Series(True, index=D.index), "Chronic disease (HTN/DM/dyslipidemia/CKD dx)": chronic,
                  "No chronic disease": ~chronic, "Diabetes": D.diabetes_history == 1, "Age >=65": D.age >= 65,
                  "Men + postmenopausal women": (D.sex == 1) | (D.menopause == 1), "Premenopausal women": (D.sex == 2) & (D.menopause == 0),
                  "eGFR <60": D.egfr < 60}
        for gname, g in groups.items():
            g = g.fillna(False).astype(bool); y = an[g]; n = g.sum()
            r = dict(tier=tier, cohort=cname, group=gname, n=int(n), prev=100 * y.mean(), modsev_prev=100 * ms[g].mean(),
                     auroc=roc_auc_score(y, D.p[g]) if 0 < y.sum() < n else np.nan, flagged=100 * fl[g].mean(),
                     sens=100 * (fl & an)[g].sum() / max(y.sum(), 1), sens_ms=100 * (fl & ms)[g].sum() / max(ms[g].sum(), 1),
                     ppv=100 * (fl & an)[g].sum() / max(fl[g].sum(), 1), npv=100 * (~fl & ~an)[g].sum() / max((~fl)[g].sum(), 1),
                     high_share=100 * hg[g].mean(), high_ppv=100 * (hg & an)[g].sum() / max(hg[g].sum(), 1),
                     high_ppv_ms=100 * (hg & ms)[g].sum() / max(hg[g].sum(), 1),
                     tests_per_ms_all=n / max(ms[g].sum(), 1), tests_per_ms_flag=fl[g].sum() / max((fl & ms)[g].sum(), 1),
                     tests_per_ms_high=hg[g].sum() / max((hg & ms)[g].sum(), 1))
            rows.append(r)
R = pd.DataFrame(rows).round(1); R["auroc"] = pd.DataFrame(rows)["auroc"].round(3)
pd.set_option("display.width", 300); pd.set_option("display.max_columns", 30)
print(R.to_string(index=False)); R.to_pickle(S + "/data/explore.pkl")
