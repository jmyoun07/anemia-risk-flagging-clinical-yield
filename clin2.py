"""Clinical yield with the original frozen development imputation models (regenerated) and published coefficients.
Cohorts: KNHANES 2021-2023 (temporal), KNHANES 2024 (additional temporal), NHANES (external)."""
import sys, os, importlib.util
import numpy as np, pandas as pd, joblib, pyreadstat, openpyxl
from sklearn.metrics import roc_auc_score
from sklearn.linear_model import LogisticRegression
from statsmodels.stats.proportion import proportion_confint
S, KN, XL = sys.argv[1], sys.argv[2], sys.argv[3]
os.chdir(S + "/repo"); sys.path.insert(0, S + "/repo")
import pipeline as pl, mice_engine as me
spec = importlib.util.spec_from_file_location("prep", S + "/repo/01_preprocess.py")
prep = importlib.util.module_from_spec(spec); spec.loader.exec_module(prep)

# ---------------------------------------------------------------- KNHANES 2024 + extra variables
def load(y, cols):
    path = f"{KN}/hn{y:02d}_all.sas7bdat"
    _, meta = pyreadstat.read_sas7bdat(path, metadataonly=True)
    lower = {c.lower(): c for c in meta.column_names}
    use = [lower[c.lower()] for c in cols if c.lower() in lower]
    d, _ = pyreadstat.read_sas7bdat(path, usecols=use)
    d.columns = [next(c for c in cols if c.lower() == col.lower()) for col in d.columns]
    for c in cols:
        if c not in d: d[c] = np.nan
    return d
d24 = load(24, prep.KN_COLS)
h = prep.harmonize_knhanes(d24)
bh, bm = prep.num(d24["BP16_11"], (88, 99)), prep.num(d24["BP16_12"], (88, 99))
wh, wm = prep.num(d24["BP16_13"], (88, 99)), prep.num(d24["BP16_14"], (88, 99))
h["sleep"] = (((wh * 60 + wm) - (bh * 60 + bm)) % 1440) / 60
h["mec_examined"] = True; h["ridexprg"] = np.nan
h = h[(h.age >= 19) & h.hb.notna() & h.sex.notna() & ~h.pregnant_positive.astype(bool)].copy()
h = prep.applicability(h)
h["egfr"] = prep.ckd_epi_2021(h["creatinine"], h["age"], h["sex"])
h = prep.outcome(h)
h["split"] = "kn2024"
sa, _ = prep.missing_share(h, prep.TIER_A); sb, _ = prep.missing_share(h, prep.TIER_A + prep.TIER_B_ADD)
kn24_a = h[sa <= 0.5].copy()
kn24_b = kn24_a[kn24_a.fasting_eligible.astype(bool) & (sb[sa <= 0.5] <= 0.5)].copy()
print("KNHANES 2024 TierA", len(kn24_a), int(kn24_a.anemia.sum()), "TierB", len(kn24_b), int(kn24_b.anemia.sum()), flush=True)

extra = []
for y in range(21, 25):
    e = load(y, ["id", "BH1", "M_2_yr"]); e["pid"] = "KN" + e["id"].astype(str); extra.append(e[["pid", "BH1", "M_2_yr"]])
extra = pd.concat(extra).drop_duplicates("pid").set_index("pid")
nh = pd.read_pickle(S + "/data/nh_cohort.pkl"); nh["pid"] = "NH" + nh["SEQN"].astype(int).astype(str)
nh = nh.set_index("pid")[["ferritin", "anemia_tx", "routine_place"]]

# ---------------------------------------------------------------- scoring with published coefficients
wb = openpyxl.load_workbook(XL, data_only=True)
def coefs(tier):
    rows = list(wb[f"Tier {tier} coefficients"].iter_rows(values_only=True))[1:]
    coef = pd.DataFrame([r[2:12] for r in rows], index=[r[0] for r in rows]); coef.columns = range(10)
    knots = {(r[0] - 1, r[1]): r[3:7] for r in list(wb[f"Tier {tier} knots"].iter_rows(values_only=True))[1:]}
    return coef, knots
def rcs(x, t, i):
    t1, t2, t3, t4 = t; ti = t[i - 1]; p = lambda u: np.maximum(u, 0) ** 3
    return (p(x - ti) - p(x - t3) * (t4 - ti) / (t4 - t3) + p(x - t4) * (t3 - ti) / (t4 - t3)) / (t4 - t1) ** 2
def score(X, coef, knots, m):
    z = np.full(len(X), coef.loc["Intercept", m])
    for term, b in coef[m].items():
        if term == "Intercept": continue
        if " (linear)" in term: z += b * X[term.split(" (")[0]].to_numpy()
        elif "(spline term" in term:
            v = term.split(" (")[0]; z += b * rcs(X[v].to_numpy(), knots[(m, v)], int(term[-2]))
        else:
            v, lev = term.split(" = "); z += b * (X[v].to_numpy() == int(lev.split(":")[0]))
    return np.clip(1 / (1 + np.exp(-z)), 1e-7, 1 - 1e-7)
def predict(arm, mice, frame, tier):
    x, appl = arm.matrix(frame)
    xs = mice.transform(x, me.pid_keys(frame["pid"]), appl)
    coef, knots = coefs(tier); P = []
    for m, xm in enumerate(xs):
        X = pd.DataFrame(xm, columns=arm.features)
        X["sex_menopause"] = np.where(X["sex"] == 1, 2, np.where(X["menopause"] == 1, 1, 0))
        P.append(score(X, coef, knots, m))
    return np.mean(P, axis=0)

THR = {"A": (0.0797, 0.1948), "B": (0.0785, 0.1901)}
RECAL = {"A": (-0.506, 0.655), "B": (-0.396, 0.715)}
def wil(k, n):
    if n == 0: return "NA"
    lo, hi = proportion_confint(k, n, method="wilson"); return f"{100*k/n:.1f} ({100*lo:.1f}-{100*hi:.1f})"
def slope(y, p):
    l = np.log(p / (1 - p)); return LogisticRegression(C=1e9).fit(l[:, None], y).coef_[0, 0]

perf, det, strat, cats, boots = [], [], [], [], []
rng = np.random.default_rng(2026)
for arm_name, tier, sample in [("full_a", "A", "tier_a_full"), ("paired_b", "B", "paired_ab")]:
    arm = pl.Arm(arm_name)
    mice = joblib.load(arm.run / "final_mice" / "mice.joblib")
    full = pd.read_csv(pl.DATA / f"{sample}.csv.gz", low_memory=False)
    cohorts = {"KNHANES 2021-2023": full[full.split == "temporal"].reset_index(drop=True),
               "KNHANES 2024": (kn24_a if tier == "A" else kn24_b).reset_index(drop=True),
               "NHANES": full[full.split == "external"].reset_index(drop=True)}
    for cname, D in cohorts.items():
        D = D.copy(); D["p"] = predict(arm, mice, D, tier)
        D[["pid","anemia","p","sex","age"]].to_pickle(S + f"/data/pred_{tier}_{cname[:7]}_{cname[-4:]}.pkl")
        if "egfr" not in D: D["egfr"] = prep.ckd_epi_2021(D["creatinine"], D["age"], D["sex"])
        y = D.anemia.to_numpy()
        a, b = RECAL[tier]; lp = np.log(D.p / (1 - D.p)); D["p_recal"] = 1 / (1 + np.exp(-(a + b * lp)))
        lo, hi = THR[tier]
        f = D.p >= lo
        perf.append(dict(tier=tier, cohort=cname, n=len(D), cases=int(y.sum()), auroc=round(roc_auc_score(y, D.p), 3),
                         oe=round(y.mean() / D.p.mean(), 2), slope=round(slope(y, D.p.to_numpy()), 2),
                         flagged=round(100 * f.mean(), 1), sens=round(100 * f[y == 1].mean(), 1)))
        print(perf[-1], flush=True)
        an = D.anemia == 1
        D["modsev"] = an & (D.hb < 11); D["severe"] = an & (D.hb < 8); D["mild"] = an & (D.hb >= 11)
        D["micro"] = an & (D.mcv < 80); D["ckd_an"] = an & (D.egfr < 60)
        if cname.startswith("KNHANES"):
            E = extra.reindex(D.pid)
            D["noscreen"] = an & (E.BH1.to_numpy() == 2); D["screen"] = an & (E.BH1.to_numpy() == 1)
            D["unmet"] = an & (E.M_2_yr.to_numpy() == 1)
        else:
            E = nh.reindex(D.pid)
            fer = E.ferritin.to_numpy(); fa = (D.sex == 2) & D.age.between(20, 49) & ~np.isnan(fer)
            D["fer_avail"] = fa; D["ida15"] = an & fa & (fer < 15); D["ida30"] = an & fa & (fer < 30)
            D["untreated"] = an & (E.anemia_tx.to_numpy() != 1)
            D["care"] = an & np.isin(E.routine_place.to_numpy(), [1, 3]); D["nocare"] = an & (E.routine_place.to_numpy() == 2)
        targets = [("All anemia", an), ("Mild anemia", D.mild), ("Moderate or severe anemia", D.modsev),
                   ("Severe anemia", D.severe), ("Microcytic anemia", D.micro), ("Anemia with eGFR <60", D.ckd_an)]
        if cname.startswith("KNHANES"):
            targets += [("Anemia, health screening in past 2 y", D.screen), ("Anemia, no health screening in past 2 y", D.noscreen),
                        ("Anemia, unmet medical need", D.unmet)]
        else:
            targets += [("IDA ferritin <15", D.ida15), ("IDA ferritin <30", D.ida30), ("Anemia without treatment", D.untreated),
                        ("Anemia, usual source of care", D.care), ("Anemia, no usual source of care", D.nocare)]
        versions = [("frozen", "p")] + ([("recalibrated", "p_recal")] if cname == "NHANES" else [])
        for ver, col in versions:
            fl = (D[col] >= lo).to_numpy(); hg = (D[col] >= hi).to_numpy()
            for tname, mask in targets:
                mk = np.asarray(mask, bool); n = int(mk.sum())
                det.append(dict(tier=tier, cohort=cname, version=ver, target=tname, n_cases=n,
                                flagged=wil(int((mk & fl).sum()), n), high=wil(int((mk & hg).sum()), n)))
            N = len(D); ms = D.modsev.to_numpy(); yy = an.to_numpy()
            r1 = (((D.sex == 2) & (D.age < 50)) | (D.age >= 65)).to_numpy(); r2 = ((D.sex == 2) | (D.age >= 65)).to_numpy()
            def srow(name, t):
                strat.append(dict(tier=tier, cohort=cname, version=ver, strategy=name, tested=1000 * t.sum() / N,
                                  detected=1000 * (t & yy).sum() / N, missed=1000 * (yy & ~t).sum() / N,
                                  missed_modsev=1000 * (ms & ~t).sum() / N, sens=100 * (t & yy).sum() / yy.sum(),
                                  sens_modsev=100 * (t & ms).sum() / max(ms.sum(), 1), tests_per_case=t.sum() / max((t & yy).sum(), 1)))
            if ver == "frozen":
                srow("Test all", np.ones(N, bool)); srow("Women 20-49 + >=65", r1); srow("All women + >=65", r2)
            srow("Intermediate or high", fl); srow("High only", hg)
            for comp, r in [("Women 20-49 + >=65", r1), ("All women + >=65", r2)]:
                pt = np.array([r.sum() - fl.sum(), (fl & yy).sum() - (r & yy).sum(), (fl & ms).sum() - (r & ms).sum()]) * 1000 / N
                res = []
                for _ in range(1000):
                    i = rng.integers(0, N, N)
                    res.append(np.array([r[i].sum() - fl[i].sum(), (fl[i] & yy[i]).sum() - (r[i] & yy[i]).sum(),
                                         (fl[i] & ms[i]).sum() - (r[i] & ms[i]).sum()]) * 1000 / N)
                q = np.percentile(res, [2.5, 97.5], axis=0)
                boots.append(dict(tier=tier, cohort=cname, version=ver, comparator=comp,
                                  tests_saved=f"{pt[0]:.1f} ({q[0,0]:.1f} to {q[1,0]:.1f})",
                                  extra_detected=f"{pt[1]:.1f} ({q[0,1]:.1f} to {q[1,1]:.1f})",
                                  extra_modsev=f"{pt[2]:.1f} ({q[0,2]:.1f} to {q[1,2]:.1f})"))
            cat = np.where(hg, "High", np.where(fl, "Intermediate", "Low"))
            for c in ["Low", "Intermediate", "High"]:
                g = D[cat == c]
                row = dict(tier=tier, cohort=cname, version=ver, category=c, share=round(100 * len(g) / N, 1),
                           anemia=wil(int(g.anemia.sum()), len(g)), modsev=wil(int(g.modsev.sum()), len(g)),
                           cases_share=round(100 * g.anemia.sum() / an.sum(), 1), modsev_share=round(100 * g.modsev.sum() / max(D.modsev.sum(), 1), 1))
                if cname == "NHANES":
                    gf = g[g.fer_avail]; row["ida15_women20_49"] = wil(int(gf.ida15.sum()), len(gf))
                cats.append(row)
out = S + "/data/clinical_results_v2.xlsx"
with pd.ExcelWriter(out) as w:
    for nm, t in [("performance", perf), ("detection", det), ("strategies", strat), ("strategy_differences", boots), ("categories", cats)]:
        pd.DataFrame(t).round(1).to_excel(w, sheet_name=nm, index=False)
pd.set_option("display.width", 250); pd.set_option("display.max_columns", 20); pd.set_option("display.max_colwidth", 45)
for t in [det, pd.DataFrame(strat).round(1).to_dict("records"), boots, cats]:
    print(pd.DataFrame(t).to_string(index=False))
