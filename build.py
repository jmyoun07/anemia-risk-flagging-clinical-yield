import sys, importlib.util, numpy as np, pandas as pd
S = sys.argv[1]
spec = importlib.util.spec_from_file_location("prep", S + "/repo/01_preprocess.py")
prep = importlib.util.module_from_spec(spec); spec.loader.exec_module(prep)
cuts, n, _ = prep.us_income_cuts(); prep.US_INCOME_CUTS = cuts; print("cuts", cuts)
files = []
parts = []
for s in prep.NH_CYCLES:
    h = prep.harmonize_nhanes(s, files)
    demo, _ = prep.xpt(f"DEMO_{s}")
    seqn = demo.index.to_numpy()
    h["SEQN"] = seqn
    ex = pd.DataFrame(index=demo.index)
    for name in ["MCQ", "FERTIN", "HUQ", "HIQ"]:
        try:
            t, _ = prep.xpt(f"{name}_{s}")
            if s == "G": print(name, [c for c in t.columns][:40])
            if s == "L": print(name, "L", [c for c in t.columns][:40])
            ex = ex.join(t.add_prefix(name + ":"), how="left")
        except FileNotFoundError:
            pass
    def g(c): return ex[c].to_numpy() if c in ex else np.full(len(ex), np.nan)
    h["anemia_tx"] = g("MCQ:MCQ053")
    h["ferritin"] = g("FERTIN:LBXFER")
    h["routine_place"] = g("HUQ:HUQ030")
    h["visits"] = g("HUQ:HUQ051") if "HUQ:HUQ051" in ex else g("HUQ:HUQ055")
    h["insured"] = g("HIQ:HIQ011")
    parts.append(h)
nh = pd.concat(parts, ignore_index=True)
df = nh[(nh.age >= 20) & nh.mec_examined & nh.hb.notna() & nh.sex.notna() & ~nh.pregnant_positive.astype(bool)]
df = df[(df.sex == 1) | (df.age >= 45) | (df.ridexprg == 2)].copy()
df = prep.applicability(df)
df["egfr"] = prep.ckd_epi_2021(df["creatinine"], df["age"], df["sex"])
df = prep.outcome(df)
sa, _ = prep.missing_share(df, prep.TIER_A); sb, _ = prep.missing_share(df, prep.TIER_A + prep.TIER_B_ADD)
df["tierA"] = sa <= 0.5
df["tierB"] = df.tierA & df.fasting_eligible.astype(bool) & (sb <= 0.5)
a = df[df.tierA]; b = df[df.tierB]
print("TierA", len(a), int(a.anemia.sum()), " TierB", len(b), int(b.anemia.sum()))
print(a.groupby("period").agg(n=("anemia", "size"), an=("anemia", "sum")))
df.to_pickle(S + "/data/nh_cohort.pkl")
