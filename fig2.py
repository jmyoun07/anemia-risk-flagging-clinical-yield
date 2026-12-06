import sys, os, inspect, importlib.util
from pathlib import Path
import numpy as np, pandas as pd, pyreadstat
S, KN = sys.argv[1], sys.argv[2]
os.chdir(S + "/repo"); sys.path.insert(0, S + "/repo")
spec = importlib.util.spec_from_file_location("prep", S + "/repo/01_preprocess.py")
prep = importlib.util.module_from_spec(spec); spec.loader.exec_module(prep)
# ---- 2024 flow with the same steps as 01_preprocess
path = f"{KN}/hn24_all.sas7bdat"
_, meta = pyreadstat.read_sas7bdat(path, metadataonly=True)
lower = {c.lower(): c for c in meta.column_names}
d, _ = pyreadstat.read_sas7bdat(path, usecols=[lower[c.lower()] for c in prep.KN_COLS if c.lower() in lower])
d.columns = [next(c for c in prep.KN_COLS if c.lower() == col.lower()) for col in d.columns]
for c in prep.KN_COLS:
    if c not in d: d[c] = np.nan
h = prep.harmonize_knhanes(d)
bh, bm = prep.num(d["BP16_11"], (88, 99)), prep.num(d["BP16_12"], (88, 99))
wh, wm = prep.num(d["BP16_13"], (88, 99)), prep.num(d["BP16_14"], (88, 99))
h["sleep"] = (((wh * 60 + wm) - (bh * 60 + bm)) % 1440) / 60
steps = []
def step(df, label, mask):
    steps.append((label, len(df), int(mask.sum()))); return df[mask]
x = step(h, "age>=19", h.age >= 19)
x = step(x, "health examination/MEC", pd.Series(True, index=x.index))
x = step(x, "valid Hb and sex", x.hb.notna() & x.sex.notna())
x = step(x, "pregnancy exclusion", ~x.pregnant_positive.astype(bool))
x = prep.applicability(x.copy()); x["egfr"] = prep.ckd_epi_2021(x["creatinine"], x["age"], x["sex"]); x = prep.outcome(x)
sa, _ = prep.missing_share(x, prep.TIER_A); sb, _ = prep.missing_share(x, prep.TIER_A + prep.TIER_B_ADD)
a = x[sa <= 0.5]; steps.append(("Tier A missing<=50%", len(x), len(a)))
fa = a.fasting_eligible.astype(bool); steps.append(("paired: fasting eligible", len(a), int(fa.sum())))
b = a[fa & (sb[sa <= 0.5] <= 0.5)]; steps.append(("paired: Tier B missing<=50%", int(fa.sum()), len(b)))
print(steps, len(a), int(a.anemia.sum()), len(b), int(b.anemia.sum()))
# ---- figure
import figures_v2 as fv
fv.OUT = Path(S) / "fig"; fv.OUT.mkdir(exist_ok=True)
orig = fv.mo2.flow_counts
fv.mo2.flow_counts = lambda: {**orig(), "kn2024": steps}
src = inspect.getsource(fv.figure2)
src = src.replace('("external", "NHANES 2011-2018 and 2021-2023 (external validation)")]',
                  '("external", "NHANES 2011-2018 and 2021-2023 (external validation)"),\n            ("kn2024", "KNHANES 2024 (additional temporal validation, post hoc)")]')
src = src.replace('    rows = [', '    events[("tier_a_full", "kn2024")] = EV_A\n    events[("paired_ab", "kn2024")] = EV_B\n    rows = [')
ns = vars(fv) | {"EV_A": (len(a), int(a.anemia.sum())), "EV_B": (len(b), int(b.anemia.sum()))}
exec(src, ns)
plt = fv.setup()
ns["figure2"](plt)
print("saved", fv.OUT / "figv2_2_flow.png")
