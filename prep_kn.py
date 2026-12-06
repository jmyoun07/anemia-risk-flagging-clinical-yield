import sys, importlib.util
from pathlib import Path
import numpy as np, pyreadstat
S, KN = sys.argv[1], Path(sys.argv[2])
sys.path.insert(0, S + "/repo")
spec = importlib.util.spec_from_file_location("prep", S + "/repo/01_preprocess.py")
prep = importlib.util.module_from_spec(spec); spec.loader.exec_module(prep)
def load(y):
    path = KN / f"hn{y:02d}_all.sas7bdat"
    _, meta = pyreadstat.read_sas7bdat(path, metadataonly=True)
    lower = {c.lower(): c for c in meta.column_names}
    use = [lower[c.lower()] for c in prep.KN_COLS if c.lower() in lower]
    d, _ = pyreadstat.read_sas7bdat(path, usecols=use)
    d.columns = [next(c for c in prep.KN_COLS if c.lower() == col.lower()) for col in d.columns]
    for c in prep.KN_COLS:
        if c not in d: d[c] = np.nan
    return d, path
prep.load_knhanes_year = load
prep.ROOT = Path(KN.resolve().anchor)  # manifest paths are stored relative to the drive root
prep.main()
