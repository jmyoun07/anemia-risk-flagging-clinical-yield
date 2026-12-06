import sys, os, time
S = sys.argv[1]; os.chdir(S + "/repo"); sys.path.insert(0, S + "/repo")
import numpy as np
import pipeline as pl
for name in ["full_a", "paired_b"]:
    t = time.time()
    arm = pl.Arm(name)
    idx = np.arange(len(arm.dev))
    pl.build_cache(arm, arm.run / "final_mice", idx, {"dev": idx}, pl.seed_for(arm.name, "final", "mice"),
                   int(sys.argv[2]), keep_mice=True)
    print(name, "done", round((time.time() - t) / 60, 1), "min", flush=True)
