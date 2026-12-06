import sys, glob, numpy as np, pandas as pd
from sklearn.metrics import roc_auc_score
from sklearn.linear_model import LogisticRegression
S=sys.argv[1]; rng=np.random.default_rng(7)
def sl(y,p):
    l=np.log(p/(1-p)); return LogisticRegression(C=1e9).fit(l[:,None],y).coef_[0,0]
for f in sorted(glob.glob(S+"/data/pred_*_KNHANES_2024.pkl")):
    D=pd.read_pickle(f); y=D.anemia.to_numpy(); p=D.p.to_numpy(); n=len(y); r=[]
    for _ in range(2000):
        i=rng.integers(0,n,n); r.append([roc_auc_score(y[i],p[i]), y[i].mean()/p[i].mean(), sl(y[i],p[i])])
    q=np.percentile(r,[2.5,97.5],axis=0)
    print(f.split("pred_")[1], f"AUROC {roc_auc_score(y,p):.3f} ({q[0,0]:.3f}-{q[1,0]:.3f}) O/E {y.mean()/p.mean():.2f} ({q[0,1]:.2f}-{q[1,1]:.2f}) slope {sl(y,p):.2f} ({q[0,2]:.2f}-{q[1,2]:.2f})")
