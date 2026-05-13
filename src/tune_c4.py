"""Quick tune script for Connect-4 only — much faster iteration than demo.py."""
import warnings; warnings.filterwarnings("ignore")
import time
import numpy as np
from sklearn.datasets import fetch_openml
from sklearn.ensemble import AdaBoostClassifier, GradientBoostingClassifier
from sklearn.model_selection import cross_val_score, StratifiedKFold
from sklearn.preprocessing import OrdinalEncoder, LabelEncoder
from sklearn.tree import DecisionTreeClassifier

from reweighted_boosting import ReweightedAdaBoost, ReweightedGBDT

CV = StratifiedKFold(n_splits=3, shuffle=True, random_state=42)  # 3-fold for speed

print("Loading Connect-4...", flush=True)
data = fetch_openml(data_id=40668, as_frame=True)
df = data.frame
target_col = data.target.name if hasattr(data.target, "name") else "class"
X_df = df.drop(columns=[target_col])
X = OrdinalEncoder().fit_transform(X_df).astype(np.float32)
y = LabelEncoder().fit_transform(df[target_col].astype(str))
print(f"  shape={X.shape}, classes={len(np.unique(y))}\n", flush=True)


def eval_(name, model):
    t = time.perf_counter()
    s = cross_val_score(model, X, y, cv=CV, scoring="accuracy", n_jobs=1)
    dt = (time.perf_counter() - t) / CV.get_n_splits()
    print(f"  {name:<55s}  {s.mean():.4f} ± {s.std():.4f}   ({dt:.1f}s/fit)",
          flush=True)
    return s.mean()


print("==== Baselines ====", flush=True)
eval_("SAMME (AdaBoost)",
      AdaBoostClassifier(
          estimator=DecisionTreeClassifier(max_depth=3),
          n_estimators=50, random_state=0))
eval_("GBDT",
      GradientBoostingClassifier(
          n_estimators=50, max_depth=3, learning_rate=0.1, random_state=0))

print("\n==== Reweighted-GBDT — hparam sweep ====", flush=True)
# After the fix: trees pre-scaled by lr, α init=1. Now we expect Reweighted
# GBDT at small SGD lr to stay near baseline; with larger lr it might move
# alphas usefully.
for n_iter, gd_lr, g1, g2 in [
    (50,   0.001, 0.01, 0.01),    # very gentle — should be ≈ baseline
    (100,  0.005, 0.01, 0.01),
    (200,  0.01,  0.01, 0.01),
    (200,  0.01,  0.1,  0.1),
    (200,  0.02,  0.01, 0.01),
    (500,  0.01,  0.01, 0.01),
]:
    eval_(f"OPT-GBDT  n_iter={n_iter:<3d} gd_lr={gd_lr:<5g} g1={g1:<4g} g2={g2:<4g}",
          ReweightedGBDT(
              n_estimators=50, max_depth=3, learning_rate=0.1,
              n_iter=n_iter, lr=gd_lr, batch_size=512,
              gamma1=g1, gamma2=g2, random_state=0))

print("\n==== Reweighted-AdaBoost — hparam sweep ====", flush=True)
for n_iter, gd_lr, g1, g2 in [
    (50,   0.001, 0.01, 0.01),
    (200,  0.002, 0.1,  0.1),    # original demo setting
    (200,  0.001, 0.01, 0.01),
    (200,  0.005, 0.01, 0.01),
    (500,  0.002, 0.01, 0.01),
]:
    eval_(f"OPT-Ada  n_iter={n_iter:<3d} gd_lr={gd_lr:<5g} g1={g1:<4g} g2={g2:<4g}",
          ReweightedAdaBoost(
              n_estimators=50, max_depth=3,
              n_iter=n_iter, lr=gd_lr, batch_size=512,
              gamma1=g1, gamma2=g2, random_state=0))
