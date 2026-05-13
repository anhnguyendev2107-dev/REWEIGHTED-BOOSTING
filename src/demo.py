"""
Demo: Reweighted-Boosting vs. original boosting on benchmark datasets.

Compares on:
  - Breast Cancer Wisconsin (binary, 569 samples)        -- sklearn
  - Wine                     (3 classes, 178 samples)    -- sklearn
  - Digits                   (10 classes, 1797 samples)  -- sklearn
  - Connect-4                (3 classes, ~67K samples)   -- UCI via OpenML

Metrics: 5-fold stratified CV accuracy (mean ± std) and wall-clock time
per fold. The last section runs an ablation isolating L_pos and L_sum.
"""

import warnings
warnings.filterwarnings("ignore")

import os
import time
import numpy as np

RESULTS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "results")
os.makedirs(RESULTS_DIR, exist_ok=True)
from sklearn.datasets import (
    load_breast_cancer, load_wine, load_digits, fetch_openml,
)
from sklearn.ensemble import AdaBoostClassifier, GradientBoostingClassifier
from sklearn.model_selection import cross_val_score, StratifiedKFold
from sklearn.preprocessing import OrdinalEncoder
from sklearn.tree import DecisionTreeClassifier

from reweighted_boosting import ReweightedAdaBoost, ReweightedGBDT


# -------------------------------------------------------------------------
# Shared CV setup
# -------------------------------------------------------------------------
CV = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
RESULTS = []  # collected (dataset, model, acc, std, time_per_fit)


def evaluate(name, model, X, y, dataset=""):
    """5-fold CV accuracy + wall-clock time per fit."""
    start = time.perf_counter()
    scores = cross_val_score(model, X, y, cv=CV, scoring="accuracy", n_jobs=1)
    total = time.perf_counter() - start
    per_fit = total / CV.get_n_splits()
    print(f"  {name:<32s}  {scores.mean():.4f} ± {scores.std():.4f}"
          f"   ({per_fit:.2f}s/fit)")
    RESULTS.append((dataset, name, scores.mean(), scores.std(), per_fit))
    return scores.mean()


def section(title):
    print(f"\n{'='*70}")
    print(f"  {title}")
    print(f"{'='*70}")


# -------------------------------------------------------------------------
# Dataset 1: Breast Cancer (binary, 569 samples, 30 features)
# -------------------------------------------------------------------------
section("Breast Cancer — binary (569 samples, 30 features)")
X_bc, y_bc = load_breast_cancer(return_X_y=True)
DS = "BreastCancer"

evaluate(
    "SAMME (AdaBoost)",
    AdaBoostClassifier(
        estimator=DecisionTreeClassifier(max_depth=1),
        n_estimators=50, random_state=0,
    ),
    X_bc, y_bc, DS,
)
evaluate(
    "Reweighted-AdaBoost (ours)",
    ReweightedAdaBoost(
        n_estimators=50, max_depth=1,
        n_iter=300, lr=0.005, batch_size=128,
        gamma1=1.0, gamma2=0.1, random_state=0,
    ),
    X_bc, y_bc, DS,
)
evaluate(
    "GBDT",
    GradientBoostingClassifier(
        n_estimators=50, max_depth=3, learning_rate=0.1, random_state=0,
    ),
    X_bc, y_bc, DS,
)
evaluate(
    "Reweighted-GBDT (ours)",
    ReweightedGBDT(
        n_estimators=50, max_depth=3, learning_rate=0.1,
        n_iter=300, lr=0.002, batch_size=128,
        gamma1=1.0, gamma2=0.1, random_state=0,
    ),
    X_bc, y_bc, DS,
)


# -------------------------------------------------------------------------
# Dataset 2: Wine (3 classes, 178 samples, 13 features)
# -------------------------------------------------------------------------
section("Wine — 3 classes (178 samples, 13 features)")
X_w, y_w = load_wine(return_X_y=True)
DS = "Wine"

evaluate(
    "SAMME (AdaBoost)",
    AdaBoostClassifier(
        estimator=DecisionTreeClassifier(max_depth=1),
        n_estimators=50, random_state=0,
    ),
    X_w, y_w, DS,
)
evaluate(
    "Reweighted-AdaBoost (ours)",
    ReweightedAdaBoost(
        n_estimators=50, max_depth=1,
        n_iter=300, lr=0.005, batch_size=64,
        gamma1=1.0, gamma2=0.1, random_state=0,
    ),
    X_w, y_w, DS,
)
evaluate(
    "GBDT",
    GradientBoostingClassifier(
        n_estimators=50, max_depth=3, learning_rate=0.1, random_state=0,
    ),
    X_w, y_w, DS,
)
evaluate(
    "Reweighted-GBDT (ours)",
    ReweightedGBDT(
        n_estimators=50, max_depth=3, learning_rate=0.1,
        n_iter=300, lr=0.002, batch_size=64,
        gamma1=1.0, gamma2=0.1, random_state=0,
    ),
    X_w, y_w, DS,
)


# -------------------------------------------------------------------------
# Dataset 3: Digits (10 classes, 1797 samples, 64 features)
# -------------------------------------------------------------------------
section("Digits — 10 classes (1797 samples, 64 features)")
X_d, y_d = load_digits(return_X_y=True)
DS = "Digits"

evaluate(
    "SAMME (AdaBoost)",
    AdaBoostClassifier(
        estimator=DecisionTreeClassifier(max_depth=2),
        n_estimators=100, random_state=0,
    ),
    X_d, y_d, DS,
)
evaluate(
    "Reweighted-AdaBoost (ours)",
    ReweightedAdaBoost(
        n_estimators=100, max_depth=2,
        n_iter=200, lr=0.002, batch_size=256,
        gamma1=1.0, gamma2=0.05, random_state=0,
    ),
    X_d, y_d, DS,
)
evaluate(
    "GBDT",
    GradientBoostingClassifier(
        n_estimators=100, max_depth=3, learning_rate=0.1, random_state=0,
    ),
    X_d, y_d, DS,
)
evaluate(
    "Reweighted-GBDT (ours)",
    ReweightedGBDT(
        n_estimators=100, max_depth=3, learning_rate=0.1,
        n_iter=200, lr=0.001, batch_size=256,
        gamma1=1.0, gamma2=0.05, random_state=0,
    ),
    X_d, y_d, DS,
)


# -------------------------------------------------------------------------
# Dataset 4: Connect-4 (3 classes, ~67K samples, 42 features) — UCI via OpenML
# -------------------------------------------------------------------------
section("Connect-4 — 3 classes (~67K samples, 42 features) — UCI/OpenML")

try:
    from sklearn.preprocessing import LabelEncoder
    # data_id=40668 is the clean dense version on OpenML (avoid v1 sparse-ARFF
    # bug where the target column comes back as random floats).
    data = fetch_openml(data_id=40668, as_frame=True)
    df = data.frame
    target_col = data.target.name if hasattr(data.target, "name") else "class"
    X_df = df.drop(columns=[target_col])
    X_c4 = OrdinalEncoder().fit_transform(X_df).astype(np.float32)
    y_c4 = LabelEncoder().fit_transform(df[target_col].astype(str))
    print(f"  Loaded Connect-4: X={X_c4.shape}, classes={len(np.unique(y_c4))}")
    skip_c4 = False
except Exception as e:
    print(f"  Could not fetch Connect-4 ({e}) — skipping.")
    skip_c4 = True

if not skip_c4:
    DS = "Connect-4"
    evaluate(
        "SAMME (AdaBoost)",
        AdaBoostClassifier(
            estimator=DecisionTreeClassifier(max_depth=3),
            n_estimators=50, random_state=0,
        ),
        X_c4, y_c4, DS,
    )
    # γ₁=γ₂=0.01 (gentle regulariser) + small SGD lr — bigger γ on this dataset
    # actually hurts because L_pos overpowers cross-entropy.
    evaluate(
        "Reweighted-AdaBoost (ours)",
        ReweightedAdaBoost(
            n_estimators=50, max_depth=3,
            n_iter=200, lr=0.001, batch_size=512,
            gamma1=0.01, gamma2=0.01, random_state=0,
        ),
        X_c4, y_c4, DS,
    )
    evaluate(
        "GBDT",
        GradientBoostingClassifier(
            n_estimators=50, max_depth=3, learning_rate=0.1, random_state=0,
        ),
        X_c4, y_c4, DS,
    )
    evaluate(
        "Reweighted-GBDT (ours)",
        ReweightedGBDT(
            n_estimators=50, max_depth=3, learning_rate=0.1,
            n_iter=200, lr=0.01, batch_size=512,
            gamma1=0.01, gamma2=0.01, random_state=0,
        ),
        X_c4, y_c4, DS,
    )


# -------------------------------------------------------------------------
# Ablation: isolate L_pos and L_sum (on Digits)
# -------------------------------------------------------------------------
section("Ablation L_pos / L_sum — Digits (10 classes)")

ABLATION = [
    ("Full      (g1=1.0, g2=0.05)",  1.0, 0.05),
    ("No L_pos  (g1=0.0, g2=0.05)",  0.0, 0.05),
    ("No L_sum  (g1=1.0, g2=0.0 )",  1.0, 0.0),
    ("Neither   (g1=0.0, g2=0.0 )",  0.0, 0.0),
]

print("\n  ReweightedAdaBoost (SGD lr=0.01, n_iter=500):")
for name, g1, g2 in ABLATION:
    evaluate(
        name,
        ReweightedAdaBoost(
            n_estimators=100, max_depth=2,
            n_iter=500, lr=0.01, batch_size=256,
            gamma1=g1, gamma2=g2, random_state=0,
        ),
        X_d, y_d, f"Ablation-Ada/{name.split()[0]}",
    )

print("\n  ReweightedGBDT (SGD lr=0.05, n_iter=500):")
for name, g1, g2 in ABLATION:
    evaluate(
        name,
        ReweightedGBDT(
            n_estimators=100, max_depth=3, learning_rate=0.1,
            n_iter=500, lr=0.05, batch_size=256,
            gamma1=g1, gamma2=g2, random_state=0,
        ),
        X_d, y_d, f"Ablation-GBDT/{name.split()[0]}",
    )


# -------------------------------------------------------------------------
# Loss curve for a single fold (visualise convergence)
# -------------------------------------------------------------------------
section("Loss convergence curve (Wine, single train/test split)")

from sklearn.model_selection import train_test_split

X_tr, X_te, y_tr, y_te = train_test_split(
    X_w, y_w, test_size=0.2, stratify=y_w, random_state=0
)

model_ada = ReweightedAdaBoost(
    n_estimators=50, max_depth=1,
    n_iter=500, lr=0.005, batch_size=64,
    gamma1=1.0, gamma2=0.1, random_state=0,
)
model_ada.fit(X_tr, y_tr)

model_gbdt = ReweightedGBDT(
    n_estimators=50, max_depth=3, learning_rate=0.1,
    n_iter=500, lr=0.002, batch_size=64,
    gamma1=1.0, gamma2=0.1, random_state=0,
)
model_gbdt.fit(X_tr, y_tr)

print(f"\n  Reweighted-AdaBoost  train={model_ada.score(X_tr,y_tr):.4f}  "
      f"test={model_ada.score(X_te,y_te):.4f}")
print(f"  Reweighted-GBDT      train={model_gbdt.score(X_tr,y_tr):.4f}  "
      f"test={model_gbdt.score(X_te,y_te):.4f}")

# Try to plot if matplotlib is available
try:
    import matplotlib.pyplot as plt

    fig, axes = plt.subplots(1, 2, figsize=(12, 4))

    axes[0].plot(model_ada.loss_history_, color="steelblue")
    axes[0].set_title("Reweighted-AdaBoost — composite loss L_Ada")
    axes[0].set_xlabel("Gradient-descent iteration")
    axes[0].set_ylabel("Loss")
    axes[0].grid(True, alpha=0.3)

    axes[1].plot(model_gbdt.loss_history_, color="darkorange")
    axes[1].set_title("Reweighted-GBDT — composite loss L_gb")
    axes[1].set_xlabel("Gradient-descent iteration")
    axes[1].set_ylabel("Loss")
    axes[1].grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(os.path.join(RESULTS_DIR, "loss_curves.png"), dpi=120)
    print("\n  Loss curves saved to results/loss_curves.png")
    plt.show()
except ImportError:
    print("\n  (matplotlib not found — skipping plot)")


# -------------------------------------------------------------------------
# Persist all collected results to CSV for the report
# -------------------------------------------------------------------------
import csv
with open(os.path.join(RESULTS_DIR, "results.csv"), "w", newline="") as f:
    writer = csv.writer(f)
    writer.writerow(["dataset", "model", "acc_mean", "acc_std", "sec_per_fit"])
    for row in RESULTS:
        writer.writerow([row[0], row[1], f"{row[2]:.4f}", f"{row[3]:.4f}",
                         f"{row[4]:.3f}"])
print("\n  Results saved to results/results.csv")

print("\nDone.")
