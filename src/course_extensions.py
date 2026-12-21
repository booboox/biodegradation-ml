"""Supplementary course-method benchmark and descriptor-level inference.

The primary comparison remains LR versus RF. These analyses use the same
pre-declared grouped folds and are reported as supplementary evidence.
"""
from __future__ import annotations

import argparse
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.stats import mannwhitneyu, false_discovery_control
from sklearn.tree import DecisionTreeClassifier
from sklearn.metrics import f1_score
from sklearn.discriminant_analysis import LinearDiscriminantAnalysis
from sklearn.naive_bayes import GaussianNB
from sklearn.pipeline import make_pipeline
from sklearn.preprocessing import StandardScaler
from sklearn.svm import SVC

from .data import FEATURES, SEED, load
from .models import arrays, folds_for, make_models, measures


def models():
    # LR and RF are retained for a directly comparable supplementary table.
    lr, rf = make_models()
    return {
        "LR": lr,
        "RF": rf,
        "GaussianNB": make_pipeline(StandardScaler(), GaussianNB()),
        "LDA": make_pipeline(StandardScaler(), LinearDiscriminantAnalysis(solver="svd")),
        "SVM-RBF": make_pipeline(StandardScaler(), SVC(C=1.0, kernel="rbf", gamma="scale",
                                                        probability=True, random_state=SEED)),
    }


def run(out: Path) -> None:
    out.mkdir(parents=True, exist_ok=True)
    c = load()
    d, e = c.dev, c.clean
    x, y = arrays(d)
    xe, ye = arrays(e)
    folds = folds_for(d, seed=SEED)
    oof = {name: np.full(len(d), np.nan) for name in models()}
    fitted = {}
    for name, estimator in models().items():
        for fold in range(1, 6):
            valid = folds == fold
            estimator.fit(x[~valid], y[~valid])
            oof[name][valid] = estimator.predict_proba(x[valid])[:, 1]
        estimator.fit(x, y)
        fitted[name] = estimator
    external = {name: est.predict_proba(xe)[:, 1] for name, est in fitted.items()}

    rows = []
    for name in oof:
        rows.append({"scenario": "oof", "model": name, **measures(y, oof[name])})
        rows.append({"scenario": "external_clean", "model": name, **measures(ye, external[name])})
    pd.DataFrame(rows).to_csv(out / "course_models_metrics.csv", index=False, lineterminator="\n")
    pd.DataFrame({"id": d.id, "y": y, "fold": folds, **oof}).to_csv(
        out / "course_models_oof.csv", index=False, lineterminator="\n")
    pd.DataFrame({"id": e.id, "y": ye, **external}).to_csv(
        out / "course_models_external.csv", index=False, lineterminator="\n")

    # Fold means (not pooled OOF F1). No external labels for complexity checks.
    diagnostics = []
    for name, estimator in [
        ("stump", DecisionTreeClassifier(max_depth=1, random_state=SEED)),
        ("tree", DecisionTreeClassifier(random_state=SEED)),
        ("RF", make_models()[1]),
    ]:
        for fold in range(1, 6):
            valid = folds == fold
            estimator.fit(x[~valid], y[~valid])
            train_f1, valid_f1 = [
                f1_score(y[idx], estimator.predict_proba(x[idx])[:, 1] >= .5)
                for idx in (~valid, valid)
            ]
            diagnostics.append(dict(model=name, fold=fold, train_f1=train_f1,
                                    valid_f1=valid_f1, gap=train_f1-valid_f1))
    diag = pd.DataFrame(diagnostics)
    diag.to_csv(out / "complexity_folds.csv", index=False)
    print(diag.groupby("model").mean(numeric_only=True))
    # Exploratory univariate tests. The BH correction is reported only as
    # descriptive evidence and is not used for feature selection or tuning.
    unique = ~d.group.duplicated().to_numpy()
    du = d.loc[unique]
    rb = du.loc[du.y == 1, FEATURES]
    nrb = du.loc[du.y == 0, FEATURES]
    tests = []
    for feature in FEATURES:
        u, p = mannwhitneyu(rb[feature], nrb[feature], alternative="two-sided")
        tests.append({"feature": feature, "U": float(u), "p_raw": float(p),
                      "rb_median": rb[feature].median(), "nrb_median": nrb[feature].median(),
                      "rank_biserial": 2*u/(len(rb)*len(nrb))-1})
    testdf = pd.DataFrame(tests).sort_values("p_raw").reset_index(drop=True)
    # Benjamini-Hochberg FDR correction implemented explicitly for auditability.
    m = len(testdf)
    ranks = np.arange(1, m + 1)
    q = np.minimum.accumulate((testdf.p_raw.to_numpy()[::-1] * m / ranks[::-1]))[::-1]
    testdf["q_BH"] = np.minimum(q, 1.0)
    testdf["q_BY"] = false_discovery_control(testdf.p_raw.to_numpy(), method="by")
    testdf["significant_q05"] = testdf.q_BH <= 0.05
    testdf.to_csv(out / "descriptor_tests_bh.csv", index=False, lineterminator="\n")
    print(pd.DataFrame(rows).to_string(index=False))
    print("\nTop BH-adjusted descriptor tests")
    print(testdf.head(10).to_string(index=False))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    run(args.out)
