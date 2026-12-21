"""Leakage-safe permutation importance on held-out grouped folds."""
from __future__ import annotations

import argparse
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.inspection import permutation_importance

from .data import FEATURES, SEED, load
from .models import arrays, folds_for, make_models


def run(out: Path, repeats: int = 10) -> pd.DataFrame:
    out.mkdir(parents=True, exist_ok=True)
    cohort = load()
    data = cohort.dev
    x, y = arrays(data)
    folds = folds_for(data, seed=SEED)
    rows = []
    for fold in range(1, 6):
        train = folds != fold
        valid = folds == fold
        for model_name, model in zip(("LR", "RF"), make_models()):
            model.fit(x[train], y[train])
            pi = permutation_importance(
                model,
                x[valid],
                y[valid],
                scoring="average_precision",
                n_repeats=repeats,
                random_state=SEED + fold,
                n_jobs=1,
            )
            for j, feature in enumerate(FEATURES):
                for r, value in enumerate(pi.importances_mean[j:j+1]):
                    rows.append({
                        "model": model_name,
                        "fold": fold,
                        "feature": feature,
                        "importance_mean": float(value),
                        "importance_sd": float(pi.importances_std[j]),
                    })
    raw = pd.DataFrame(rows)
    raw.to_csv(out / "permutation_importance_folds.csv", index=False, lineterminator="\n")
    summary = (
        raw.groupby(["model", "feature"], as_index=False)
        .agg(
            mean=("importance_mean", "mean"),
            sd_across_folds=("importance_mean", "std"),
            low=("importance_mean", lambda s: s.quantile(.025)),
            high=("importance_mean", lambda s: s.quantile(.975)),
            positive_folds=("importance_mean", lambda s: int((s > 0).sum())),
        )
    )
    summary["rank"] = summary.groupby("model")["mean"].rank(method="first", ascending=False).astype(int)
    summary = summary.sort_values(["model", "rank"])
    summary.to_csv(out / "permutation_importance.csv", index=False, lineterminator="\n")
    return summary


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--repeats", type=int, default=10)
    args = parser.parse_args()
    summary = run(args.out, args.repeats)
    print(summary.groupby("model").head(10).to_string(index=False))
