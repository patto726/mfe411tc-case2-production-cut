#!/usr/bin/env python3
"""Reproducible analysis of grinding-disc wear and PFA foreign-material defects.

The script reads the confidential case CSV from a user-supplied path. It does
not copy the source data into the output directory. All reported tables and
figures contain aggregated results only.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import sklearn
from sklearn.dummy import DummyClassifier
from sklearn.ensemble import HistGradientBoostingClassifier, RandomForestClassifier
from sklearn.inspection import permutation_importance
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import (
    accuracy_score,
    average_precision_score,
    balanced_accuracy_score,
    brier_score_loss,
    f1_score,
    precision_score,
    recall_score,
    roc_auc_score,
)
from sklearn.model_selection import train_test_split
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import StandardScaler


RANDOM_STATE = 42
TEST_FRACTION = 0.20
N_BLOCKS = 10
THRESHOLD_CF2_B = 50_000
THRESHOLD_TFT_B = 60_000

CF2_B = "Use times of CF2-B grinding disc"
TFT_B = "Times of using TFT-B grinding disk"
CF2_A = "Use times of CF2-A grinding disc"
TFT_A = "Times of using TFT-A grinding disk"

COUNT_FEATURES = [TFT_B, CF2_B, TFT_A, CF2_A]

FEATURE_GROUPS: dict[str, list[str]] = {
    "Current B-disc wear": [TFT_B, CF2_B],
    "Current A-disc wear": [TFT_A, CF2_A],
    "CF2 press-in volume": ["CF2 grinding press-in volume"],
    "Grinding pressure": ["TFT grinding pressure", "CF2 grinding pressure"],
    "Length compensation": [
        "TFT grinding length compensation value",
        "CF2 grinding length compensation value",
    ],
    "Inlet air knives": [
        "Inlet wind blade pressure",
        "Inlet downwind knife pressure",
    ],
    "Wind knives": ["Wind blade 3 pressure", "Wind blade 4 pressure"],
    "Downwind knife": [
        "Downwind knife 1 pressure",
        "Downwind knife 4 pressure",
    ],
    "Feeding knife": ["Down Feeding knife pressure"],
    "Upper water knife": ["Upper water knife 2 Pressure"],
    "Grinding speed": ["TFT grinding speed"],
    "Vacuum arm": ["Vacuum the arm after grinding"],
}

SHORT_LABELS = {
    TFT_B: "TFT-B use count",
    CF2_B: "CF2-B use count",
    TFT_A: "TFT-A use count",
    CF2_A: "CF2-A use count",
    "CF2 grinding press-in volume": "CF2 press-in volume",
    "TFT grinding length compensation value": "TFT length compensation",
    "CF2 grinding length compensation value": "CF2 length compensation",
    "Inlet wind blade pressure": "Inlet wind pressure",
    "Inlet downwind knife pressure": "Inlet downwind pressure",
    "Downwind knife 1 pressure": "Downwind knife 1 pressure",
    "Downwind knife 4 pressure": "Downwind knife 4 pressure",
    "Down Feeding knife pressure": "Down-feeding pressure",
    "Upper water knife 2 Pressure": "Upper water pressure",
    "TFT grinding pressure": "TFT grinding pressure",
    "CF2 grinding pressure": "CF2 grinding pressure",
    "TFT grinding speed": "Grinding speed",
    "Vacuum the arm after grinding": "Vacuum-arm setting",
    "Wind blade 3 pressure": "Wind blade 3 pressure",
    "Wind blade 4 pressure": "Wind blade 4 pressure",
}


def sha256_file(path: Path) -> str:
    """Return a SHA-256 digest without changing the source file."""
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def find_exact_duplicate_columns(frame: pd.DataFrame) -> list[tuple[str, str]]:
    """Find columns with identical values in every row."""
    pairs: list[tuple[str, str]] = []
    columns = list(frame.columns)
    for index, left in enumerate(columns):
        for right in columns[index + 1 :]:
            if np.array_equal(frame[left].to_numpy(), frame[right].to_numpy()):
                pairs.append((left, right))
    return pairs


def find_high_correlation_pairs(
    frame: pd.DataFrame, threshold: float = 0.95
) -> list[dict[str, Any]]:
    """Return highly correlated feature pairs for the data audit."""
    correlation = frame.corr(numeric_only=True)
    pairs: list[dict[str, Any]] = []
    columns = list(correlation.columns)
    for index, left in enumerate(columns):
        for right in columns[index + 1 :]:
            value = float(correlation.loc[left, right])
            if abs(value) >= threshold:
                pairs.append(
                    {
                        "left": left,
                        "right": right,
                        "correlation": round(value, 6),
                    }
                )
    return sorted(pairs, key=lambda item: abs(item["correlation"]), reverse=True)


def load_and_prepare(data_path: Path) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, Any]]:
    """Load the CSV, audit its structure, and create a de-duplicated model table."""
    raw = pd.read_csv(data_path)
    if "Y" not in raw.columns:
        raise ValueError("The source CSV must include a binary 'Y' column.")
    if not set(raw["Y"].dropna().unique()).issubset({0, 1}):
        raise ValueError("Y must contain binary values 0 and 1.")

    raw_x = raw.drop(columns="Y")
    exact_duplicate_columns = find_exact_duplicate_columns(raw_x)

    # Exact duplicate rows are removed to prevent identical records from being
    # split across training and evaluation sets and inflating performance.
    model_df = raw.drop_duplicates().reset_index(drop=True)
    prepared_x = model_df.drop(columns="Y")

    constant_columns = [
        column for column in prepared_x.columns if prepared_x[column].nunique() <= 1
    ]
    prepared_x = prepared_x.drop(columns=constant_columns)

    # For exact duplicate feature columns, retain the first occurrence. This
    # removes redundancy without assigning different meanings to identical data.
    drop_columns = set(constant_columns)
    exact_pairs_after_filter: list[tuple[str, str]] = []
    retained: list[str] = []
    for column in prepared_x.columns:
        duplicate_of = next(
            (
                existing
                for existing in retained
                if np.array_equal(
                    prepared_x[column].to_numpy(), prepared_x[existing].to_numpy()
                )
            ),
            None,
        )
        if duplicate_of is None:
            retained.append(column)
        else:
            exact_pairs_after_filter.append((duplicate_of, column))
            drop_columns.add(column)

    prepared_x = prepared_x.drop(
        columns=[column for column in sorted(drop_columns) if column in prepared_x]
    )
    model_df = pd.concat([prepared_x, model_df[["Y"]]], axis=1)

    high_correlation_raw = find_high_correlation_pairs(raw_x)
    audit = {
        "source_file": data_path.name,
        "source_sha256": sha256_file(data_path),
        "raw_rows": int(len(raw)),
        "raw_columns_including_target": int(raw.shape[1]),
        "input_variables": int(raw.shape[1] - 1),
        "missing_cells": int(raw.isna().sum().sum()),
        "target_counts": {
            str(label): int(count)
            for label, count in raw["Y"].value_counts().sort_index().items()
        },
        "target_rate": float(raw["Y"].mean()),
        "exact_duplicate_rows": int(raw.duplicated().sum()),
        "exact_duplicate_x_patterns": int(
            raw.drop(columns="Y").duplicated().sum()
        ),
        "unique_x_patterns": int(len(raw.drop(columns="Y").drop_duplicates())),
        "exact_duplicate_columns_raw": [
            {"retained": left, "removed": right}
            for left, right in exact_duplicate_columns
        ],
        "constant_columns_removed": constant_columns,
        "exact_duplicate_columns_after_constant_filter": [
            {"retained": left, "removed": right}
            for left, right in exact_pairs_after_filter
        ],
        "high_correlation_pairs_raw": high_correlation_raw,
        "model_rows_after_exact_row_deduplication": int(len(model_df)),
        "model_features_after_redundancy_removal": int(
            model_df.shape[1] - 1
        ),
        "model_target_counts": {
            str(label): int(count)
            for label, count in model_df["Y"].value_counts().sort_index().items()
        },
        "model_target_rate": float(model_df["Y"].mean()),
    }
    return raw, model_df, audit


def build_models() -> dict[str, Any]:
    """Create fresh model instances so each evaluation gets independent fits."""
    return {
        "Prior baseline": DummyClassifier(strategy="prior"),
        "Logistic regression": Pipeline(
            [
                ("scale", StandardScaler()),
                (
                    "model",
                    LogisticRegression(
                        max_iter=3000,
                        C=1.0,
                        class_weight="balanced",
                        random_state=RANDOM_STATE,
                    ),
                ),
            ]
        ),
        "Random forest": RandomForestClassifier(
            n_estimators=500,
            min_samples_leaf=5,
            max_features=0.7,
            class_weight="balanced_subsample",
            random_state=RANDOM_STATE,
            n_jobs=1,
        ),
        "Histogram gradient boosting": HistGradientBoostingClassifier(
            max_iter=250,
            learning_rate=0.05,
            max_leaf_nodes=15,
            l2_regularization=1.0,
            random_state=RANDOM_STATE,
        ),
    }


def classification_metrics(y_true: np.ndarray, probability: np.ndarray) -> dict[str, float]:
    """Calculate discrimination, calibration, and fixed-threshold metrics."""
    prediction = (probability >= 0.5).astype(int)
    return {
        "roc_auc": float(roc_auc_score(y_true, probability)),
        "pr_auc": float(average_precision_score(y_true, probability)),
        "f1": float(f1_score(y_true, prediction)),
        "precision": float(precision_score(y_true, prediction, zero_division=0)),
        "recall": float(recall_score(y_true, prediction, zero_division=0)),
        "balanced_accuracy": float(
            balanced_accuracy_score(y_true, prediction)
        ),
        "accuracy": float(accuracy_score(y_true, prediction)),
        "brier_score": float(brier_score_loss(y_true, probability)),
    }


def holdout_evaluation(
    model_df: pd.DataFrame,
    stratified: bool,
) -> tuple[pd.DataFrame, dict[str, np.ndarray], Any]:
    """Fit all models on one holdout split and return metrics and probabilities."""
    features = [column for column in model_df.columns if column != "Y"]
    x = model_df[features]
    y = model_df["Y"]

    x_train, x_test, y_train, y_test = train_test_split(
        x,
        y,
        test_size=TEST_FRACTION,
        stratify=y if stratified else None,
        random_state=RANDOM_STATE,
        shuffle=stratified,
    )

    rows: list[dict[str, Any]] = []
    probabilities: dict[str, np.ndarray] = {}
    fitted: dict[str, Any] = {}
    for model_name, model in build_models().items():
        model.fit(x_train, y_train)
        probability = model.predict_proba(x_test)[:, 1]
        rows.append(
            {
                "evaluation": (
                    "Stratified holdout" if stratified else "Temporal holdout"
                ),
                "model": model_name,
                **classification_metrics(y_test.to_numpy(), probability),
            }
        )
        probabilities[model_name] = probability
        fitted[model_name] = model

    return pd.DataFrame(rows), probabilities, (x_train, x_test, y_train, y_test, fitted)


def counter_only_temporal_evaluation(
    model_df: pd.DataFrame,
) -> dict[str, float]:
    """Evaluate the simplest wear-only logistic model on the final period."""
    split_index = int(len(model_df) * (1 - TEST_FRACTION))
    train = model_df.iloc[:split_index]
    test = model_df.iloc[split_index:]
    model = Pipeline(
        [
            ("scale", StandardScaler()),
            (
                "model",
                LogisticRegression(
                    max_iter=3000,
                    C=1.0,
                    class_weight="balanced",
                    random_state=RANDOM_STATE,
                ),
            ),
        ]
    )
    model.fit(train[COUNT_FEATURES], train["Y"])
    probability = model.predict_proba(test[COUNT_FEATURES])[:, 1]
    return classification_metrics(test["Y"].to_numpy(), probability)


def block_cross_validation(model_df: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Evaluate on ten contiguous production-order blocks.

    Each block is held out once while all other blocks form the training set.
    This preserves broad production state transitions better than a random split.
    """
    features = [column for column in model_df.columns if column != "Y"]
    x = model_df[features]
    y = model_df["Y"].to_numpy()
    block_size = math.ceil(len(model_df) / N_BLOCKS)
    blocks = np.minimum(np.arange(len(model_df)) // block_size, N_BLOCKS - 1)

    rows: list[dict[str, Any]] = []
    block_auc: dict[str, list[float | None]] = {}
    for model_name, model in build_models().items():
        if model_name == "Prior baseline":
            continue
        out_of_fold = np.zeros(len(model_df), dtype=float)
        for block in range(N_BLOCKS):
            train_mask = blocks != block
            test_mask = blocks == block
            model.fit(x.iloc[train_mask], y[train_mask])
            out_of_fold[test_mask] = model.predict_proba(x.iloc[test_mask])[:, 1]

        rows.append(
            {
                "evaluation": "Ten-block cross-validation",
                "model": model_name,
                **classification_metrics(y, out_of_fold),
            }
        )
        block_auc[model_name] = [
            (
                float(roc_auc_score(y[blocks == block], out_of_fold[blocks == block]))
                if len(np.unique(y[blocks == block])) == 2
                else None
            )
            for block in range(N_BLOCKS)
        ]
    return pd.DataFrame(rows), block_auc


def feature_importance_analysis(
    stratified_payload: Any,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Calculate individual permutation importance, grouped importance, and RF importance."""
    x_train, x_test, y_train, y_test, fitted = stratified_payload
    hgb = fitted["Histogram gradient boosting"]
    rf = fitted["Random forest"]

    individual_result = permutation_importance(
        hgb,
        x_test,
        y_test,
        scoring="average_precision",
        n_repeats=20,
        random_state=RANDOM_STATE,
        n_jobs=1,
    )
    individual = pd.DataFrame(
        {
            "feature": x_test.columns,
            "permutation_ap_drop": individual_result.importances_mean,
            "permutation_ap_sd": individual_result.importances_std,
        }
    ).sort_values("permutation_ap_drop", ascending=False)
    individual["short_label"] = individual["feature"].map(SHORT_LABELS).fillna(
        individual["feature"]
    )

    base_ap = average_precision_score(
        y_test, hgb.predict_proba(x_test)[:, 1]
    )
    base_auc = roc_auc_score(y_test, hgb.predict_proba(x_test)[:, 1])
    rng = np.random.default_rng(RANDOM_STATE)
    grouped_rows: list[dict[str, Any]] = []
    for group_name, columns in FEATURE_GROUPS.items():
        columns = [column for column in columns if column in x_test.columns]
        if not columns:
            continue
        ap_drops: list[float] = []
        auc_drops: list[float] = []
        for _ in range(30):
            permuted = x_test.copy()
            order = rng.permutation(len(permuted))
            permuted.loc[:, columns] = permuted.loc[:, columns].to_numpy()[order]
            probability = hgb.predict_proba(permuted)[:, 1]
            ap_drops.append(
                base_ap - average_precision_score(y_test, probability)
            )
            auc_drops.append(base_auc - roc_auc_score(y_test, probability))
        grouped_rows.append(
            {
                "feature_group": group_name,
                "ap_drop_mean": float(np.mean(ap_drops)),
                "ap_drop_sd": float(np.std(ap_drops)),
                "auc_drop_mean": float(np.mean(auc_drops)),
                "auc_drop_sd": float(np.std(auc_drops)),
            }
        )
    grouped = pd.DataFrame(grouped_rows).sort_values(
        "ap_drop_mean", ascending=False
    )

    rf_importance = pd.DataFrame(
        {
            "feature": x_train.columns,
            "rf_impurity_importance": rf.feature_importances_,
        }
    ).sort_values("rf_impurity_importance", ascending=False)
    rf_importance["short_label"] = rf_importance["feature"].map(SHORT_LABELS).fillna(
        rf_importance["feature"]
    )
    return individual, grouped, rf_importance


def wilson_interval(successes: int, total: int, z: float = 1.96) -> tuple[float, float]:
    """Wilson score interval for a binomial proportion."""
    if total == 0:
        return float("nan"), float("nan")
    proportion = successes / total
    denominator = 1 + z * z / total
    centre = (proportion + z * z / (2 * total)) / denominator
    half_width = (
        z
        * math.sqrt(
            proportion * (1 - proportion) / total + z * z / (4 * total * total)
        )
        / denominator
    )
    return centre - half_width, centre + half_width


def risk_group_analysis(raw: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Summarize defect rates for combinations of the two wear thresholds."""
    frame = raw.drop_duplicates().reset_index(drop=True).copy()
    frame["CF2_B_high"] = frame[CF2_B] > THRESHOLD_CF2_B
    frame["TFT_B_high"] = frame[TFT_B] > THRESHOLD_TFT_B
    frame["risk_group"] = np.select(
        [
            ~frame["CF2_B_high"] & ~frame["TFT_B_high"],
            ~frame["CF2_B_high"] & frame["TFT_B_high"],
            frame["CF2_B_high"] & ~frame["TFT_B_high"],
            frame["CF2_B_high"] & frame["TFT_B_high"],
        ],
        [
            "Neither above limit",
            "TFT-B only above limit",
            "CF2-B only above limit",
            "Both above limit",
        ],
        default="Unclassified",
    )
    group_rows: list[dict[str, Any]] = []
    for risk_group, group in frame.groupby("risk_group", sort=False):
        count = int(len(group))
        positives = int(group["Y"].sum())
        low, high = wilson_interval(positives, count)
        group_rows.append(
            {
                "risk_group": risk_group,
                "records": count,
                "defects": positives,
                "defect_rate": positives / count,
                "ci_low": low,
                "ci_high": high,
            }
        )

    rule_definitions = {
        "CF2-B only": frame["CF2_B_high"],
        "TFT-B only": frame["TFT_B_high"],
        "Either counter": frame["CF2_B_high"] | frame["TFT_B_high"],
        "Both counters": frame["CF2_B_high"] & frame["TFT_B_high"],
    }
    rule_rows: list[dict[str, Any]] = []
    for rule_name, alert in rule_definitions.items():
        true_positive = int(((alert) & (frame["Y"] == 1)).sum())
        false_positive = int(((alert) & (frame["Y"] == 0)).sum())
        false_negative = int(((~alert) & (frame["Y"] == 1)).sum())
        true_negative = int(((~alert) & (frame["Y"] == 0)).sum())
        precision = true_positive / (true_positive + false_positive)
        recall = true_positive / (true_positive + false_negative)
        f1 = 2 * true_positive / (
            2 * true_positive + false_positive + false_negative
        )
        rule_rows.append(
            {
                "rule": rule_name,
                "true_positive": true_positive,
                "false_positive": false_positive,
                "false_negative": false_negative,
                "true_negative": true_negative,
                "precision": precision,
                "recall": recall,
                "f1": f1,
            }
        )
    return pd.DataFrame(group_rows), pd.DataFrame(rule_rows)


def quantile_risk_table(raw: pd.DataFrame) -> pd.DataFrame:
    """Create equal-frequency wear bins used in the exploratory figure."""
    rows: list[dict[str, Any]] = []
    for feature, short_name in [(CF2_B, "CF2-B"), (TFT_B, "TFT-B")]:
        binned = pd.qcut(raw[feature], q=10, duplicates="drop")
        grouped = raw.assign(_bin=binned).groupby("_bin", observed=True)["Y"]
        for bin_index, values in grouped:
            positives = int(values.sum())
            count = int(values.size)
            low, high = wilson_interval(positives, count)
            rows.append(
                {
                    "feature": short_name,
                    "decile": len([r for r in rows if r["feature"] == short_name]) + 1,
                    "bin_low": float(bin_index.left),
                    "bin_high": float(bin_index.right),
                    "records": count,
                    "defects": positives,
                    "defect_rate": positives / count,
                    "ci_low": low,
                    "ci_high": high,
                }
            )
    return pd.DataFrame(rows)


def production_order_trend(raw: pd.DataFrame) -> pd.DataFrame:
    """Summarize ten production-order blocks for the distribution-shift figure."""
    frame = raw.drop_duplicates().reset_index(drop=True).copy()
    block_size = math.ceil(len(frame) / N_BLOCKS)
    frame["production_block"] = np.minimum(
        np.arange(len(frame)) // block_size, N_BLOCKS - 1
    )
    summary = (
        frame.groupby("production_block")
        .agg(
            records=("Y", "size"),
            defect_rate=("Y", "mean"),
            CF2_B_mean=(CF2_B, "mean"),
            TFT_B_mean=(TFT_B, "mean"),
        )
        .reset_index()
    )
    return summary


def configure_plotting() -> None:
    """Apply a restrained publication-oriented visual style."""
    plt.rcParams.update(
        {
            "font.family": "DejaVu Sans",
            "font.size": 8,
            "axes.titlesize": 9,
            "axes.labelsize": 8,
            "xtick.labelsize": 7,
            "ytick.labelsize": 7,
            "legend.fontsize": 7,
            "axes.spines.top": False,
            "axes.spines.right": False,
            "axes.grid": True,
            "grid.alpha": 0.22,
            "grid.linewidth": 0.6,
            "figure.facecolor": "white",
            "axes.facecolor": "white",
        }
    )


def create_figures(
    output_dir: Path,
    quantile_risk: pd.DataFrame,
    metrics: pd.DataFrame,
    individual_importance: pd.DataFrame,
    risk_groups: pd.DataFrame,
    order_trend: pd.DataFrame,
) -> None:
    """Create all figures used by the report and presentation."""
    configure_plotting()
    figure_dir = output_dir / "figures"
    figure_dir.mkdir(parents=True, exist_ok=True)

    blue = "#1F5A94"
    orange = "#D97706"
    red = "#B42318"
    grey = "#6B7280"

    # Figure 1: defect rate across equal-frequency wear deciles.
    fig, ax = plt.subplots(figsize=(3.45, 2.55), dpi=300)
    for feature, colour, marker in [
        ("CF2-B", blue, "o"),
        ("TFT-B", orange, "s"),
    ]:
        subset = quantile_risk[quantile_risk["feature"] == feature]
        ax.plot(
            subset["decile"],
            subset["defect_rate"],
            color=colour,
            marker=marker,
            linewidth=1.8,
            markersize=4,
            label=f"{feature} use count",
        )
        ax.fill_between(
            subset["decile"],
            subset["ci_low"],
            subset["ci_high"],
            color=colour,
            alpha=0.12,
            linewidth=0,
        )
    ax.set_xticks(range(1, 11))
    ax.set_xlabel("Use-count decile (1 = lowest, 10 = highest)")
    ax.set_ylabel("Defect rate")
    ax.set_ylim(0, 1)
    ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0))
    ax.legend(frameon=False, loc="upper left")
    fig.tight_layout()
    fig.savefig(figure_dir / "fig1_use_count_risk.png", bbox_inches="tight")
    plt.close(fig)

    # Figure 2: interpolation vs temporal-holdout performance.
    comparison = metrics[
        metrics["model"].isin(
            ["Logistic regression", "Random forest", "Histogram gradient boosting"]
        )
    ].copy()
    metric_names = ["roc_auc", "pr_auc"]
    metric_labels = ["ROC-AUC", "PR-AUC"]
    model_labels = [
        "Logistic regression",
        "Random forest",
        "Histogram gradient boosting",
    ]
    short_models = ["Logistic", "Random forest", "Gradient boosting"]
    fig, axes = plt.subplots(1, 2, figsize=(3.45, 2.75), dpi=300, sharey=True)
    x_positions = np.arange(len(model_labels))
    width = 0.36
    for axis, metric_name, metric_label in zip(
        axes, metric_names, metric_labels, strict=True
    ):
        stratified = (
            comparison[comparison["evaluation"] == "Stratified holdout"]
            .set_index("model")
            .loc[model_labels, metric_name]
        )
        temporal = (
            comparison[comparison["evaluation"] == "Temporal holdout"]
            .set_index("model")
            .loc[model_labels, metric_name]
        )
        axis.bar(
            x_positions - width / 2,
            stratified,
            width,
            color=blue,
            label="Stratified holdout",
        )
        axis.bar(
            x_positions + width / 2,
            temporal,
            width,
            color=orange,
            label="Temporal holdout",
        )
        axis.set_title(metric_label)
        axis.set_ylim(0, 1.04)
        axis.set_xticks(x_positions)
        axis.set_xticklabels(short_models, rotation=25, ha="right")
    axes[0].set_ylabel("Score")
    handles, labels = axes[0].get_legend_handles_labels()
    fig.legend(
        handles,
        labels,
        frameon=False,
        loc="lower center",
        ncol=2,
        bbox_to_anchor=(0.5, -0.01),
    )
    fig.subplots_adjust(left=0.1, right=0.98, top=0.86, bottom=0.28, wspace=0.12)
    fig.savefig(figure_dir / "fig2_model_performance.png", bbox_inches="tight")
    plt.close(fig)

    # Figure 3: permutation importance.
    top = individual_importance.head(8).sort_values("permutation_ap_drop")
    fig, ax = plt.subplots(figsize=(3.45, 2.55), dpi=300)
    colours = [
        red if label in {"TFT-B use count", "CF2-B use count"} else grey
        for label in top["short_label"]
    ]
    ax.barh(
        top["short_label"],
        top["permutation_ap_drop"],
        color=colours,
        xerr=top["permutation_ap_sd"],
        error_kw={"elinewidth": 0.8, "capsize": 2, "ecolor": "#555555"},
    )
    ax.set_xlabel("Drop in PR-AUC after permutation")
    ax.set_ylabel("")
    ax.grid(axis="y", visible=False)
    fig.tight_layout()
    fig.savefig(figure_dir / "fig3_feature_importance.png", bbox_inches="tight")
    plt.close(fig)

    # Figure 4: defect rate for the four threshold combinations.
    order = [
        "Neither above limit",
        "TFT-B only above limit",
        "CF2-B only above limit",
        "Both above limit",
    ]
    plot_groups = risk_groups.set_index("risk_group").loc[order]
    fig, ax = plt.subplots(figsize=(3.45, 2.45), dpi=300)
    positions = np.arange(len(order))
    ax.bar(
        positions,
        plot_groups["defect_rate"],
        color=["#B9C6D6", "#E3B96E", "#E9955C", red],
        width=0.7,
    )
    ax.errorbar(
        positions,
        plot_groups["defect_rate"],
        yerr=[
            plot_groups["defect_rate"] - plot_groups["ci_low"],
            plot_groups["ci_high"] - plot_groups["defect_rate"],
        ],
        fmt="none",
        ecolor="#333333",
        elinewidth=0.8,
        capsize=2,
    )
    for position, (_, row) in zip(positions, plot_groups.iterrows(), strict=True):
        ax.text(
            position,
            min(row["ci_high"] + 0.03, 0.98),
            f"{row['defect_rate']:.1%}\nn={int(row['records'])}",
            ha="center",
            va="bottom",
            fontsize=6.5,
        )
    ax.set_xticks(positions)
    ax.set_xticklabels(["Neither", "TFT-B only", "CF2-B only", "Both"])
    ax.set_ylabel("Defect rate")
    ax.set_ylim(0, 1.1)
    ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0))
    ax.set_xlabel("Counter above operating threshold")
    fig.tight_layout()
    fig.savefig(figure_dir / "fig4_threshold_groups.png", bbox_inches="tight")
    plt.close(fig)

    # Figure 5: evidence that production order carries a substantial distribution shift.
    fig, axes = plt.subplots(2, 1, figsize=(3.45, 3.1), dpi=300, sharex=True)
    axes[0].plot(
        order_trend["production_block"] + 1,
        order_trend["defect_rate"],
        color=red,
        marker="o",
        linewidth=1.7,
        markersize=3,
    )
    axes[0].set_ylabel("Defect rate")
    axes[0].yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0))
    axes[0].set_ylim(0, 1)
    axes[1].plot(
        order_trend["production_block"] + 1,
        order_trend["CF2_B_mean"] / 1000,
        color=blue,
        marker="o",
        linewidth=1.4,
        markersize=3,
        label="CF2-B mean",
    )
    axes[1].plot(
        order_trend["production_block"] + 1,
        order_trend["TFT_B_mean"] / 1000,
        color=orange,
        marker="s",
        linewidth=1.4,
        markersize=3,
        label="TFT-B mean",
    )
    axes[1].set_ylabel("Mean count ('000)")
    axes[1].set_xlabel("Production-order block")
    axes[1].set_xticks(order_trend["production_block"] + 1)
    axes[1].legend(frameon=False, loc="upper left")
    fig.tight_layout()
    fig.savefig(figure_dir / "fig5_temporal_shift.png", bbox_inches="tight")
    plt.close(fig)


def save_json(path: Path, payload: dict[str, Any]) -> None:
    """Write stable UTF-8 JSON with readable indentation."""
    path.write_text(
        json.dumps(payload, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Run the PFA grinding-disc defect analysis."
    )
    parser.add_argument("--data", required=True, type=Path, help="Path to Cut.csv")
    parser.add_argument(
        "--output",
        required=True,
        type=Path,
        help="Directory for aggregate results and figures",
    )
    args = parser.parse_args()

    output_dir = args.output.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    raw, model_df, audit = load_and_prepare(args.data)

    stratified_metrics, _, stratified_payload = holdout_evaluation(
        model_df, stratified=True
    )
    temporal_metrics, _, _ = holdout_evaluation(model_df, stratified=False)
    block_metrics, block_auc = block_cross_validation(model_df)
    metrics = pd.concat(
        [stratified_metrics, temporal_metrics, block_metrics],
        ignore_index=True,
    )
    metrics.to_csv(output_dir / "metrics.csv", index=False)

    counter_only = counter_only_temporal_evaluation(model_df)
    individual_importance, grouped_importance, rf_importance = (
        feature_importance_analysis(stratified_payload)
    )
    individual_importance.to_csv(
        output_dir / "feature_importance_individual.csv", index=False
    )
    grouped_importance.to_csv(
        output_dir / "feature_importance_grouped.csv", index=False
    )
    rf_importance.to_csv(
        output_dir / "feature_importance_random_forest.csv", index=False
    )

    risk_groups, rule_performance = risk_group_analysis(raw)
    risk_groups.to_csv(output_dir / "risk_groups.csv", index=False)
    rule_performance.to_csv(
        output_dir / "counter_rule_performance.csv", index=False
    )

    quantile_risk = quantile_risk_table(raw)
    quantile_risk.to_csv(output_dir / "use_count_deciles.csv", index=False)
    order_trend = production_order_trend(raw)
    order_trend.to_csv(output_dir / "production_order_trend.csv", index=False)

    create_figures(
        output_dir,
        quantile_risk,
        metrics,
        individual_importance,
        risk_groups,
        order_trend,
    )

    evaluation_summary = {
        "random_state": RANDOM_STATE,
        "test_fraction": TEST_FRACTION,
        "model_features": [
            column for column in model_df.columns if column != "Y"
        ],
        "count_only_temporal_logistic": counter_only,
        "block_auc_by_model": block_auc,
        "counter_thresholds": {
            "CF2_B": THRESHOLD_CF2_B,
            "TFT_B": THRESHOLD_TFT_B,
        },
        "software_versions": {
            "python": __import__("sys").version.split()[0],
            "pandas": pd.__version__,
            "numpy": np.__version__,
            "scikit_learn": sklearn.__version__,
            "matplotlib": matplotlib.__version__,
        },
    }
    save_json(output_dir / "data_audit.json", audit)
    save_json(output_dir / "evaluation_summary.json", evaluation_summary)

    print(
        f"Analysis complete: {len(model_df)} model rows, "
        f"{model_df.shape[1] - 1} features, outputs in {output_dir}"
    )


if __name__ == "__main__":
    main()
