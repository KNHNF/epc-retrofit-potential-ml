"""
calibration.py
Calibration checks for predicted probabilities.

The classifiers are trained with class_weight='balanced' (LR, RF) or scale_pos_weight
(XGBoost), which pushes probabilities upwards, and the test positive rate is about half
the training rate. Raw probabilities should therefore not be read as risk. Use these
functions to measure it, and prior_shift_adjust to correct for a known base rate change.
"""

import numpy as np


def reliability_table(y_true, y_prob, n_bins: int = 10) -> list:
    """Per-bin mean prediction, observed rate and count, using equal-width bins on [0, 1]."""
    y_true = np.asarray(y_true, dtype=float)
    y_prob = np.asarray(y_prob, dtype=float)
    edges = np.linspace(0.0, 1.0, n_bins + 1)
    idx = np.clip(np.digitize(y_prob, edges[1:-1]), 0, n_bins - 1)
    rows = []
    for b in range(n_bins):
        m = idx == b
        if m.any():
            rows.append({'bin': b, 'n': int(m.sum()),
                         'mean_pred': float(y_prob[m].mean()),
                         'observed': float(y_true[m].mean())})
    return rows


def expected_calibration_error(y_true, y_prob, n_bins: int = 10) -> float:
    """Count-weighted mean absolute gap between predicted and observed rate."""
    rows = reliability_table(y_true, y_prob, n_bins)
    total = sum(r['n'] for r in rows)
    return float(sum(r['n'] * abs(r['mean_pred'] - r['observed']) for r in rows) / total)


def brier_score(y_true, y_prob) -> float:
    y_true = np.asarray(y_true, dtype=float)
    y_prob = np.asarray(y_prob, dtype=float)
    return float(np.mean((y_prob - y_true) ** 2))


def calibration_summary(y_true, y_prob, n_bins: int = 10) -> dict:
    """ECE, Brier, and mean prediction against observed positive rate (calibration in the large)."""
    return {
        'ece': expected_calibration_error(y_true, y_prob, n_bins),
        'brier': brier_score(y_true, y_prob),
        'mean_pred': float(np.mean(y_prob)),
        'observed_rate': float(np.mean(y_true)),
    }


def prior_shift_adjust(y_prob, train_rate: float, target_rate: float) -> np.ndarray:
    """
    Adjust probabilities from a model fitted at train_rate to a population with
    target_rate, by shifting the log-odds (Saerens et al. prior correction). Assumes the
    class-conditional feature distributions are unchanged, which is itself an assumption
    to check. Does not undo class weighting; fit with weights off, or use
    weighted_to_natural_prior first.
    """
    p = np.clip(np.asarray(y_prob, dtype=float), 1e-12, 1 - 1e-12)
    shift = np.log(target_rate / (1 - target_rate)) - np.log(train_rate / (1 - train_rate))
    z = np.log(p / (1 - p)) + shift
    return 1.0 / (1.0 + np.exp(-z))


def weighted_to_natural_prior(y_prob, train_rate: float) -> np.ndarray:
    """
    Undo 'balanced' class weighting: with weights, the model behaves as if the positive
    rate were 0.5, so shift the log-odds from 0.5 back to the training rate.
    """
    return prior_shift_adjust(y_prob, 0.5, train_rate)
