"""
baselines.py
Reference models that any retrofit-potential classifier has to beat. Because the target is
defined from CURRENT_ENERGY_EFFICIENCY and the current band, a model that only sees those
two columns is the honest yardstick, not a coin flip.
"""

import numpy as np
from sklearn.dummy import DummyClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import f1_score, roc_auc_score, average_precision_score


def majority_class_baseline(y_train, n_test: int) -> np.ndarray:
    """Predict the most common training class for every test row."""
    clf = DummyClassifier(strategy='most_frequent').fit(np.zeros((len(y_train), 1)), y_train)
    return clf.predict(np.zeros((n_test, 1)))


def band_rule_scores(current_efficiency) -> np.ndarray:
    """
    Rule-only ranking with no fitting: lower current efficiency ranks higher. Scores are
    scaled to 0-1 so they can go through the same metrics as model probabilities.
    """
    eff = np.asarray(current_efficiency, dtype=float)
    return 1.0 - (eff - eff.min()) / max(eff.max() - eff.min(), 1e-9)


def fit_structural_baseline(X_train_two, y_train, C: float = 1.0, seed: int = 42):
    """Logistic regression on the two target-defining columns only."""
    return LogisticRegression(C=C, class_weight='balanced', max_iter=1000,
                              solver='lbfgs', random_state=seed).fit(X_train_two, y_train)


def score_binary(y_true, y_prob, threshold: float = 0.5) -> dict:
    """F1-macro, ROC-AUC and PR-AUC, the same three metrics the README reports."""
    y_true = np.asarray(y_true)
    y_prob = np.asarray(y_prob)
    pred = (y_prob >= threshold).astype(int)
    return {
        'f1_macro': float(f1_score(y_true, pred, average='macro')),
        'roc_auc': float(roc_auc_score(y_true, y_prob)),
        'pr_auc': float(average_precision_score(y_true, y_prob)),
    }


def lift_over_baseline(model_metrics: dict, baseline_metrics: dict) -> dict:
    """Absolute metric difference, model minus baseline."""
    return {k: model_metrics[k] - baseline_metrics[k] for k in model_metrics}
