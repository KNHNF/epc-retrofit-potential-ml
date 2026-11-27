"""
validation_checks.py
Guards against leakage and split errors. Pure functions, no file access, so they can be
run on the saved train/test frames (data/processed/) or on synthetic data in tests.
"""

import numpy as np
import pandas as pd

# Columns that are computed from, or describe, the post-retrofit state. None of these may
# be a model input. Any column that ends in _POTENTIAL, or starts with POTENTIAL_, is
# caught by name as well.
FORBIDDEN_FEATURES = {
    'RETROFIT_POTENTIAL', 'EFFICIENCY_GAP',
    'POTENTIAL_ENERGY_RATING', 'POTENTIAL_ENERGY_EFFICIENCY',
    'CO2_EMISSIONS_POTENTIAL', 'ENERGY_CONSUMPTION_POTENTIAL',
    'HEATING_COST_POTENTIAL',
}

# Inputs that define half of the target by construction. They are legitimate (they are
# known before any survey), but they mean the task is partly structural. Reported, not
# blocked.
TARGET_DEFINING_FEATURES = {'CURRENT_ENERGY_EFFICIENCY', 'CURRENT_ENERGY_RATING'}


def forbidden_features_used(feature_columns) -> list:
    """Return the feature columns that must not be model inputs."""
    bad = []
    for c in feature_columns:
        u = str(c).upper()
        if u in FORBIDDEN_FEATURES or u.endswith('_POTENTIAL') or u.startswith('POTENTIAL_'):
            bad.append(c)
    return bad


def target_defining_features_used(feature_columns) -> list:
    """Return inputs that define part of the target by construction."""
    return [c for c in feature_columns if str(c).upper() in TARGET_DEFINING_FEATURES]


def uprn_overlap(train: pd.DataFrame, test: pd.DataFrame, col: str = 'UPRN') -> int:
    """Number of property identifiers that appear in both train and test."""
    return len(set(train[col].astype(str)) & set(test[col].astype(str)))


def split_is_temporal(train_years, test_years) -> bool:
    """True when every test certificate is dated after every train certificate."""
    return int(np.max(train_years)) < int(np.min(test_years))


def class_rate_shift(y_train, y_test) -> dict:
    """Positive rate in each split and the ratio test/train."""
    tr, te = float(np.mean(y_train)), float(np.mean(y_test))
    return {'train_rate': tr, 'test_rate': te, 'ratio': te / tr if tr else float('nan')}


def target_matches_definition(df: pd.DataFrame, gap_threshold: int = 20) -> bool:
    """Check RETROFIT_POTENTIAL equals the documented rule: D-G and gap >= threshold."""
    low = df['CURRENT_ENERGY_RATING'].isin(['D', 'E', 'F', 'G'])
    gap = df['POTENTIAL_ENERGY_EFFICIENCY'] - df['CURRENT_ENERGY_EFFICIENCY']
    expected = (low & (gap >= gap_threshold)).astype(int)
    return bool((expected.values == df['RETROFIT_POTENTIAL'].values).all())


def rating_matches_efficiency(df: pd.DataFrame) -> float:
    """
    Share of rows where the A-G band agrees with the SAP efficiency score, using the
    standard bands (A 92+, B 81-91, C 69-80, D 55-68, E 39-54, F 21-38, G 1-20).
    A value near 1.0 confirms CURRENT_ENERGY_RATING adds no information beyond
    CURRENT_ENERGY_EFFICIENCY.
    """
    bins = [0, 20, 38, 54, 68, 80, 91, 200]
    labels = ['G', 'F', 'E', 'D', 'C', 'B', 'A']
    band = pd.cut(df['CURRENT_ENERGY_EFFICIENCY'], bins=bins, labels=labels)
    return float((band.astype(str) == df['CURRENT_ENERGY_RATING'].astype(str)).mean())
