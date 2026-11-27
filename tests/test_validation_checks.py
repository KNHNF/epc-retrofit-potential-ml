"""Tests for leakage guards, baselines and calibration. Synthetic data only."""

import os
import sys

import numpy as np
import pandas as pd

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', 'src'))
from validation_checks import (
    forbidden_features_used, target_defining_features_used, uprn_overlap,
    split_is_temporal, class_rate_shift, target_matches_definition,
    rating_matches_efficiency,
)
from baselines import (
    majority_class_baseline, band_rule_scores, fit_structural_baseline,
    score_binary, lift_over_baseline,
)
from calibration import (
    reliability_table, expected_calibration_error, brier_score,
    calibration_summary, prior_shift_adjust, weighted_to_natural_prior,
)


def synth(n=2000, seed=0):
    rng = np.random.default_rng(seed)
    cur = rng.integers(10, 95, n)
    pot = np.clip(cur + rng.integers(0, 40, n), 1, 100)
    bins = [0, 20, 38, 54, 68, 80, 91, 200]
    band = pd.cut(cur, bins=bins, labels=list('GFEDCBA')).astype(str)
    df = pd.DataFrame({'CURRENT_ENERGY_EFFICIENCY': cur,
                       'POTENTIAL_ENERGY_EFFICIENCY': pot,
                       'CURRENT_ENERGY_RATING': band})
    low = df['CURRENT_ENERGY_RATING'].isin(list('DEFG'))
    df['RETROFIT_POTENTIAL'] = (low & (pot - cur >= 20)).astype(int)
    return df


def test_forbidden_features_caught():
    cols = ['TOTAL_FLOOR_AREA', 'HEATING_COST_POTENTIAL', 'potential_energy_rating',
            'NEW_THING_POTENTIAL']
    assert set(forbidden_features_used(cols)) == {
        'HEATING_COST_POTENTIAL', 'potential_energy_rating', 'NEW_THING_POTENTIAL'}


def test_clean_feature_list_passes():
    cols = ['CURRENT_ENERGY_EFFICIENCY', 'TOTAL_FLOOR_AREA', 'PROPERTY_TYPE', 'HEATING_COST_CURRENT']
    assert forbidden_features_used(cols) == []
    assert target_defining_features_used(cols) == ['CURRENT_ENERGY_EFFICIENCY']


def test_uprn_overlap():
    a = pd.DataFrame({'UPRN': ['1', '2', '3']})
    b = pd.DataFrame({'UPRN': ['3', '4']})
    assert uprn_overlap(a, b) == 1
    assert uprn_overlap(a, pd.DataFrame({'UPRN': ['9']})) == 0


def test_temporal_split():
    assert split_is_temporal([2020, 2024], [2025, 2026])
    assert not split_is_temporal([2020, 2025], [2025, 2026])


def test_class_rate_shift():
    r = class_rate_shift([1, 0, 0, 0], [1, 0, 0, 0, 0, 0, 0, 0])
    assert abs(r['ratio'] - 0.5) < 1e-9


def test_target_matches_definition_and_detects_tampering():
    df = synth()
    assert target_matches_definition(df)
    df.loc[df.index[0], 'RETROFIT_POTENTIAL'] = 1 - df.loc[df.index[0], 'RETROFIT_POTENTIAL']
    assert not target_matches_definition(df)


def test_rating_agrees_with_efficiency():
    assert rating_matches_efficiency(synth()) == 1.0


def test_majority_baseline_predicts_one_class():
    pred = majority_class_baseline([0, 0, 0, 1], 5)
    assert set(pred) == {0} and len(pred) == 5


def test_band_rule_ranks_low_efficiency_first():
    s = band_rule_scores([20, 50, 90])
    assert s[0] > s[1] > s[2] and s.min() >= 0 and s.max() <= 1


def test_structural_baseline_beats_chance_and_model_lift_is_difference():
    tr, te = synth(3000, 1), synth(1000, 2)
    cols = ['CURRENT_ENERGY_EFFICIENCY']
    m = fit_structural_baseline(tr[cols].values, tr['RETROFIT_POTENTIAL'].values)
    base = score_binary(te['RETROFIT_POTENTIAL'], m.predict_proba(te[cols].values)[:, 1])
    assert base['roc_auc'] > 0.6
    assert lift_over_baseline({'roc_auc': 0.9}, {'roc_auc': 0.7})['roc_auc'] == 0.9 - 0.7


def test_perfectly_calibrated_has_low_ece():
    rng = np.random.default_rng(0)
    p = rng.uniform(0, 1, 50000)
    y = (rng.uniform(0, 1, 50000) < p).astype(int)
    assert expected_calibration_error(y, p) < 0.02
    assert abs(brier_score(y, p) - 1 / 6) < 0.01


def test_overconfident_has_high_ece():
    y = np.array([0, 1] * 500)
    p = np.full(1000, 0.9)
    assert expected_calibration_error(y, p) > 0.3


def test_reliability_table_counts_sum():
    rng = np.random.default_rng(1)
    p = rng.uniform(0, 1, 500)
    y = (rng.uniform(0, 1, 500) < p).astype(int)
    assert sum(r['n'] for r in reliability_table(y, p)) == 500
    s = calibration_summary(y, p)
    assert set(s) == {'ece', 'brier', 'mean_pred', 'observed_rate'}


def test_prior_shift_moves_mean_towards_target():
    rng = np.random.default_rng(2)
    x = rng.normal(size=100000)
    p_train = 1 / (1 + np.exp(-(x - 1.3)))          # base rate near 0.22
    y = (rng.uniform(size=x.size) < p_train).astype(int)
    tr = y.mean()
    adj = prior_shift_adjust(p_train, tr, tr / 2)
    assert adj.mean() < p_train.mean()
    assert abs(prior_shift_adjust(p_train, tr, tr) - p_train).max() < 1e-9


def test_weighted_to_natural_prior_lowers_probabilities():
    p = np.array([0.2, 0.5, 0.8])
    out = weighted_to_natural_prior(p, 0.2)
    assert (out < p).all() and abs(out[1] - 0.2) < 1e-9
