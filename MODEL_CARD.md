# Model card: EPC retrofit potential

Status: Draft, check. Numbers below are copied from README.md. Nothing was re-run in this review.

## Intended use
Rank domestic properties by retrofit headroom to decide which to survey first. Not for
individual eligibility decisions, grant allocation without a survey, or forecasting delivered savings.

## Target
RETROFIT_POTENTIAL = 1 if current band is D-G and POTENTIAL_ENERGY_EFFICIENCY minus
CURRENT_ENERGY_EFFICIENCY is at least 20.

## Data
Open EPC register, England and Wales, 2020 to 2026, latest certificate per UPRN. Temporal split:
2020-2024 train, 2025-2026 test. Positive rate 21.7% train, 10.8% test (README).

## Models and metrics (test, from README)
| Model | ROC-AUC | F1-macro | PR-AUC |
|---|---|---|---|
| Random Forest | 0.9721 | 0.8423 | 0.8097 |
| XGBoost | 0.9703 | 0.8122 | 0.7784 |
| SVM | 0.9632 | 0.8137 | 0.7753 |
| Logistic Regression | 0.9639 | 0.7645 | 0.7772 |

A structural baseline (LR on current efficiency and band only) exists in notebook 05. Its
figures are not in the README, so they are not repeated here. Read them from
naive_baseline_metrics.csv after a run.

## Calibration
Probabilities are not risks. LR and RF use balanced class weights and XGBoost uses
scale_pos_weight, which inflate probabilities, and the test base rate is about half the training
rate. Use src/calibration.py (ECE, Brier, prior correction) before quoting a probability.

## Limits
- CURRENT_ENERGY_EFFICIENCY and the current band are inputs and define the target, so high AUC
  partly reflects structure. Judge the model by lift over the structural baseline.
- Only the latest certificate per property is kept. Retrofitted homes get re-certified, so they
  leave the training years. This plausibly explains part of the base rate drop. Draft, check.
- Cross-validation is shuffled across years, so CV scores (about 0.987 AUC) are optimistic against
  the temporal test. Use the test and walk-forward figures.
- The flat threshold (0.22) was chosen on test-period data. The 2025 to 2026 check mitigates this.
- Assessments are modelled (SAP) values, not metered use. Savings assume the full package is installed.

## Fairness
Recall is 0.84 on houses and 0.36 on flats at the default threshold (README). A per-group
threshold equalises recall. Region, age band and tenure are not model inputs but were not all
audited here. Per-group thresholds use property type, a decision to review before deployment.
