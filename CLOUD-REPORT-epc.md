# Cloud report: EPC retrofit review (Draft, check)

## Changed
- src/validation_checks.py: forbidden-feature, UPRN overlap, temporal split, target definition checks.
- src/baselines.py: majority class, rule-only and structural baselines, metric helper.
- src/calibration.py: reliability table, ECE, Brier, prior shift correction.
- tests/test_validation_checks.py: 15 tests, synthetic data. Full suite 28 passed.
- MODEL_CARD.md, WORKLOG.md. README gets a short link section. No reported result changed.

## Findings (review, not fixed)
1. Target-defining inputs: current efficiency and band are features and define the target. Not future leakage, but inflates AUC. Notebook 05 already has the structural baseline, yet the README does not report it.
2. Nested CV uses shuffled StratifiedKFold although y_train_years is saved. CV AUC is optimistic against the temporal test.
3. Preprocessor (imputer, scaler) is fitted on all training data before CV, minor leakage into folds.
4. Latest-certificate-per-UPRN survivorship may explain the 21.7% to 10.8% rate drop.
5. Probabilities are inflated by class weights, so the 0.5 and 0.22 thresholds are on a distorted scale.
6. src/evaluation.py reports weighted F1, README reports macro F1.
7. src/preprocessing.py build_feature_matrix imputes and encodes per frame, which would leak or misalign columns if applied to test separately. It is not used by notebook 02.
8. Flat threshold chosen on test-period data.

## Could not verify
Real data is absent, so no metric was recomputed and the new checks were not run on it. Whether numbers in the notebooks match the README was not checked.

## Needs Karan's decision
- Add the structural baseline result to the README (needs a run).
- Switch CV to year-grouped folds (changes CV figures, so reported results would change).
- Fix evaluation.py F1 average.
- Fairness audit by region, age and tenure.
