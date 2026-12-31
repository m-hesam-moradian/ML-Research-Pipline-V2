---
name: step-03-preprocess-baselines
description: Step 3 skill for materializing 5 fixed folds, running strictly fold-local preprocessing, checking encoding speed and target-scaling diagnostics, and auditing 5-fold single-model baselines before optimization.
---
# Step 03 — Fold-Local Preprocessing & Single-Model Baselines

## 1. Materialize 5 Fixed Folds
1. Use only the approved training pool (or approved tuning subsample when heavy-dataset scaling is active). Keep the outer holdout file strictly untouched and unopened. **If the dataset is time-series / chronologically ordered, ALWAYS use expanding-window (forward-chaining) 5-fold CV** so the training window gradually grows and validation is always strictly in the future — never shuffle time-series rows. Ensure IDs/indices/metadata columns were already removed at the beginning (keep only as audit keys, never as features).
2. Save 5 fixed fold pairs (`fold_01..05/train`, `validation`) plus `manifest.json` with hashes, seeds, row counts, and overlap audit (`0` leakage across train/val or holdout).
3. **Avoid fragile optional I/O dependencies:** Prefer formats supported out of the box (or verify `pyarrow`/engines explicitly) and strip deprecated pandas arguments (e.g., avoid `float_precision="round_trip"`).

## 2. Strictly Fold-Local Preprocessing
Unless an explicit project-level protocol overrides fit scope, execute **every** data-dependent step strictly inside each training fold and apply the fitted transform to that fold's validation copy:
- Deduplication inside each training fold (log exact count dropped per fold; never drop rows from validation or holdout).
- Missing-value imputation (fit on train fold only).
- **Encoding speed tradeoff:** If a model supports native categorical handling but One-Hot Encoding (or frequency/ordinal encoding) is dramatically faster (crucial inside `25 × 200` optimizer loops), test both briefly, report the speed/score gap, and confirm the owner's choice.
- Feature selection / multicollinearity checks (e.g., **zero-variance / constant-column removal**, **exact-duplicate column removal (`r = 1.0000`)**, **greedy near-collinearity pruning (`|r| > 0.90`)**, VIF threshold, `f_regression` / `chi2` / RFE) fit strictly on train fold only; log kept/dropped counts and exact dropped column lists per fold in a dedicated **`Fold_Preprocessing`** (or `Fold_Preprocessing_Log` / `VIF_Summary`) sheet inside `Data.xlsx`. **Always run this fold-local preprocessing check even on clean pre-split binary/numeric datasets before declaring Step 3 done or advancing to Step 4**, and record every applied decision in `task/<id>/deviations_and_decisions.md` so it is never omitted from the Revision Guide.
- **No unrequested feature scaling or outlier dropping** on tree/general models unless explicitly required by the task or model class (e.g., distance/kernel/linear regularization models).
- Resampling (e.g., SMOTE) strictly on train fold only after representation steps; never resample validation or holdout; randomize oversampled rows with a fixed seed.

## 3. Clean Single-Variant Table Rule (Permanent)
- **One row per `(Scenario, Model)` in main baseline tables (`Default_CV_Folds`, `KFold_Summary`).**
- Do **NOT** duplicate models into `Model (Unscaled)` and `Model (Scaled)` (or extra unrequested scenario rows like `Scenario 0`) inside the main tables unless the task definition **explicitly** compares them as scenarios.
- If a task definition explicitly defines preprocessing variants as scenarios, tag them by the **scenario name** (e.g., `Scenario 1`, `Scenario 2`), not cluttered model-name suffixes.
- If a scale-sensitive model needs fold-local scaling purely for convergence/numerical stability, apply **one** clean choice and note the reason briefly in the `Preprocessing` column (never split it into duplicate rows).

## 4. Single-Model Baseline Training & Diagnostics
1. Train only the **currently approved active models** across the 5 fixed folds (honoring any owner narrowing/substitutions immediately).
2. Always report **Train and Validation scores side by side** with the signed gap (`Train − Val` for higher-is-better, `Val − Train` for lower-is-better) per fold, mean, SD, and max gap — never hide overfitting in pooled averages.
3. **Target-scaling diagnostic (regression):** If a scale-sensitive regression model collapses (e.g., negative R²) strictly because the target spans large magnitudes, test **fold-local target standardization** (`TransformedTargetRegressor` fit inside each training fold, inverse-transformed back to original units before scoring) and record the rationale concisely.
4. **Score-band & regularization gate:**
   - Start from pure natural defaults first.
   - If the active project enforces the **70–90% non-overfitting target range**:
     - If above 90% or showing clear overfitting, test regularized/shallower hyperparameters on the exact same 5 folds and present both default and regularized configs side by side for owner approval.
     - If below 70% (and not fixable by legitimate fold-local scaling/encoding), **STOP immediately** and report before proceeding.
5. **Confirm exact full optimizer names** (never assume an acronym) and the optimization objective metric before entering Step 4.
6. Export baseline results (`KFold_Summary` / `Default_CV_Folds` / `Default_CV_Summary` **AND a dedicated pastel `ToExcel`-layout sheet for every standalone single baseline model `<MODEL>`**) inside `Data.xlsx` **before** starting any hybrid optimizer runs in Step 4.

## Approval Gate
Present the fold-local preprocessing log, 5-fold baseline table (1 clean row per `(Scenario, Model)` with Train, Val, Gap, runtime), any scaling/regularization notes, and confirm the exact **model list, optimizer full names, 3 tunable hyperparameters per model, and objective metric**. **STOP** for approval before `step-04-hybrid-optimization`.

## Running Deviations & Decisions Log (Permanent)
Whenever Step 3 adds any preprocessing choice not explicitly stated in the original task definition — such as fold-local scaling for solver convergence (e.g., `StandardScaler`), non-negative shift/scaling inside a selector (e.g., `MinMaxScaler` for `chi2`), statistical threshold (`alpha = 0.05`), deduplication, imputation, or regularization — append it immediately to `task/<id>/deviations_and_decisions.md` with its exact reason so Step 6 reports it in the final Word report.
