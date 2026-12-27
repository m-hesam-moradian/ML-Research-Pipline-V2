---
name: step-05-refit-excel-export
description: Step 5 skill for locking hyperparameters, optional OOF ensemble/stacking, one-time full-development refit, single-pass locked holdout test evaluation, and template-exact pastel Excel export with integrity audit.
---
# Step 05 — Full Refit, Locked Holdout & Template-Exact `Data.xlsx`

## 1. Configuration Lock & Optional Ensemble / Stacking
1. Lock all tuned hyperparameters strictly from Step 4 development CV results — **zero** tuning or threshold adjustments using holdout scores.
2. When an ensemble or fusion method is specified (e.g., OOF stacking meta-learner or probability fusion):
   - Build it strictly from **out-of-fold (OOF) development predictions** (never in-sample training predictions or holdout predictions).
   - Document the meta-learner / fusion assumptions explicitly.

## 2. One-Time Full-Development Refit & Single-Pass Holdout Test
1. Fit the approved preprocessing recipe anew on **100% of the full development pool** (even when Step 4 tuned on a heavy-dataset subsample — never refit on concatenated resampled folds).
2. Refit each locked single and hybrid model once on the full preprocessed development pool.
3. Transform a temporary copy of the locked holdout features using the frozen full-development preprocessor (preserve all raw holdout rows and labels).
4. Evaluate **once** on the untouched holdout test set. Save row-aligned `y_real`, `y_pred`, and class probabilities (when applicable), plus measured wall/CPU fit & inference times and actual hardware specs.
5. Keep **tuning-pool CV sheets** clearly separated from **full-refit / locked-holdout sheets** inside `Data.xlsx`.

## 3. Exact Repository Excel Template & Styling
Match `Resources/templates/Sample_Data.xlsx` and `MultiClassificationModelToExcel.py` / `RegressionFunctionModelToExcel.py` — **never invent custom themes (e.g., dark navy headers) or collapsed 2-column summary dumps**:
- **Palette:** Pastel fills with bold black text, thin black header borders, `#D3D3D3` data gridlines:
  - Banner title: `#E1DFFF`
  - Predictions (`y_real` / `y_pred`): `#C5D9F1`
  - Parameters / values: `#F2DCDB`
  - Metrics table: `#EBF1DE`
  - ROC / REC curve block: `#DCE6F1`
  - Error / convergence block: `#FFF2CC`
  - Partition blocks: Train `#D9E1F2`, Test `#FCE4D6`, Validation `#E2EFDA`
- **Model sheet layout:** Side-by-side blocks (predictions sample if workbook exceeds practical size limits, parameters, full All/Train/Test metrics, Test-only Confusion Matrix for classification OR REC curve for regression, Relative Error vector, separated partitions, full 200-gen convergence history for hybrids, and 5-fold CV summary).
- **Mathematical alignment:**
  - `Test` row metrics must match the **Test-only** confusion matrix diagonal / holdout predictions exactly.
  - `Train` row reflects authentic full-train fit; `All` reflects weighted composition (never identical to `Test`).
  - Per-class accuracy uses One-vs-Rest `(TP + TN) / N`, never sliced recall.
  - Keep label encoding mapping explicit (never assume alphabetical `LabelEncoder` order matches ordinal names).
- **No duplicate data sheets** and no unrelated stale model sheets left behind.
- **Standard workbook tabs:** Preserve `Data` (+ legend), `Columns`, `Benchmark`, `Split_Protocol`, preprocessing/VIF sheets, `KFold_Summary`, subsample info (if used), individual model sheets, `Run time` (real measured hardware & durations only), `Holdout_Test`, `Verification`, and Step 6 analysis tabs.
- **Excel lock error:** If `PermissionError` occurs writing `Data.xlsx`, ask the user to close the file rather than silently redirecting to temp copies.

## 4. Direct `openpyxl` Writes & Mandatory Post-Export Audit
- **Critical bug guard:** NEVER call `pandas.ExcelWriter(..., if_sheet_exists="replace")` multiple times on the same sheet — each call wipes earlier tables and leaves blank rows. Write multi-block sheets directly via `openpyxl` cell placement (or single-pass writes).
- Immediately **reopen `Data.xlsx`** and run a verification script confirming:
  - `A1` title, row count, column count, and non-empty cells across every required block on every sheet.
  - Independent metric reconciliation against saved raw predictions/CSVs within **`1e-12`** tolerance (log `PASS/FAIL` and max diff in the `Verification` sheet).
  - Active model coverage matches `research_state.json` exactly.

## Approval Gate
Deliver the verified `Data.xlsx` with the locked holdout summary table and `1e-12` reconciliation status. Confirm before moving to `step-06-postprocess-publish`.

## Detailed Reference
Read [references/excel_template_spec.md](references/excel_template_spec.md) before generating or updating `Data.xlsx` sheets.
