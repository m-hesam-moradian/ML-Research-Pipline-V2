# Excel Template & Layout Spec (Grounded in `Sample_Data.xlsx`)

## 1. Exact Pastel Color Palette (Bold Black Text, Never Dark-Navy Headers)
Verified directly from `Resources/templates/Sample_Data.xlsx` (`HGBC_POA` sheet) and repository exporters (`MultiClassificationModelToExcel.py`, `RegressionFunctionModelToExcel.py`):
- **Banner Title (`A1` merged header):** `#E1DFFF` (soft lavender)
- **Predictions (`y_real`, `y_pred`, `row_id`, `Fold`, probability):** `#C5D9F1` (pastel blue)
- **Parameters / Values:** `#F2DCDB` (pastel rose)
- **Metrics Summary Table (`Set`, metrics):** `#EBF1DE` (pastel green)
- **ROC / REC Curve Block:** `#DCE6F1` (light steel blue)
- **Error / Convergence History Block:** `#FFF2CC` (pastel yellow)
- **Separated Partitions:** Train `#D9E1F2`, Test `#FCE4D6`, Validation `#E2EFDA`
- **Reviewer-changed / nominated highlight:** Solid yellow `#FFFF00`
- **Borders:** Thin black border on header rows; `#D3D3D3` light gray on data gridlines.
- **Typography:** Bold black text on all headers (never white-on-navy custom themes).

## 2. Standard Workbook Sheet Inventory (`Sample_Data.xlsx`)
Preserve raw data and legend; add sheets progressively as stages finish:
- Core & split: `Data`, `Columns` / `Encoding_Mapping`, `Benchmark`, `Split_Protocol`, `Train_Data` (or `Subsample_Info` + `Train_Subsample_Data`), `Test_Data`, `CV_Folds`, `VIF_Summary` / `Fold_Preprocessing_Log`, `KFold_Summary`
- Model sheets: one sheet per active baseline and hybrid model (plus ensemble/stacking if approved) — **no stale/removed model sheets**
- Roll-up & holdout: `Run time` (measured hardware & durations only), `Data_Quality`, `Holdout_Test`, `Verification` (`1e-12` audit)
- Post-processing (per active task): `Wilcoxon_Test` (+ Holm-Bonferroni), `Sensitivity_FAST_ANOVA` / `SHAP`, `MCS_Uncertainty` / `Bootstrap_CI`, `Brier_Decomposition` / `Entropy_Summary`

## 3. Side-by-Side Model Sheet Layout
From `HGBC_POA` / exporter scripts:
- **Row 1:** `#E1DFFF` banner (`<MODEL> | <protocol summary>`).
- **Columns A–E:** `y_real`, `y_pred`, `row_id`, `Fold`, probability (or residual/error for regression). For very large datasets (`>100k` rows), cap display rows (e.g., 5,000 sampled rows with note) while computing **all metrics on 100% of full rows**.
- **Columns G–H:** `parameters` / `values` (exact same optimizer-facing parameter list for baseline and hybrids).
- **Columns J+:** Metrics block (`Out-of-fold`, `Train mean`, `Train SD`, `Val mean`, `Val SD`, `All`, `Train`, `Test`, etc.) + Test-only Confusion Matrix (classification) or REC curve (regression) + 200-gen convergence history (`generation`, `best_val_*`, `iter_val_*`, `mean_val_*`, params, `elapsed_s`) for hybrids.

## 4. Direct `openpyxl` Write Guard & Reopen Audit
- **Critical bug guard:** NEVER call `pandas.ExcelWriter(..., if_sheet_exists="replace")` multiple times on the same sheet — each call erases previous tables and leaves blank rows at the top. Always write multi-block sheets directly via `openpyxl` cell placement (or single-pass write).
- **Mandatory reopen check after every export:**
  1. Verify `A1` is non-empty and matches the expected block title.
  2. Verify `max_row`, `max_column`, and non-empty cells across every table block.
  3. Verify `Test` metrics match saved raw holdout predictions within `1e-12` (and match Confusion Matrix diagonal for classification).
  4. Verify `All` sits strictly between `Train` and `Test` (weighted composition), never copied from `Test`.
  5. On `PermissionError`, stop and ask the user to close Excel rather than writing to a shadow copy.

## 5. Exact Cell-Coordinate Map (Classification — Verified From `HGBC` / `HGBC_POA`)
- `A1:W1` (`#E1DFFF` bold banner): `<SHEET> | Five-fold cross-validation | <Positive Class Definition>`
- `A2:E*` (`#C5D9F1`): `y_real`, `y_pred`, `row_id`, `Fold`, `P(<positive class>)` (row-level out-of-fold predictions)
- `F`: blank spacer column (`width=3`)
- `G2:H5` (`#F2DCDB`): `parameters` / `values`
- `G10:H12` (`#F2DCDB`): `Class` / `Meaning`
- `I`: blank spacer column (`width=3`)
- `J2:W7` (`#EBF1DE`): Summary metrics (`Set`: `Out-of-fold`, `Train mean`, `Train SD`, `Validation mean`, `Validation SD`; `N`, `Accuracy`, `Precision`, `Recall`, `F1`, `MCC`, `Kappa`, `Class-Wise Error`, `Specificity`, `Informedness`, `Markedness`, `AUC`, `Brier Score`)
- `J10:V20` (`#EBF1DE` header, `#D9E1F2` Train / `#E2EFDA` Val): Per-fold metrics (`Fold`, `Set`, `N`, `Accuracy`, `Precision`, `Recall`, `F1`, `AUC`, `MCC`, `TP`, `FN`, `FP`, `TN`)
- `J22:J24`: 3-line methodology note (italic gray; states test holdout is unscored on CV sheets)
- `J26:P31` (`#EBF1DE`): Overfitting gap table (`Fold`, `Train accuracy`, `CV accuracy`, `accuracy gap (pp)`, `Train F1`, `CV F1`, `F1 gap (pp)`)
- `J34:Q234` (`#FFF2CC`, hybrid sheets only): 200-generation convergence history (`Generation`, `Best Val F1`, `Iter Val F1`, `Mean Val F1`, tuned params, `Elapsed (s)`)
