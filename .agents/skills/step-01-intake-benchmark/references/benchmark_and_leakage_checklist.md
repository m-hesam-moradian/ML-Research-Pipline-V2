# Benchmark & Leakage Screening Checklist (Grounded in `benchmark.py`)

## 1. Script Contract (`benchmark.py`)
- Set an inline `excel_path`, `sheet_name = "Data"`, `bench_sheet = "Benchmark"`, `target_column`, `task_type = "auto"`, `seed = 42` so the script runs directly from the VS Code Run button.
- Auto-detect task type:
  - Non-numeric or boolean target → `classification`.
  - Integer-like target with `n_unique <= 10` (or `<= 20` and `< 5%` of rows) → `classification`; otherwise `regression`.
- Exclude ID/seed/timestamp metadata columns from predictors (`Columns` sheet documents excluded vs. numeric vs. categorical roles).
- Use the standard 20-model panel **plus every model nominated by the task definition, prior article, or owner**.
- Classification metrics: `Accuracy`, `Precision`, `Recall`, `F1` (`binary` with declared `pos_label` or `macro` for multiclass), `AUC` (binary), `MCC`, `Train F1`, `F1 Gap (pp)`, `Fit Time (s)`, `Status`.
- Regression metrics: `R²`, `RMSE`, `MAE`, `MAPE (%)` (non-zero target rows only), `Train R²`, `R² Gap (pp)`, `Fit Time (s)`, `Status`.

## 2. Highlighting & Failed-Model Protocol
- **Nominated rows:** Fill solid yellow (`#FFFF00`) when requested by the owner.
- **Skipped / failed nominated model (e.g., `LinAlgError`):**
  1. Never leave the row empty or drop it silently.
  2. Check two common root causes:
     - Full one-hot encoding collinearity (`drop=None` makes dummy sums = 1 → rank-deficient covariance).
     - Constant feature inside at least one target class (`std = 0` inside class slice).
  3. Test a minimal regularization/shrinkage fix (e.g., `reg_param=0.01`), record the exact setting in `Status`, and report both cause and fix in the diagnostics block.

## 3. Leakage, Signal & Metric-Trap Tests
Run **all** of these before recommending a dataset:
1. **Exact formula / threshold check (never rely on Pearson alone):**
   - Fit a shallow decision tree (`max_depth=3`) on raw numeric inputs; check if accuracy/R² hits `~1.00`.
   - Check for deterministic arithmetic rules (e.g., `A + B > C`) or zero class overlap on a small feature combination.
2. **High-correlation proxy / "when-known" ablation:**
   - If a single predictor dominates correlation (`|r| >= 0.80`), compare a fast tree/ensemble **with vs. without** that predictor.
   - Ask the owner whether that feature is genuinely available at prediction time (valid surrogate) or a post-outcome / baseline copy (problem-framing leakage).
3. **Perfect train score flag:** Any `Train = 1.0` triggers overfitting/leakage review and is excluded from automatic model substitution.
4. **Low-signal / noise check:**
   - Classification: best Test F1 within `+0.05` of majority-class baseline → `LOW SIGNAL WARNING`.
   - Regression: best Test R² near `<= 0.0` (indistinguishable from dummy mean) while trees memorize training noise (`Train R² > 0.80`) → `LOW SIGNAL WARNING` (recommend switching datasets).
5. **Metric-trap checks:**
   - Target has exact zeros or spans orders of magnitude across subgroups → raw global MAPE explodes; recommend `RMSE`, `R²`, `MAE`, `sMAPE`, or subgroup MAPE.
   - Huge raw feature/target magnitudes causing linear/kernel/neural/quantile defaults to collapse toward dummy → note clearly as **scale sensitivity**, not necessarily bad data.

## 3-Color Benchmark Row Highlighting & Root Delivery (Permanent)
- **Green (`#C6EFCE`, bold black text):** Selected models (**overrides Yellow** when selected model matches an original/previous model).
- **Yellow (`#FFFF00`, bold black text):** Original/previous models NOT selected (e.g., replaced).
- **Red (`#FFC7CE`, bold dark text `#9C0006`):** Out-of-range (`< 0.70` or `> 0.98`), `Train = 1.0`, excessive overfitting gap (`> 10 pp`), or failed/error models.
- Always include a color legend row above the `Benchmark` header and save every figure's raw `.csv` right beside its `.png`/`.svg`.
