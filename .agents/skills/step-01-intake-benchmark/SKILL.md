---
name: step-01-intake-benchmark
description: Step 1 skill dispatched by ml-operator for clean-slate intake, raw dataset audit, 20-model plus original-model diagnostic benchmark, 0.70-0.98 dataset/model eligibility screening, and leakage/signal checks.
---
# Step 01 — Intake, Benchmark & Eligibility Screening

## 1. Clean Slate & Raw Intake
1. Remove any stale `Data.xlsx`, `data/splits`, `output/`, and old run artifacts when starting a new dataset (never delete other projects' folders).
2. Copy the raw dataset to `task/<id>/data/source.xlsx` and `task/<id>/Data.xlsx` (preserving the raw `Data` sheet and any label/column legend).
3. Record column roles in a `Columns` sheet:
   - **Mandatory Early ID / Metadata Removal (Permanent):** Immediately identify and **remove** all non-predictive identifiers/metadata (`ID`, `FlowID`, row index, UUID, seeds, raw IP addresses/topology tags, serial numbers, or target-leaking timestamps) from the predictor matrix **at the very beginning** — before running `benchmark.py` or any modeling — to prevent memorization and data leakage. Record every removed column and reason in the `Columns` sheet.
   - Numeric predictors, categorical predictors, exact target column, and detected task type (`Regression`, `Binary Classification`, or `MultiClass`).
   - Data quality counts: exact duplicates, missing values per column, zero/extreme target counts, and class/group/time structure.

## 2. Diagnostic Benchmark (`benchmark.py`)
1. Configure `benchmark.py` with a portable/inline Excel path (so it runs directly via VS Code Run button).
2. Choose a **structure-appropriate diagnostic screening split** (chronological for time-ordered data, group-based for repeated entities/seeds, stratified/random for IID data) and briefly state **what it split on and why it makes academic sense**. Note explicitly that this Step 1 split is for **diagnostic screening only**; the official initial Train/Test split is finalized and locked in `step-02-split-flowchart`.
3. Run the 20-model default-parameter comparison panel **plus every main model named in the previous article, task definition, or owner prompt** on that screening split.
4. Save the full report directly as the `Benchmark` sheet inside `task/<id>/Data.xlsx` (columns: `Model`, `Source` [original vs. panel], `Split`, `Train Score`, `Test Score`, `Signed Gap (Train − Test)`, primary/secondary metrics, `Fit Time (s)`, `Eligible`, `Reason / Status`).
5. **Apply 3-Color Row Highlighting** (permanent rule below).
6. **If an original/nominated model fails or is skipped** (e.g., `LinAlgError` / singular covariance from OHE collinearity or constant-inclass feature):
   - Never leave its row blank or drop it silently.
   - Diagnose the exact cause, test a minimal regularization fix (e.g., small `reg_param`), log it in `Status`, and keep the row visible.
7. Flag scale-sensitive collapses clearly in notes when unscaled features/targets dominate defaults.

## 3. Mandatory `0.70 – 0.98` Screening & Original-First Selection Rule
Apply this exact screening gate to decide whether the dataset works and which models are kept:
- **Screening metric:** Held-out benchmark **Test `R²`** (regression) or **Test `F1`** (classification — explicitly record `binary` + `pos_label`, or `macro` for multiclass).
- **Eligible score band:** **`0.70 ≤ Test Score ≤ 0.98`** (inclusive, evaluated at full stored precision).
- **`Train = 1.0` exclusion rule:** Any model with an exact **training score of `1.0`** MUST be flagged for **overfitting / leakage review** and **excluded from automatic selection** — never silently accepted just because its test score looks good. Also flag large Train–Test gaps (`> 10 pp`) even when `Train < 1.0`.
- **Priority = Original / Previous Models FIRST:**
  1. Check every original model first. **Keep** every original model that is eligible (`0.70 ≤ Test ≤ 0.98`, `Train < 1.0`, no leakage).
  2. **Replace ONLY** the original model slots that fail, fall outside `0.70–0.98`, or overfit (`Train = 1.0` or excessive gap).
  3. Fill only those open slots from the highest-quality **eligible** alternatives in the benchmark panel to match the required model count.
  4. Record an explicit **Original → Proposed mapping** with the exact reason for every retained or substituted slot.
- **Dataset Go / No-Go:**
  - If enough eligible models exist to fill the required count → recommend **`PROCEED`**.
  - If **too few** models qualify → report the shortfall clearly and recommend **`CHANGE DATASET`** (do not proceed to splitting).

## 4. Mandatory Leakage & Signal Audit
Never rely on Pearson correlation alone:
- **Exact formula / threshold leakage:** Check if a shallow decision tree (`max_depth=3`) or small feature combination reproduces the target at `~1.00`.
- **High-correlation proxy ("when-known") check:** If one feature dominates (`|r| >= 0.80`), run a quick **with vs. without** check and ask whether it is genuinely known at prediction time.
- **Low-signal / pure-noise check:** If best Test score hovers near dummy/0 while trees memorize noise, issue a **`LOW SIGNAL WARNING`**.
- **Metric-trap check:** Flag exact zeros or huge subgroup scale differences that distort raw global MAPE.

## 5. Pearson Correlation Matrix (When Requested)
- Document included/excluded numeric columns explicitly and highlight near-collinear pairs (`|r| > 0.90`).
- Save matrix to `Data.xlsx` and export dual 300 DPI PNG + editable SVG (`Times New Roman`, zero internal title) + raw `.csv` beside it.

## Return to `ml-operator`
Return: `Data.xlsx` path, dataset/target summary, screening split basis + academic rationale, metric convention, full `Benchmark` table, leakage/signal flags, **Retained vs. Replaced model mapping**, required vs. qualifying count, and `PROCEED` vs. `CHANGE DATASET` recommendation. End this dispatch here — do not start locking splits or preprocessing.

## Detailed Reference
Read [references/benchmark_and_leakage_checklist.md](references/benchmark_and_leakage_checklist.md) before running `benchmark.py` or issuing the leakage/signal verdict.

## 3-Color Benchmark Row Highlighting Rule (Permanent)
- **Green (`#C6EFCE`, bold black text)** = **Selected models** for the active project. **Green overrides Yellow** when a selected model is the same as a previous/original model.
- **Yellow (`#FFFF00`, bold black text)** = **Previous / original models** that are NOT selected (e.g., replaced).
- **Red (`#FFC7CE`, bold dark text)** = **Disqualified models** (out of `0.70–0.98` range, `Train = 1.0`, excessive overfitting gap `> 10 pp`, or failed/error).

## Figure + Raw CSV Pairing Rule (Permanent)
Every generated figure (including the Pearson correlation matrix) MUST be saved with **Times New Roman** font (disclose fallback if unavailable), **300 DPI PNG + editable SVG (`svg.fonttype='none'`)**, **zero internal title**, AND its **raw underlying `.csv` data file saved right next to it** in the same folder.
