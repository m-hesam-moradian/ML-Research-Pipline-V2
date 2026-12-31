---
name: step-02-split-flowchart
description: Step 2 skill for designing and justifying a leakage-free holdout-first split, optional heavy-dataset tuning subsample, visible Excel split sheets, and clean pure-vector SVG flowcharts.
---
# Step 02 — Split Design, Tuning Subsample & Flowcharts

## 1. Holdout-First Rule (Zero Leakage)
- **Reuse verified pre-supplied splits first (Permanent):** If the dataset package already includes a leakage-free outer Train/Test split, fixed CV folds, or documented preprocessing, **verify zero overlap (people/groups/IDs/targets) and continue directly from those supplied splits** — do **NOT** re-split from scratch unless the supplied split fails leakage verification or the owner requests a new split.
- **Step 2 is where the initial Train/Test split is officially finalized and locked** (Step 1's split is only a temporary diagnostic screening check for the `0.70–0.98` benchmark gate).
- **The outer holdout split happens FIRST on the raw dataset** — *before* deduplication, imputation, encoding, scaling, outlier handling, feature selection, or resampling.
- Never use the legacy "Best Fold" selection rule for `Test_Data`.
- Never inspect or use holdout metrics to choose features, splits, hyperparameters, or preprocessing.
- Record task review artifacts: `task_original.md`, `task_revised.md`, `task_changes.md`, and `split_protocol.md`.

## 2. Dynamic, Academically Justified First-Split Rule
Never hardcode one split type (such as random or chronological) across projects. Select both the **outer holdout** and **5-fold inner CV** dynamically from the actual data structure and real-world deployment target:
- **Mandatory Early ID / Metadata Removal (Permanent):** Remove raw IDs, row indices, UUIDs, seeds, serial/IP identifiers, and non-predictive metadata **at the very beginning** before any splitting/preprocessing/modeling (keep them only as read-only audit keys if needed for overlap checks, never as model inputs).
- **Time-ordered / forecasting / temporal monitoring data (Permanent):** **Chronological holdout** (train on earlier period, test on later unseen period) + **mandatory expanding-window (forward-chaining) 5-fold CV** (`TimeSeriesSplit` style, where the training window gradually grows forward in time and each validation fold is the next strictly unseen future block; add optional purge gap when lagged/window features overlap). *Academic rationale:* never shuffle time-series data; expanding windows prevent future-to-past leakage from temporal autocorrelation and simulate real-world deployment where models train on accumulating history.
- **Repeated entities / simulation trajectories / multi-seed / multi-site runs:** **Group holdout** (hold out unseen entity/seed/group IDs) + 5-fold `GroupKFold` / `StratifiedGroupKFold`. *Academic rationale:* prevents adjacent correlated rows or identical specimens/runs from appearing in both train and test.
- **Independent classification rows (IID):** **Stratified 80/20 holdout** + 5-fold `StratifiedKFold` (combining key metadata strata when cell counts permit). *Academic rationale:* preserves class balance and prevents small-class variance across splits when no temporal or group dependence exists.
- **Independent regression rows (IID):** **Random 80/20 holdout** (or quantile/metadata-stratified when skewed) + 5-fold `KFold` / `StratifiedKFold`. *Academic rationale:* provides an unbiased i.i.d. estimate of out-of-sample error when observations are exchangeable.
- **Hybrid / multi-structure data (e.g., spatial + temporal):** Split on the **dominant leakage axis** first (usually time or group) and document the secondary axis as a limitation or additional stress test.

### Mandatory Split-Justification Record (Every Project)
In `split_protocol.md`, the `Split_Protocol` sheet of `Data.xlsx`, and the Step 2 summary shown to the owner, ALWAYS state all 4 items explicitly:
1. **What it split on** (exact axis/column: e.g., timestamp, group ID, target stratum, or random seed).
2. **Exact boundary & counts** (ratio, cutoff date/IDs, exact Train vs. Test row counts, and target/class distribution in each split).
3. **Why it is academically defensible** (what real-world deployment setting it simulates and why naive random splitting would fail or leak here).
4. **Known limitation / assumption** (e.g., seasonal/distribution shift in chronological splits, or reduced effective group count in group splits).

## 3. Dynamic Heavy-Dataset Rule (Tuning Subsample)
When the full training pool exceeds **`> 30,000` rows** (exact permanent threshold):
1. Select a **structure-preserving 10% tuning subsample** (preserving 100% of groups/classes/seeds via stratified, evenly spaced, or group-preserving thinning) **after** the outer holdout split and **before** preprocessing and inner 5-fold partitioning.
2. Verify and log representation fidelity (100% of groups/classes/seeds preserved, target mean & SD compared against the full training pool).
3. Record exact row IDs, selection rule/seed, requested vs. realized fraction, and full-pool vs. tuning-pool counts.
4. Clearly separate the two phases in `Data.xlsx` and the flowchart:
   - **Tuning pool (10%):** used for 5-fold CV and metaheuristic hyperparameter search.
   - **One-time full-development refit (100%):** locked hyperparameters retrained once on 100% of the development pool before single-pass evaluation on the locked holdout.
- **If `<= 30,000` rows:** run optimization directly on **100% of the development pool** (no subsampling).

## 4. Visible First-Step Split Sheets in `Data.xlsx`
Even when splits are persisted on disk (`.csv`/`.parquet`), ALWAYS write visible summary/partition sheets into `Data.xlsx`:
- `Split_Protocol` (split basis, exact boundary/counts, overlap audit, academic rationale, and limitations).
- `Train_Data` (or `Subsample_Info` + `Train_Subsample_Data` when subsampled) and locked `Test_Data` (feasible size or manifest + row IDs).
- Run structural overlap audit: 0 row/group/seed overlap between dev and holdout (and note any exact raw duplicate rows across dev/holdout as read-only metadata without touching the holdout).

## 5. Pure-Vector SVG Flowcharts (`flowchart_main.svg` & `flowchart_corrected.svg`)
Never rely on cramped matplotlib box plots when clean diagrams are needed. Generate pure vector SVG XML (+ 300 DPI PNG export when tools allow):
- Live, editable `Times New Roman` `<text>` elements (no flattened path outlines).
- Orthogonal 90° connectors with uniform arrowheads and clean pill badges (no overlapping lines or clipped text).
- **Zero internal titles** on the figure canvas.
- **NO specific Figure/Table placement labels inside the flowchart** (never write "Fig. 3 here" or "Table 2 here"; keep placement mapping inside the Revision Guide).
- Show the original brief separately (`flowchart_main.svg`) from the revised leakage-free protocol (`flowchart_corrected.svg`), including the locked holdout branch, tuning subsample branch (if used), 5 fold branches, approval gates, and accurate stage status badges.

## Approval Gate
Present `split_protocol.md`, visible split summary (with the 4-item academic justification), and both clean flowcharts. **STOP** and wait for explicit owner approval before calling `step-03-preprocess-baselines`.

## Figure + Raw CSV Pairing Rule (Permanent)
Whenever a figure or visual chart is generated, save its **raw underlying `.csv` file right next to the PNG/SVG** in the same directory.

## Running Deviations & Decisions Log (Permanent)
Always append the chosen outer split basis, exact boundary/counts, academic justification, known limitation, and any heavy-dataset 10% tuning subsample decision to `task/<id>/deviations_and_decisions.md` so Step 6 includes them in the final Word report beside the updated task definition.
