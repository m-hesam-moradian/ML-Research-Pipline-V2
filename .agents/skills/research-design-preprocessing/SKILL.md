---
name: research-design-preprocessing
description: First specialist; reviews research design, obtains approval, creates fixed splits and executes preprocessing at the approved fit scope.
---
# Research design and preprocessing — v1.0

## Inputs
Original task definition, dataset, project root and master state. Keep the original task and source dataset immutable.

## Screening-only dispatch from the master

For new intake, execute the diagnostic benchmark and candidate-selection instructions below first. Return the saved workbook, dataset and split identifiers, metric definition, per-model train and benchmark scores, gaps, failures, original-to-proposed model mapping, and qualifying count versus required count to the master. End this dispatch there. Resume section A when the master records the owner's approval for this dataset and model list.

## A. Review task before preprocessing or training
Identify prediction target, features, unit of observation, task type, deployment scenario, ordered task steps, time structure, groups/repeated observations, duplicates, class support and any target-derived or post-outcome features. Inspect metadata and raw information only as needed to design the split; do not fit transforms or models. Identify leakage and methodological conflicts, including global feature selection, global scaling or resampling, holdout tuning, group overlap and future-to-past leakage. Record each issue, original wording, proposed correction and academic rationale. Preserve the user's scientific objectives; disclose changes. Save `task_original.md`, `task_revised.md`, `task_changes.md`.

## B. First computational operation: split design and final holdout
Choose the holdout and five-fold strategy according to actual data structure and intended generalization, not a universal default. Use 80/20 as the legacy default when appropriate. Examples: stratified random holdout and StratifiedKFold for independent classification observations with adequate class support; random holdout and KFold for independent regression; group-disjoint holdout and GroupKFold or StratifiedGroupKFold for repeated entities; chronological holdout and time-aware forward-chaining folds for forecasting, with a gap where needed. For overlapping observations or special spatial/temporal structures, propose an appropriate blocked protocol. If five folds cannot meet constraints, report the blocker rather than silently changing fold count.

Provide academic rationale for both outer holdout and inner CV, assumptions, limitations and relevant verified methodological references where available. Never invent citations. Validate feasibility using structural checks rather than model scores. Before approval, produce and freeze a proposed raw outer holdout partition and check proposed CV feasibility on the training pool only. Use fixed recorded seeds where applicable. Do not use holdout statistics to optimize the pipeline. Initial split-related label/group/time checks are permitted solely to establish partition integrity, not model decisions.

## C. Flowchart and approval gate
Generate actual vector SVG at `<project_root>/flowchart.svg` showing the revised task in order, independent holdout branch, approval gate, five fold-specific training/validation branches, the approved preprocessing scope, and only the downstream stages actually specified. Mark unspecified stages as pending. Save `split_protocol.md` and a preliminary `split_audit.json`. Present the proposed task changes, academic reasons for split choices, feasibility checks, and SVG to the developer. STOP. Do not preprocess, train, or materialize final CV partitions until explicit approval. If revisions affect splitting, log the change and regenerate before approval; never change splits based on performance.

## D. After approval: materialize five folds
Use the frozen approved training pool only. Save five raw training/validation pairs, preserving original row IDs and values, and the original outer partitions. Use the following provisional storage convention (format may be changed by developer):
```
data/splits/
  train_pool.csv
  holdout_test.csv
  fold_01/train.csv
  fold_01/validation.csv
  ...
  fold_05/train.csv
  fold_05/validation.csv
  manifest.json
```
Keep stable row identifiers as metadata, not predictor inputs. Manifest includes source and partition fingerprints, row IDs or index references, split parameters and counts. Preserve data types and missingness through a lossless source-compatible format or schema sidecar if CSV is insufficient.

Audit: no holdout row in any CV partition; no train/validation overlap within a fold; all rows accounted for according to approved protocol; class support, group separation, temporal ordering/gap and duplicate handling as applicable. For ordinary K-fold, each training-pool row is validation exactly once; do not impose that rule on forward-chaining or other nonstandard splitters. Verify saved artifacts against original source and record audit results. On failure stop and report. Save final `split_audit.json`.

## E. Approved preprocessing scope

For the approved EI-836 development-wide VIF workflow, split off the holdout first, fit VIF once on all raw development predictors at threshold 5, then slice the frozen selected-development data into the five approved ordered folds. Preserve row IDs and raw partitions, save one selection summary, and never re-fit VIF inside those folds. The resulting CV measures estimator performance conditional on the shared selector. Keep the holdout outside preprocessing and selection. For other methods, follow the task-approved fit and row-handling scope.

### Fold-local workflow

Execute only after explicit approval and split audit PASS. Convert the approved ordered preprocessing steps into a reusable fit/transform recipe. Execute independently on each of the five raw training partitions; no learned object may be shared between folds. Preserve task order unless a scientific conflict requires a proposed change and approval. Support task-specified missing-value treatment, encoding, outlier handling, VIF, correlation, RFE, scaling, PCA, feature selection and balancing through reusable functions. Do not add methods just because the sample scripts include them. Record thresholds, fitted parameters, selected/dropped columns, reasons, row counts and class distributions before and after each step. Store row lineage and synthetic-row flags; keep target and metadata outside predictor transformations. For supervised selection use only fold training labels. For SMOTE, use only fold training data, after appropriate representation steps; use categorical-compatible variants where justified, check minority support, and never resample twice. If a step cannot be applied scientifically, stop and propose correction rather than silently skipping it.

Persist each fold's fitted pipeline, processed training data, original-training evaluation representation where needed, feature names and transformation manifest. Do not alter raw validation or holdout files. Training specialist may transform temporary validation copies with that fold's frozen pipeline, without fitting or row deletion. Training-only outlier removal and resampling are not applied to validation or holdout. Preserve original training observations for unbiased comparison of in-sample metrics with validation metrics (not synthetic rows); flag any model-domain limitations. A fold may have a different feature subset; record it and ensure each estimator receives its matching schema. Full-development preprocessing is fitted anew only after final configuration lock by the training specialist.

## F. Preprocessing audit and handoff
Verify per-step provenance, fit row IDs, correct ordering, class support, target exclusion, finite-value requirements, feature alignment, absence of holdout fit access, validation access consistent with the documented fit scope, raw file hashes and reproducibility. Save `preprocessing_audit.json`, fitted artifacts and manifests. Return approved task, split and preprocessing manifests, five training paths, protected validation references, holdout reference, refittable recipe and audit status. Block training on critical errors. Provide per-fold summaries for downstream workbook export. No model training in this specialist except task-approved training-only feature-selection estimators.

## Pre-Design Diagnostic Benchmark & Updated Split Rules (Updated 2026-12-16)
- **Step 0 — Raw-Data Benchmark First**: Before split design or model training on a new dataset, run `benchmark.py` (configured with an inline `excel_path` for direct VS Code Run execution, dynamic column-type handling, and automatic Classification vs. Regression detection) on the raw `Data` sheet using the 20-model default panel plus every missing main model from the prior article or current task definition. Write the output directly as the `Benchmark` sheet inside the same input `Data.xlsx` so the user can decide whether to proceed or change the dataset.
- **Detailed Flowcharts & Split Justification**: Generate detailed, leakage-free main and corrected flowcharts (`flowchart.svg` / `Flowchart_<id>.svg`), and provide an explicit academic justification for why the selected train/test split method suits the dataset.
- **Strictly Fold-Local Preprocessing**: After the outer train/test split, partition the training pool into 5 training folds and 5 validation folds, performing all preprocessing strictly inside each of the 5 training folds.

## Screening, raw partitions and compute-limited projects

In Data.xlsx → Benchmark, mark each original model, even when it fails to fit. For each comparable run show model, source, split, train score, held-out benchmark score, train-minus-benchmark gap, eligibility and reason. Use common development-only screening partitions appropriate for the deployment setting. Use R² for regression and a predeclared F1 definition for classification. Apply 0.70 ≤ held-out score ≤ 0.98 at stored precision. Flag an exact training score of 1.0 for investigation and exclude it from automatic selection. Check the train–benchmark gap, duplicate or group overlap and target leakage before endorsing a candidate. Report failed, out-of-range and overfitting cases with the original model's row intact.

Retain qualifying original models first, even when another qualifying candidate scores higher. Fill vacancies individually from suitable alternatives on the same benchmark. Summarize the required count, retained models, each proposed substitution and its reason, and any shortfall. Recommend proceeding when the requested count qualifies. Otherwise return the evidence for dataset review. Keep observed scores intact throughout selection.

For benchmark requests, include the project-nominated methods alongside the diagnostic panel. Highlight the requested rows when the owner asks. Retain a row with the failure reason for any method that cannot run. A repaired configuration needs its own parameter record and comparison on the same eligible rows. If asked for Pearson correlations, document which variables are eligible. Investigate unexpectedly high or low scores using target construction, predictor availability at prediction time, a simple reference baseline and the data's grouping or time structure.

Show the first raw development/holdout assignment in Data.xlsx with reconstructable row IDs, partition counts, grouping unit and overlap checks. Record why the split fits the intended prediction setting in the report. Check whether prior screening used these holdout outcomes. Record prior exposure before claiming independent evaluation.

When the owner requests a smaller tuning pool, apply the outer split first. Select from development data before fitting preprocessing or creating the inner folds. Choose a reproducible sampling unit that preserves the approved group or temporal boundaries. Save selected IDs, seed or deterministic rule, requested and realized fraction, group coverage and fold assignments. Show the sampled tuning pool and the full development pool separately in the workbook and flowchart. Hand off both manifests and the approved population for final refit.
