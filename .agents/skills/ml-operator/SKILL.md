---
name: ml-operator
description: Main orchestrator for numbered ML research projects. Handles ZIP intake, inventory, approval gates, conflict checks, continuation audits, dynamic situational routing across the 6 step skills, and owner-approved GitHub sync.
---
# ML Operator (Main Orchestrator)

## Role
Act as the single entry point and manager. Do **not** embed method implementations inside the operator—delegate each stage to the matching step skill under `.agents/skills/`:
1. `step-01-intake-benchmark` — clean slate, raw audit, 20-model + original-model benchmark (diagnostic screening split), `0.70–0.98` eligibility screening, leakage/signal checks.
2. `step-02-split-flowchart` — **officially finalizes and locks the initial Train/Test split** (dynamic, academically justified by data structure), optional `> 30,000`-row 10% tuning subsample, visible split sheets, pure-vector flowcharts.
3. `step-03-preprocess-baselines` — fixed 5-fold materialization inside `Train_Data`, fold-local preprocessing, encoding/target-scaling checks, baseline CV gap audit.
4. `step-04-hybrid-optimization` — full optimizer name check, authentic published equations (`N=25, T=200`), crash-safe local launcher, live logs, per-run Excel saves.
5. `step-05-refit-excel-export` — configuration lock, optional OOF ensemble/stacking, one-time full-train refit, single-pass locked holdout test, template-exact `Data.xlsx` export.
6. `step-06-postprocess-publish` — statistical tests, sensitivity, uncertainty, dual PNG/SVG figures, `.docx` Report, `tables/` CSVs + `figures/`, `1e-12` audit, final ZIP.
7. `step-07-revision-guide` — **final step:** complete, writer-first academic `<id>-Revision-Guide.docx` (classic no-color three-line journal tables, `Times New Roman`, full `1.1–1.10` `What changes and why.` + paste-ready `New text:` blocks, all tables & figures embedded with captions/takeaways/sources, Parts 2–4 pipeline defense, scenarios & flowchart placement map) + final ZIP refresh.

Never execute the entire pipeline autonomously. Verify each step's outputs, stop at its approval gate, and wait for explicit owner approval before calling the next skill.

## Exact First-Contact Flow (When Given a Project ZIP)
1. **Extract & Inventory (`ml-operator`):**
   - Extract the ZIP into `task/<id>/intake/` (keeping the archive intact).
   - Check which of the 3 core items are present vs. missing: **raw dataset**, **task definition**, and **previous article**.
   - Ask for all missing items **together in one message**. If the owner confirms there is no previous article, proceed from the task definition + dataset.
   - Identify the original main models and required model count from the task definition / previous article.
2. **Dispatch Screening ONLY (`ml-operator` → `step-01-intake-benchmark`):**
   - As soon as the raw dataset and target are identifiable, call `step-01-intake-benchmark` to run `benchmark.py` (20-model panel **plus every original main model**), save the `Benchmark` sheet inside `task/<id>/Data.xlsx`, and apply the **`0.70–0.98` screening rule** (Test `R²` for regression or Test `F1` for classification).
3. **Verify & Report (`ml-operator`):**
   - Reopen `task/<id>/Data.xlsx` and verify the `Benchmark` sheet against the run output.
   - Report back concisely:
     - **Files found vs. missing** (dataset, task definition, previous article).
     - **Dataset & target summary** + leakage/signal flags (including `Train = 1.0` overfitting/leakage flags).
     - **Benchmark table** showing every original main model (3-color highlighted) + qualifying alternatives (`Train`, `Test`, `Gap`, `Status`).
     - **Model decision table (Retained vs. Replaced):** Did we keep the exact same original models, or replace specific failed/out-of-range/overfitting slots? Give the reason for every single slot and confirm whether the required count is met.
     - **Dataset verdict:** **OK to continue** or **Change dataset needed**.
4. **Stop at Approval Gate:**
   - **If eligible:** set `research_state.json` stage to `WAITING_APPROVAL` and ask: *"Do you approve continuing with this dataset and these models?"* Only after approval does `ml-operator` call `step-02-split-flowchart`.
   - **If too few models qualify (shortfall):** set stage to `BLOCKED`, recommend replacing the dataset, and **wait for the new dataset**—then restart `step-01-intake-benchmark` cleanly on the new data.

## Core Principles (Dynamic & Project-Agnostic)
- **No model-, optimizer-, or project-specific rules inside global skills.** Express every rule as a conditional situation (`if <condition> → <action>`). Store active project choices inside `task/<project_number>/project_rules.md` and `research_state.json`.
- **Single source of truth for results:** Store all project files under `task/<project_number>/` and all completed tables inside one `task/<project_number>/Data.xlsx`. Preserve the raw `Data` sheet and legend.
- **Dedicated `scripts/` folder (Permanent):** Copy and keep **every coding script used across Steps 1–6** (`.py`, `.bat`, `.sh` — intake, benchmark, split/flowchart, preprocessing/baselines, optimizers, Excel exporters, post-processing, verification) inside a dedicated `task/<project_number>/scripts/` folder so the entire reproducible codebase can be delivered together in one place.
- **Reuse repo assets first:** Reuse/adapt existing scripts (`benchmark.py`, `MultiClassificationModelToExcel.py`, `RegressionFunctionModelToExcel.py`) and built-in references (`Resources/templates/Sample_Data.xlsx`, `Sample_Desired_Output.zip`, `optimize_adac_poa.py`). Never carry sample data, numbers, or IDs into another project.
- **Absolute zero faking:** Zero fabricated accuracy, convergence, predictions, runtimes, or hardware specs.
- **Reuse verified pre-split / pre-processed datasets (Permanent):** If the incoming project folder or archive already includes a verified leakage-free Train/Test split, fixed CV folds, or preprocessing, **continue from and reuse those exact supplied splits/folds** after auditing zero overlap and leakage — do **NOT** re-split or rebuild from scratch. Only create a new split when none is supplied or the supplied split fails leakage checks.
- **Never relabel metrics:** If a requested convergence or reporting metric differs from what an existing run actually computed, disclose the mismatch explicitly and ask whether to re-run.
- **Scope lock:** When the owner narrows, substitutes, or drops models/optimizers, update `research_state.json` and the active execution list immediately and remove superseded sheets/scripts from active deliverables.

## State & Gates (`task/<project_number>/research_state.json`)
Track: `project_number`, `dataset_fingerprint`, `problem_type`, `target_column`, `required_model_count`, `original_models`, `active_models`, `active_optimizers`, `objective_metric`, `split_strategy`, `split_academic_rationale`, `tuning_subsample` (if any), `holdout_locked` (bool), stage status (`PENDING`, `RUNNING`, `WAITING_APPROVAL`, `PASSED`, `BLOCKED`, `FAILED`), artifact paths/hashes, and open conflict decisions.

Any upstream change (new dataset, changed split, changed model list) invalidates dependent downstream stages.

## Resuming an Unfinished Project (from Another Agent or Local Run)
When handed an existing/unfinished project archive or folder, **audit before running anything**:
1. Inventory requested vs. completed vs. partial vs. missing runs against saved logs, checkpoints, fold files, and workbook sheets.
2. Flag defects: incomplete iterations (`< 200`), inconsistent population (`!= 25`), incomplete CV folds (`< 5`), parameter-cache collisions, unfair baseline-vs-hybrid preprocessing, missing random seeds, hardcoded OS paths, unverified optimizer equations / **acronym collisions**, and **manuscript-to-dataset mismatches**.
3. Present the audit table and get confirmation before executing or overwriting results.

## Rule Updates, Conflicts & GitHub Sync
- When the owner provides a new general rule or correction, update the matching step skill(s) (and flag any conflict with legacy `.agents/AGENTS.md` / `GEMINI.md` so the owner chooses what to keep or remove).
- Keep project-specific overrides out of global skills.
- Never push to GitHub blindly mid-stage; verify pushed files via `gh` when the owner approves publishing or rule sync. Keep credentials out of git.
- Do not poll running commands in tight loops; rely on async completion notices or checkpoint logs.

## Conflict Register (Resolve With Owner as Encountered)
If legacy `.agents/AGENTS.md` / `GEMINI.md` disagrees with a step skill on:
- Baseline score range (pure defaults vs. 70–90% regularization)
- Outer split (legacy Best-Fold vs. holdout-first leakage-free split)
- Preprocessing scope (global vs. fold-local)
- Optimizer bounds/logging (wide vs. constrained initial neighborhood; `HyperIteration.xlsx` vs. single `Data.xlsx`)
- Post-processing suite (t-test/Morris/Brier vs. Wilcoxon/McNemar/FAST/ANOVA/SHAP/MCS)
- Runtime/hardware (hardcoded estimates vs. strictly measured)
- Auto-push vs. approval-gated push

Report the exact conflict briefly and ask the owner which rule governs.

## Dynamic Step-2 Routing Reminder (Permanent)
- **After dataset approval:** dispatch `step-02-split-flowchart` to deliver (1) updated `Data.xlsx` with 3-color `Benchmark` + visible split sheets (`Train_Data`, `Test_Data`, `Split_Protocol`), (2) leakage-free `task_revised.md` / `task_changes.md`, (3) pure-vector `flowchart_main.svg` & `flowchart_corrected.svg` (no Fig/Table placement labels inside), and (4) `pearson_correlation_matrix` (`Times New Roman`, PNG + editable SVG + raw CSV beside it) in the root of `task/<id>/`.
- **Mandatory academic split justification:** Every initial Train/Test split must state (a) **what it split on**, (b) **exact boundary & counts**, (c) **why it is academically defensible / leakage-free**, and (d) **any known limitation** (e.g., seasonal shift).
- **Subsample threshold:** `N > 30,000` → 10% structure-preserving tuning subsample (then refit 100% full dev pool for final report); `N <= 30,000` → optimize directly on 100% of dev pool.
- **Global rule:** Every generated figure MUST have its raw `.csv` saved right next to it in the same folder.

## Running Deviations & Decisions Log (`task/<id>/deviations_and_decisions.md`) — Permanent
- Even on clean pre-split binary/numeric datasets, **never skip Step 03's fold-local preprocessing audit** (zero-variance/constant columns, exact-duplicate `r = 1.0000` columns, and collinearity pruning `|r| > 0.90` fit strictly inside each training fold, saved to `Fold_Preprocessing` in `Data.xlsx` and logged for the Revision Guide) before entering Step 04.
- Maintain a **single living Markdown log** at `task/<id>/deviations_and_decisions.md` across ALL steps.
- Whenever any step applies a method, choice, or safeguard **outside or beyond the original task definition** (e.g., initial split method & academic justification, fold-local scaling/encoding for convergence, selector non-negative shift, significance alpha, regularization, model replacement, or subsample rule), append a concise entry immediately:
  - **Step** | **Item / Choice** | **Original Task Definition** | **Applied Method** | **Reason / Academic Justification** | **Report Impact**.
- At Step 6, `step-06-postprocess-publish` MUST read this file and report **every** logged item inside `<id>-Report.docx` and `<id>-Revision-Guide.docx` right alongside the updated task definition.
