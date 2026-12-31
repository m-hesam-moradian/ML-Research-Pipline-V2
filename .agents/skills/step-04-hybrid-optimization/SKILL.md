---
name: step-04-hybrid-optimization
description: Step 4 skill for authentic published metaheuristic optimization (N=25, T=200), honest convergence logging, crash-safe checkpointing, portable local run_all launchers, and incremental per-optimizer Excel saves.
---
# Step 04 — Hybrid Metaheuristic Optimization

## 1. Pre-Flight Verification (Mandatory Before Coding)
- **Abbreviation check:** If the task gives only an optimizer acronym, **ask the owner for the exact full published algorithm name** before writing code (multiple algorithms often share the same acronym).
- **Authentic published equations only:** Search for and implement the genuine published mathematical equations for each optimizer — never copy broken/generic legacy scripts verbatim without verifying their equations.
- **Single-model baseline sheets first (permanent):** Before running hybrid optimizers, confirm that every approved standalone single baseline model (`<MODEL>`) has already been executed on the 5 fixed folds and saved as its own dedicated pastel `ToExcel`-layout sheet inside `Data.xlsx` (so `MLR`, `ADAC`, etc. appear right alongside `MLR_MAOA`, `MLR_SDOA`, etc.). Never skip or wrap away single-model sheets.
- **Exact scope lock:** Generate scripts **only** for the currently approved model–optimizer pairs. Delete or exclude superseded/removed pair scripts from active launchers.
- **Consistent parameter block:** Share the exact same optimizer-facing hyperparameters between each baseline and its hybrid variants (typically 3 tunable parameters whose baseline values sit legally inside `[LB, UB]`).

## 2. Optimization Protocol (`Resources/templates/optimize_adac_poa.py`)
- **Population & generations:** Exactly **N = 25** population members × **T = 200** evaluated generations (Gen 1 includes initialization).
- **Baseline-centered initialization & gradual convergence:**
  - Seed `population[0]` with the exact approved baseline parameters.
  - Slightly constrain the initial search neighborhood around the baseline so exploration progresses gradually rather than jumping to an extreme corner on generation 1.
- **Precision:** Use **4-decimal float precision** for continuous parameters (e.g., `learning_rate`) and typed/rounded bounds for integers/categoricals.
- **Isolated exact caching:** Cache evaluations strictly within a single run using canonical rounded parameters + fold/preprocessing identity + seed. Never share caches across runs or let distinct configurations collide.
- **Per-generation authentic logging:** Log **both** each generation's own best evaluated parameters & validation score (`iter_val_score`, changing across iterations — not repeating the frozen global best) **and** the global best-so-far (`best_val_score`), plus mean population score, diversity/unique evals, cache hits, and elapsed time.
- **Single objective consistency:** Optimize the approved CV objective across all 5 fixed folds. Never touch holdout rows or labels.

## 3. Honest Plateau & Flat-Curve Handling
- **Never fake, smooth, delay, or force convergence curves.**
- If an optimizer genuinely ties its baseline with a flat curve (e.g., the model's only continuous parameter is already a boundary optimum):
  1. Diagnose and report the exact mathematical reason honestly.
  2. Offer optional **real, legitimate** pipeline/basis hyperparameters (e.g., spline/basis expansion parameters alongside regularization) and only re-run if the owner explicitly approves.

## 4. Crash-Safe Local Packaging & Clean Logs
Always build portable scripts using relative paths (no hardcoded `C:\...` drive paths):
- **Ordered launchers:** `run_all.bat` (Windows) + `run_all.sh` (Linux/macOS) — and `run_rest.bat` / `run_rest.sh` when resuming partially finished work.
- **Interpreter & dependency pre-check:** Check available Python versions and prebuilt wheels before starting expensive fits (e.g., note when a newer Python version lacks binary wheels for compiled packages and instruct using a compatible installed version such as `py -3.12` / `3.13`).
- **Clean live `.log` files (Standard Format — Permanent):** Suppress noisy third-party convergence/deprecation warning clutter in the live terminal progress files while flushing every completed generation immediately to `logs/<MODEL>_<OPT>.log` in this exact single-line scannable format:
  ```text
  [<MODEL>_<OPT>] Started (N=25, T=200, algo=<OPT>, seed=<SEED>)
  Gen   1/200 | Best=0.7094 | Iter=0.7094 | Mean=0.6981 | {'param1': v1, 'param2': v2, 'param3': v3} | cache=25 | 33.4s
  ```
  - Always include: zero-padded generation `Gen {g:3d}/{T}`, `Best` (global best-so-far), `Iter` (generation's own best evaluated candidate), `Mean` (population mean), exact decoded hyperparameter dictionary, `cache` size (unique evaluations so far), and cumulative wall-clock seconds (`{elapsed:.1f}s`).
- **Checkpointing:** Persist pickle/JSON checkpoints regularly (e.g., every 10–20 generations) so interrupted runs resume cleanly without losing progress.
- **Incremental saving (critical):** Write and verify each optimizer's sheet inside `task/<id>/Data.xlsx` **immediately when that optimizer finishes** — never wait until all optimizers finish at the end.

## Approval Gate
Report the completed run table (baseline vs. hybrids, unique `best`/`iter` counts, deltas, wall times, flat-curve diagnoses if any) and verify all checkpoints/logs. **STOP** for review before `step-05-refit-excel-export` (or provide the runnable ZIP if the owner executes locally).

## Detailed Reference
Read [references/optimizer_template_spec.md](references/optimizer_template_spec.md) before writing any optimizer script or `run_all.bat` / `run_all.sh` launcher.

## References-First Acronym Verification (Permanent)
Before flagging an optimizer name/acronym as missing or ambiguous, **search the prior manuscript's References section and intake documents first** to catch legitimate brand-new published papers (e.g., PMC / *Scientific Reports*) that exact-quote web searches may miss. Record the verified DOI/citation in `task/<id>/deviations_and_decisions.md`.

## Exact `ToExcel` Sheet Layout Rule (Permanent)
- **Never write a simplified custom optimizer table inside `Data.xlsx`.**
- Every single-model sheet AND every hybrid optimizer sheet MUST follow the **exact layout, pastel palette, and section blocks of `MultiClassificationModelToExcel.py` / `RegressionFunctionModelToExcel.py` (`Resources/templates/Sample_Data.xlsx`)**:
  - `A1:W1` banner (`#E1DFFF`), `A2:E*` row-level out-of-fold predictions (`#C5D9F1`), `G2:H*` parameters & class meaning (`#F2DCDB`), `J2:W7` summary metrics (`Out-of-fold`, `Train mean/SD`, `Validation mean/SD`, `#EBF1DE`), `J10:V20` per-fold Train/Val breakdown (`TP, FN, FP, TN`), `J22:J24` notes, `J26:P31` Train-vs-CV accuracy/F1 gap (pp), and (for hybrid sheets) **`J34:Q234` 200-generation convergence curve (`#FFF2CC`: `Generation`, `Best Val F1`, `Iter Val F1`, `Mean Val F1`, tuned params, `Elapsed (s)`)**.
