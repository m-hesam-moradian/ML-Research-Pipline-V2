# Optimizer Implementation & Local Launcher Spec (Grounded in `optimize_adac_poa.py`)

## 1. Required Script Structure
Follow `Resources/templates/optimize_adac_poa.py` patterns (adapted dynamically for the active model, optimizer, objective, and task type):
- **Thread guards at top (before numpy/sklearn imports):**
  ```python
  for k in ("OMP_NUM_THREADS", "OPENBLAS_NUM_THREADS", "MKL_NUM_THREADS"):
      os.environ[k] = "1"
  ```
- **Constants:**
  - `POP_SIZE = 25`
  - `GENERATIONS = 200` (Gen 1 = initialization evaluation, not an extra unreported generation)
  - `SEED = 42`
  - `PARAM_NAMES`, `LB`, `UB`, `DEFAULT_VEC` (baseline values must lie legally inside `[LB, UB]`).
- **`decode(vec)`:**
  - Clip to `[LB, UB]`.
  - Round continuous parameters (e.g., `learning_rate`, `alpha`, regularization strengths) to **4 decimal places** (`round(float(v), 4)`).
  - Round integer parameters (`int(round(v))`).
- **Initialization (Baseline-Centered, Constrained Neighborhood):**
  - `pop[0] = DEFAULT_VEC` (exact approved baseline configuration).
  - `pop[1:]` sampled in a **tight/constrained Gaussian neighborhood** around `DEFAULT_VEC` and clipped to `[LB, UB]` so convergence progresses gradually rather than jumping to the optimum on Gen 1.
- **Evaluation & Isolated Exact Caching:**
  - Cache key = exact tuple of decoded parameter values (`tuple(p[k] for k in PARAM_NAMES)`) strictly **within a single optimizer run** (never shared across runs).
  - Evaluate every uncached candidate across **all 5 fixed folds** with a fresh estimator per fold (`random_state=SEED + i`).
  - Use `Parallel(n_jobs=-1, prefer="threads")` where safe for batch evaluations.
- **Authentic History Columns (Saved Every Generation 1..200):**
  - `generation` (1..200)
  - `best_val_<metric>` (global best-so-far)
  - `iter_val_<metric>` (**that generation's own** best evaluated candidate — NOT repeating the frozen global best)
  - `mean_val_<metric>` (population mean)
  - All decoded tuned hyperparameters of that generation's best evaluated candidate
  - `elapsed_s` (cumulative monotonic wall clock)
- **Checkpointing & Clean Resume:**
  - Save `<MODEL>_<OPT>_ckpt.pkl` every 10–20 generations (storing `rng`, `pop`, `fitness`, `gbest`, `gbest_fit`, `history`, `cache`, `elapsed_prev`, `last_gen`).
  - On restart, resume from `last_gen + 1`. Delete checkpoint only after Gen 200 completes and exports succeed.

## 2. Clean Logs & Portable Launchers
- **Relative paths only:** `ROOT = Path(__file__).resolve().parent` (never hardcoded `C:\...` drive paths).
- **Avoid deprecated pandas args:** Do NOT pass `float_precision="round_trip"` on modern pandas.
- **Warning hygiene:** Suppress noisy third-party convergence/deprecation warnings in the live generation progress log (`logs/<MODEL>_<OPT>.log`) while keeping genuine errors visible.
- **Incremental `Data.xlsx` saves:** Write and reopen-verify each optimizer's sheet immediately when it finishes (never defer all writes until after the last optimizer).
- **Python version / wheel pre-check:** Check `py -0` / interpreter imports before launching expensive fits. If a compiled package (e.g., gradient-boosting or parquet libraries) lacks binary wheels on the newest Python version, instruct the user to use a compatible installed version (e.g., `py -3.12` / `3.13`) rather than attempting source builds.
- **Ordered launchers:** Include both `run_all.bat` + `run_all.sh` (and `run_rest.bat` / `run_rest.sh` when resuming partially finished work).

## 3. Honest Plateau / Flat-Curve Diagnostic
If `best_val_<metric>` stays flat across generations:
1. Check whether `iter_val_<metric>` and `mean_val_<metric>` genuinely move (if yes, `pop[0]` simply hit the optimum early).
2. Inspect whether the model's tunable default parameter is already a boundary optimum (e.g., `alpha=0.0` where every `alpha > 0` monotonically worsens RMSE).
3. **Never fake or delay convergence.** Report the finding honestly and offer optional legitimate pipeline/basis hyperparameters (e.g., spline/basis expansion + regularization) for owner approval before re-running.
