---
name: step-06-postprocess-publish
description: Step 6 skill for task-defined post-processing analyses, publication-quality dual PNG+SVG figures, Word Report, Revision Guide (Table 1 = statistical data), separated tables/ CSVs and figures/ folders, 1e-12 audit, and final ZIP packaging.
---
# Step 06 — Post-Processing, Figures, Reports & Final Package

## 1. Execution Rule
- **Do NOT re-run the 200-generation optimizers** during post-processing, reporting, or peer-review fixes unless explicitly instructed by the owner.
- Use saved locked models, fold records, predictions, and histories from Steps 3–5.

## 2. Post-Model Analyses (Saved Into `Data.xlsx`)
Run every analysis specified by the active task/protocol and record results in `Data.xlsx`:
- **Overfitting Index:** Signed `Train − Val` (or `Val − Train` for loss) gap per fold, mean, SD, and separate locked holdout score.
- **Paired statistical tests:**
  - **Wilcoxon signed-rank** on aligned pairs (all pairwise comparisons) with **Holm-Bonferroni** multiple-comparison correction (flag low power when n=5 dependent CV folds).
  - **McNemar's test** on holdout binary correctness (for classification).
  - Never run paired t-tests on raw categorical class codes (use binary 0-1 error vectors if t-test is requested).
- **Uncertainty quantification:**
  - **Bootstrap 95% confidence intervals** (e.g., `B = 1,000` paired resamples on locked holdout predictions).
  - **Monte Carlo input uncertainty** (for all models when requested) with documented seed, draws, perturbation SD, and width.
  - **Brier / Entropy** (when requested for classification): evaluate strictly on the holdout Test partition, never Train or combined All.
- **Sensitivity analysis:**
  - **FAST + Dual ANOVA** (when requested): clearly separate **Data-association ANOVA** from **Model-response ANOVA**.
  - **SHAP** (when requested): fitted locked pipelines, training-only background, correct class order/units.
  - **PDP** (when requested): holdout Test partition on the best model per scenario.
- **Independent `1e-12` Formula Audit:** Recompute metrics, confusion matrices, statistical test formulas, sensitivity summaries, and Excel values independently; verify max diff `< 1e-12`. Record findings in `Verification` / `final_audit.md` / `audit.json`.

## 3. Publication Figure Standards
- **Font:** `Times New Roman` (if unavailable on Linux, use Liberation Serif fallback and disclose it explicitly).
- **Zero internal titles:** Omit `ax.set_title` / `fig.suptitle` — filenames and manuscript captions serve as titles.
- **Dual export (High Quality):** Save every figure as **both** high-quality **`600 DPI` / `>=300 DPI` crisp `.png`** (tight bounding box, generous padding, high-contrast publication palette, clear legible tick/axis/legend font sizes, zero overlapping labels) and **editable `.svg`** with `plt.rcParams['svg.fonttype'] = 'none'` (live selectable text, never flattened paths).
- **Multiclass decision boundaries:** Discrete `K`-class pastel palette + distinct markers on PCA-projected axes with explained variance percentages (never binary continuous colormaps).
- **CV splitting plots:** Use contiguous sorted `plot_cv_indices` blocks rather than accuracy barplots when splitting strategy plots are requested.

## 4. Word Report (`<id>-Report.docx`)
- Follow the exact structure and visual style of `Resources/templates/Sample_Desired_Output.zip` (A4, Times New Roman, clean workflow flowchart, embedded result figures, **Guidelines for Manuscript Writers**) with **zero leaked sample data, numbers, or identifiers**.
- Explicitly document every project decision, rationale, and update:
  - Why the specific outer holdout + inner CV split was chosen.
  - Any heavy-dataset tuning subsample + one-time full-train refit separation.
  - Any encoding tradeoff (e.g., OHE vs. native), fold-local target-scaling rationale (before/after), regularization, or model/optimizer substitutions.
  - Limitations, assumptions, actual convergence objective metric (never mislabel), and honest flat-curve / overfitting disclosures.

## 5. Manuscript Revision Guide (`<id>-Revision-Guide.docx`, When Prior Paper Supplied)
When a previous article and revision sample (`Resources/templates/Sample_Paper_Revision.docx`) are provided:
- Verify the prior article matches the current research question/dataset; flag mismatches explicitly.
- **Table 1 MUST be the descriptive statistical summary of the updated dataset** (Range, Mean, SD, Skewness, Variance, Missing, units, plus categorical distributions).
- **Regenerate all figures and tables** from the prior article on the updated pipeline **plus add new figures and tables** reflecting the new pipeline stages (e.g., split protocol, scaling ablation, uncertainty CIs, statistical test heatmap, sensitivity).
- **Map every old exhibit** to its replacement/omission inside the Revision Guide — **never put Figure/Table placement labels inside the flowchart SVG**.
- **Mandatory Caption + Result Explanation for EVERY Table & Figure (Permanent):** In `<id>-Revision-Guide.docx` (and `<id>-Report.docx`), **every single table and every single figure** MUST include: (1) a clear, publication-ready **caption** explaining what it shows, (2) a concise **result explanation / key takeaway** interpreting the actual numbers/patterns (and noting any limitation or anomaly honestly), and (3) its exact source filename (`tables/*.csv` or `figures/*.png` + `.svg` + `.csv`).
- Include ready-to-paste rewritten text blocks aligned to the sample revision format.
- **Yellow highlight rule for Excel revisions:** When correcting reviewer issues inside existing Excel sheets, highlight strictly the changed cells with solid yellow (`#FFFF00`), sync the underlying Python scripts, and keep permanent guard comments preventing regressions.

## 6. Dedicated `tables/`, `figures/`, and `scripts/` Folders + Final ZIP
- Export every numbered table as an individual **CSV file** inside `task/<id>/tables/` (e.g., `Table_01_...csv`, `Table_02_...csv`, ...).
- Export every numbered figure as a dual **`.png` + editable `.svg` pair** inside `task/<id>/figures/` (e.g., `Figure_01_...png` / `.svg`).
- **Dedicated `scripts/` folder (Permanent):** Save/copy **every coding script used in the project** (`.py`, `.bat`, `.sh` across Steps 1–6: intake, benchmark, split/flowchart, preprocessing/CV baselines, optimizers, Excel exporters, post-processing, and independent verification) into `task/<id>/scripts/` (with zero hardcoded user-specific absolute paths where feasible) and include it inside the final ZIP archive.
- Package the complete reproducible archive (excluding credentials, `__pycache__`, `.pyc`, stale superseded runs, and prior ZIPs), verify archive integrity by reopening, and confirm before pushing to GitHub.

## Detailed Reference
Read [references/report_and_revision_spec.md](references/report_and_revision_spec.md) before building `<id>-Report.docx`, `<id>-Revision-Guide.docx`, `tables/`, `figures/`, or the final package.

## Figure + Raw CSV Pairing Rule (Permanent)
Every single generated figure MUST have its **raw underlying `.csv` file saved right next to the `.png` and `.svg`** in the same folder (not only in a separate `tables/` folder).

## Mandatory Deviations & Decisions Reporting (Permanent)
Before building `<id>-Report.docx` and `<id>-Revision-Guide.docx`, **read `task/<id>/deviations_and_decisions.md` in full** and document every recorded methodological choice/deviation (split basis & academic rationale, fold-local scalers/transforms, selector rules, regularization, substitutions, subsampling, and limitations) clearly beside the updated task definition so nothing is omitted from the manuscript write-up.
