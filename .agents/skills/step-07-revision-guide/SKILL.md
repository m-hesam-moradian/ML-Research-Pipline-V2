---
name: step-07-revision-guide
description: Step 7 final skill dispatched by ml-operator for building a complete, writer-first, academic-style Manuscript Revision Guide (<id>-Revision-Guide.docx) matching Sample_Paper_Revision.docx with classic no-color three-line journal tables, full section-by-section replacement text, embedded figures/tables, full pipeline explanation with citations, and flowchart placement mapping.
---
# Step 07 — Academic Manuscript Revision Guide (`<id>-Revision-Guide.docx`)

## Purpose & When to Run
Run this as the **final step** after Step 06 (`step-06-postprocess-publish`) finishes and all `Data.xlsx`, `tables/*.csv`, `figures/*.png/.svg/.csv`, flowcharts, `deviations_and_decisions.md`, and `912-Report.docx` outputs exist.
Never re-run optimizers or alter numbers in Step 07 — read strictly from verified locked outputs.

## 1. Visual & Table Style (Strict Academic Journal Style — No Color)
- **Page setup:** A4 (`8.27 × 11.69 in`), margins `1.00 in` on all four sides.
- **Typography:** `Times New Roman` throughout (pure black `#000000` body, headings, labels, and tables).
- **Classic Academic Three-Line Tables (NO Color Fills):**
  - Pure white background on every cell (NO blue/pastel/gray header fills, NO zebra striping).
  - Top outer border: solid black (`1.5 pt` / `sz="12"`).
  - Header bottom border: solid black (`0.75 pt` / `sz="6"`).
  - Table bottom outer border: solid black (`1.5 pt` / `sz="12"`).
  - Vertical borders & inner row borders: **NONE** (classic Elsevier / Springer / IEEE journal style).
  - Bold header row; right/center aligned numeric columns, left-aligned text columns; clean cell padding.
- **Paste-Ready Replacement Text Blocks (`New text:`):**
  - Indented (`0.30 in` left indent) with a thin **neutral dark-gray/black left bar** (`1.5 pt` / `sz="12"`, `#333333` or `#000000`), white background (no color tint), italic label `New text:`.

## 2. Required Full Structure (Exact Mirror of `Sample_Paper_Revision.docx`)
Never produce a short summary. Include **every** section, **every** table, **every** figure, and **every** required update from the entire pipeline and `deviations_and_decisions.md`:

### Opening Block
- **Title:** `Manuscript <ID>: revision guide and new edition of each section`
- **Metadata lines (bold labels):** `Paper:`, `Based on:`, `Date:`, `Dataset & Split:`
- **`How to use this file:`** concise explanation of bold **`What changes and why.`** instructions vs. left-barred paste-ready **`New text:`** blocks.
- **`0. Summary of all changes`** — 4-column table (`# | Item in the current manuscript | Revision | Reason`) covering dataset replacement, excluded columns, split change, CV protocol, model substitutions, preprocessing/scaling rationale, optimizers, statistical tests, and subgroup audits.
- **`Figure and table plan (old → new)`** — 4-column table (`New | Content | Old | File`) mapping **every** exhibit from the prior manuscript to its replacement, update, or removal, plus all new pipeline exhibits. **`Table 1` MUST be the descriptive statistical summary of the updated dataset.**

### PART 1: Section-by-section revision
Cover **every** manuscript section in order, with **`What changes and why.`** + paste-ready **`New text:`** (and retain/delete/move/replace directives) under **every** subsection:
- **`1.1 Title`**
- **`1.2 Abstract`** (complete rewritten abstract with exact locked holdout numbers)
- **`1.3 Keywords`**
- **`1.4 Introduction`** (what to keep vs. update to match new dataset/objective)
- **`1.5 Methodology`** — subsections matching every real pipeline stage:
  - `2.1 Overall framework`
  - `2.2 Machine learning classification/regression models` (retained vs. replaced + citations)
  - `2.3 Feature encoding, collinearity pruning & scaling rationale` (explicitly explaining **why** scale-sensitive models like `MLP` are scaled while tree-based models like `ADAC` remain unscaled)
  - `2.4 Hyperparameter optimization` (exact search bounds, `N=25, T=200`, `pop[0]` default seeding, optimizer equations & verified references, any disclosed inner-search speedup)
  - `2.5 Validation protocol and statistical analysis` (locked holdout, 5 fixed CV folds, Wilcoxon + Holm, McNemar + Holm, paired bootstrap 95% CIs, Brier/Entropy, `1e-12` audit)
  - `2.6 Performance evaluation metrics` (exact formulas; explain why F1/AUC/MCC are reported alongside Accuracy on imbalanced data)
  - `2.7 Model interpretation & sensitivity` (Data-association ANOVA vs. grouped permutation importance / SHAP / PDP)
- **`1.6 Dataset description`** (complete variable descriptions, exclusions, missing/refused handling, **`Table 1`** descriptive statistics, **`Table 2`** screening benchmark, **`Table 3`** split protocol, **`Table 4`** fold-local preprocessing, **Pearson correlation figure**)
- **`1.7 Results and discussion`** — every result subsection with **embedded tables AND figures**:
  - `4.1 Cross-validation results` (5-fold CV table: Train, Val, SD, Gap, OOF, Macro F1, AUC, MCC)
  - `4.2 Convergence of the optimizers` (convergence figure + summary table of unique best/iter & wall times)
  - `4.3 Optimized hyperparameters` (exact locked defaults vs. tuned 3-parameter blocks)
  - `4.4 Locked holdout test performance` (Train/Test/All + OvR class accuracies + comparison bar chart + ROC curves)
  - `4.5 Subgroup / scenario comparison` (e.g., age-group `20–69` vs. `70+` table & figure)
  - `4.6 Confusion matrices & error analysis` (Test-only 2×3 confusion matrix grid)
  - `4.7 Statistical tests & uncertainty` (McNemar table, Wilcoxon table, paired bootstrap 95% CI table + figure, Brier & entropy)
  - `4.8 Sensitivity / feature importance` (ANOVA + grouped permutation importance table + figure)
  - `4.9 Independent 1e-12 verification audit` (Verification table)
- **`1.8 Discussion`** (honest findings, deviations & decisions disclosed in full from `deviations_and_decisions.md`, overfitting/gap discussion, `MLP` early-stopping/recall tradeoff, limitations)
- **`1.9 Conclusion`** (paste-ready rewritten conclusion matching verified numbers)
- **`1.10 References`** (keep / remove / add table flagging exact verified DOIs/citations for dataset, models, optimizers, and statistical methods)

### PART 2: The final pipeline explained, with academic sources
Step-by-step plain-language defense of the complete pipeline (Steps 1 → 6), ending with an author–year reference list.

### PART 3: Definition of the scenarios / modeling contrasts
Paste-ready definitions + side-by-side comparison table (e.g., Baseline vs. Hybrid, `ADAC` unscaled vs. `MLP` scaled, and subgroup evaluation).

### PART 4: Schematic flowcharts and where they go
4-column placement table (`Figure | File | Section | Purpose`) + embedded previews of `flowchart_main.svg` (original brief) and `flowchart_corrected.svg` (revised leakage-free protocol). **Never put Figure/Table placement labels inside the SVG itself.**

## 3. Mandatory Exhibit Rule & Final Sync
- **Every single table and every single figure** MUST include: (1) a bold academic **caption**, (2) a concise **result explanation / takeaway** interpreting real numbers honestly, and (3) its **exact source filename** (`tables/*.csv` or `figures/*.png/.svg/.csv`).
- After building `<id>-Revision-Guide.docx`, **re-package the final deliverables ZIP** and verify with `zipfile.testzip()`.
