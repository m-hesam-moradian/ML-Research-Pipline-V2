# Report & Revision Guide Spec (Grounded in `Sample_Desired_Output.zip` & `Sample_Paper_Revision.docx`)

## 1. Final Package Structure (Exact Mirror of `Sample_Desired_Output.zip` / `798-Real/`)
```
<id>-Real/
  <id>-Report.docx                  # A4, Times New Roman, methods + results + audit report
  <id>-Revision-Guide.docx          # Writer-first revision guide (when prior article + sample supplied)
  flowchart_main.{svg,png,csv}      # Original brief (no Fig/Table placement labels inside SVG)
  flowchart_corrected.{svg,png,csv} # Revised leakage-free protocol
  *.py                              # Complete reproducible scripts (+ independent verify script)
  task_revised.md / task_changes.md / deviations_and_decisions.md
  README.txt                        # File inventory, SHA-256 hash, how to run, seed
  requirements.txt                  # Exact pinned package versions
  run_all.bat / run_all.sh          # Portable ordered launchers
  data/
    <dataset_file>                  # SHA-256 documented in README.txt & verification_report.txt
    folds/                          # Materialized CV folds + manifest.json
  output/
    Data.xlsx                       # Single unified pastel workbook (exact ToExcel cell map)
    Figures/                        # Dual 300 DPI PNG + editable SVG (svg.fonttype='none') + raw .csv
    tables/                         # Individual CSV tables (Table_01 descriptive stats .. Table_XX)
    logs/                           # Clean per-generation .log files
    predictions_all_models.csv      # Locked holdout predictions for every model
    results.json                    # Combined machine-readable summaries
    environment.txt                 # Python, OS, CPU, package versions, seed
    verification_report.txt         # Independent audit & SHA-256 verification summary
```
Exclude: `__pycache__`, `*.pyc`, credentials, stale superseded runs, and nested old ZIPs.

## 2. Revision Guide Visual & Structural Spec (Exact Template: `Sample_Paper_Revision.docx`)
A **writer-first revision guide** is NOT just a rewritten manuscript — it explicitly tells the manuscript writer *what changes, why, and how* (retain / delete / move / replace) alongside paste-ready replacement text. Mirror this exact structure and styling (adapting 100% of content to the active project — zero leaked sample numbers/text):

### Page & Visual Styling
- **Page setup:** A4 (`8.27 × 11.69 in`), margins `1.00 in` on all four sides.
- **Font:** `Times New Roman` (or closest serif fallback on Linux, explicitly disclosed in `deviations_and_decisions.md` and the guide).
- **Color palette:**
  - Heading / Title / Primary table header fill: dark blue `#1F4E79` with white bold header text.
  - Accent border for paste-ready replacement text blocks: **`#8EAADB` left border (`sz="18"` = 2.25 pt thick), indented**, optionally subtle light-blue tint `#F4F7FC` or clean white background matching the template.
  - Alternating zebra row shading in tables: `#F2F6FA` / `#FFFFFF`, subtle horizontal gridlines `#D9E2F3`.
- **Opening Block:**
  - **Title:** `Manuscript <ID>: revision guide and new edition of each section`
  - **Metadata lines (bold labels):** `Paper:`, `Based on:`, `Date:`
  - **`How to use this file:`** concise bullet guide explaining bold `What changes and why.` instructions vs. blue left-bordered paste-ready replacement text.
- **`0. Summary of all changes`:** 4-column table (`# | Item in the current manuscript | Revision | Reason`).
- **`Figure and table plan (old → new)`:** 4-column table (`New | Content | Old | File`) mapping **every** prior-article figure and table to its regenerated exhibit, justified replacement, or omission, **plus new exhibits for new pipeline stages**.
  - **Mandatory Rule:** **Table 1 MUST be the descriptive statistical summary of the updated dataset** (Count, Min, Max, Mean, SD, Skewness, Variance, Missing, units; followed immediately by categorical/target distribution).

### Four Required Parts
- **PART 1: Section-by-section revision**
  - Cover every section in order: `1.1 Title`, `1.2 Abstract`, `1.3 Keywords`, `1.4 Introduction`, `1.5 Methodology` (with subsections matching the pipeline), `1.6 Dataset description`, `1.7 Results and discussion` (with subsections for CV, convergence, tuned hyperparameters, holdout metrics, confusion matrices/residuals, statistical tests, SHAP/feature importance, ablations/error analysis), `1.8 Discussion` (including all `deviations_and_decisions.md` disclosures & limitations), `1.9 Conclusion`, and `1.10 References` (explicitly flagging additions, removals, and any missing/placeholder citations).
  - Under **every** subsection, include:
    1. **`What changes and why.`** — concrete writer instructions stating which original paragraphs, tables, figures, and citations to **retain**, **delete**, **move**, or **replace**, and the academic/methodological reason.
    2. **`New text:`** (or `Add to paragraph X:` / `Replace paragraph Y with:`) — exact paste-ready prose formatted with the **thick blue left border (`#8EAADB`, `sz=18`)**.
    3. Embedded regenerated/new tables and figures directly where the writer inserts them.
- **PART 2: The final pipeline explained, with academic sources** — plain, step-by-step methodological defense covering dataset audit, split choice, tuning subsample (if used), fold-local preprocessing, target scaling (if used), optimization setup & citation, one-time full refit, single-pass locked holdout, statistical testing, and interpretation (with author–year references).
- **PART 3: Definition of the scenarios** — ready-to-paste scenario definitions plus a side-by-side comparison table.
- **PART 4: Schematic flowcharts and where they go** — summary table (`Figure | File | Section | Purpose`) + embedded flowchart images/previews. **Never write Figure/Table placement labels inside the flowchart SVG itself.**

## 3. Figure, Table & Export Verification
- **Raw CSV beside every figure:** Save `figures/Figure_XX_*.csv` containing the exact numerical data plotted in every PNG/SVG figure (in addition to `tables/Table_XX_*.csv`).
- **Typography:** `Times New Roman` (disclose Liberation Serif fallback if rendered on Linux).
- **Zero internal titles:** No `ax.set_title` / `fig.suptitle` inside matplotlib figures.
- **Editable SVGs:** `plt.rcParams['svg.fonttype'] = 'none'`.
- **Regenerate-from-CSV check:** Pick at least one numerical exhibit, regenerate its values from `tables/Table_XX_*.csv`, and confirm exact match against `Data.xlsx` (`< 1e-12`).
- **Yellow highlight rule:** When modifying existing Excel sheets for peer-review fixes, highlight strictly the changed cells in solid yellow (`#FFFF00`), sync the matching scripts, and add non-removable guard comments.
