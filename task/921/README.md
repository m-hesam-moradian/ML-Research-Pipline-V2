# Project 921 · Failure status classification

**Development checkpoint** · The two default classifiers and ten regularized variants and twelve input-removal checks have completed five-fold cross-validation. The 200-row holdout remains reserved for final evaluation.

[Download full checkpoint (ZIP)](https://github.com/m-hesam-moradian/ML-Research-Pipline-V2/raw/refs/heads/main/task/921/development-project.zip) · [Download Data.xlsx](https://raw.githubusercontent.com/m-hesam-moradian/ML-Research-Pipline-V2/main/task/921/Data.xlsx) · [Reproduction instructions](README.txt)

[Both flowcharts (PDF)](flowcharts.pdf) · [Report (PDF)](report.pdf) · [Editable report (Word)](report.docx)

| Workflow | Editable SVG | 300 dpi PNG |
| --- | --- | --- |
| Original research brief | [Original](main.svg) | [Original](main.png) |
| Corrected design and progress | [Corrected](flowchart.svg) | [Corrected](flowchart.png) |

## Data.xlsx

Start on KFold_Summary. The highlighted Balanced rows use depth-one trees and require at least 45% of training mass in each leaf. They are exploratory examples in the requested 80–90% range, selected after reviewing CV. Both had a maximum gap of 7.03 percentage points in fold 3. They performed worse than the defaults. Click a model name to see every fold and its training gap. The HGBC and RFC sheets contain the original row IDs, out-of-fold predictions, class 0 probabilities, model parameters and fold metrics. Train_Data and Test_Data preserve the raw partitions. Flowcharts contains both diagrams.

Input_Comparison shows paired removals. NoStatus excludes maintenance status, NoPID excludes fuzzy PID output and Neither excludes both. Balanced variants use the 45% minimum leaf mass restriction. Compare each removal with its own seven-input reference.

To refresh the workbook from the saved results, run `python MultiClassificationModelToExcel.py` from this folder. The project copy uses the repository’s classification exporter and summary code from `analysis/K_fold/K_Fold_classification.py`.

## Why optimization is pending

Both default models achieved mean failure-class F1 of 1.000 across five folds. A check of the 800 development rows found that code 0 (Failure) occurs exactly when fuzzy PID output is at least 0.70 and maintenance status is either Normal or Warning. Confirm how the target was constructed before interpreting the result as evidence of future failure prediction.

[Split protocol](design/split_protocol.md) · [Proposed remaining work](design/task_revised.md) · [Verification](output/verification_report.txt)

## Corrected workflow

![Corrected flowchart](flowchart.png)
