# Project 921 · Failure status classification

**Development checkpoint** · The two default classifiers have completed five-fold cross-validation. The 200-row holdout remains reserved for final evaluation.

[Download full checkpoint (ZIP)](https://github.com/m-hesam-moradian/ML-Research-Pipline-V2/raw/refs/heads/main/task/921/development-project.zip) · [Excel workbook](output/development.xlsx) · [Reproduction instructions](README.txt)

[Both flowcharts (PDF)](flowcharts.pdf) · [Report (PDF)](report.pdf) · [Editable report (Word)](report.docx)

| Workflow | Editable SVG | 300 dpi PNG |
| --- | --- | --- |
| Original research brief | [Original](main.svg) | [Original](main.png) |
| Corrected design and progress | [Corrected](flowchart.svg) | [Corrected](flowchart.png) |

## Why optimization is pending

Both default models achieved mean failure-class F1 of 1.000 across five folds. A check of the 800 development rows found that code 0 (Failure) occurs exactly when fuzzy PID output is at least 0.70 and maintenance status is either Normal or Warning. Confirm how the target was constructed before interpreting the result as evidence of future failure prediction.

[Split protocol](design/split_protocol.md) · [Proposed remaining work](design/task_revised.md) · [Verification](output/verification_report.txt)

## Corrected workflow

![Corrected flowchart](flowchart.png)
