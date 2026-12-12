PROJECT 921   |   BSE 06   |   DEVELOPMENT CHECKPOINT
Open Data.xlsx first. main.svg is the original specification. flowchart.svg is the corrected workflow. Both have 300 dpi PNG copies.
The report covers the approved split, fold preprocessing and two default baselines. This checkpoint does not contain optimizer or holdout results. Confirm how Failure Status was constructed before continuing.

Reproduction
Use a working copy, Python 3.12.14 and the pinned requirements. Run python -m pip install -r requirements.txt in a virtual environment. Run python verify.py for a read-only check of the saved predictions (updates the verification log). To rebuild the checkpoint use bash run_all.sh or run_all.bat in the project directory. These run only the approved stages and replace generated reports and model outputs. The split script protects existing partitions that differ. For a different platform, start from the source workbook, scripts and an empty output/Figures directory in a fresh folder. The report describes this specific approved dataset. Runtime measurements may change.
To refresh Data.xlsx without training, run python MultiClassificationModelToExcel.py. The project copy retains the repository Excel styles and uses the saved development folds. Figures use Liberation Serif when Times New Roman is unavailable. Joblib files should be loaded only from a trusted copy.

Key files
data/source.xlsx contains the original source, including the target legend. data/splits contains the locked partitions. Leave the holdout out of development analyses. output/predictions_all_models.csv contains validation observations only. Separate prediction files include the original training rows as well. p_failure is P(code 0). Runtime records refer to this execution. output/verification_report.txt gives independent metric checks. SHA256SUMS covers the delivered checkpoint before reruns.
