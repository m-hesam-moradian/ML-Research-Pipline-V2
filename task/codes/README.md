# EI-836 code archive

The archive starts with the shuffled split reset and continues through the default SGB k=3 report. The scripts use configurable task and run directories so the same steps can be replayed on a workbook copy.

| Stage | Code | Result |
| --- | --- | --- |
| Outer split | [Split and score folds](shuffled-best-fold/select_split.py), [write split sheets](shuffled-best-fold/build.mjs), [verify and install](shuffled-best-fold/install_split.py) | Five shuffled SGB folds with seed 42. Fold 5 had the highest held-out R² and provided 4,334 validation and 4,334 test rows. |
| Outer fold report | [Verify scores and prepare report](sgb-kfold-report/prepare_report.py), [write report sheet](sgb-kfold-report/build.mjs), [verify and install](sgb-kfold-report/install_report.py) | `SGB_KFold_Report` in `Data.xlsx`, with all five fold scores and the split method. |
| Inner ANOVA folds | [Rank the features](inner-anova-kfold/prepare.py), [export fold batches](inner-anova-kfold/build_fold.mjs), [assemble and verify](inner-anova-kfold/assemble.py), [portable Python script](inner-anova-kfold/portable/anova_kfold.py) | `ANOVA_KFold_Data.xlsx` with 30 sheets for k=3, 5, and 8. Each selection uses its inner fold's training rows. |
| Default SGB k=3 | [Fit and score](sgb-k3-default/fit.py), [export report](sgb-k3-default/export_report.py), [verify and install](sgb-k3-default/verify_install.py) | `SGB_K3` in `Data.xlsx`, with five fold scores, their means, and 43,344 final prediction rows. |

The outer fold comparison used `subsample=0.8`. The later default SGB k=3 run used scikit-learn's default `subsample=1.0`. Both use seed 42. The final Excel report calls the repository's [regression exporter](../../RegressionFunctionModelToExcel.py). The [training protocol](training_protocol.md) records how to report future single and optimizer runs.

## Replay in the Cloud Codespace

Start in the repository root with the published `task/Data.xlsx` available. The split installation step rebuilds the derived sheets in the replay copy.

```bash
code_dir="$(pwd -P)/task/codes"
replay_dir="$(mktemp -d)"
export EI836_TASK_DIR="$replay_dir/task"
export EI836_RUN_DIR="$replay_dir/run"
mkdir -p "$EI836_TASK_DIR" "$EI836_RUN_DIR" "$replay_dir/node"
cp task/Data.xlsx "$EI836_TASK_DIR/Data.xlsx"
```

The scripts were run with Python 3.12.14. The package versions are recorded in [requirements.txt](requirements.txt). The JavaScript spreadsheet builders use the Codespace's bundled `@oai/artifact-tool`.

```bash
ln -s "$CODEX_PRIMARY_RUNTIME_NODE_MODULES" "$replay_dir/node/node_modules"
cp "$code_dir/shuffled-best-fold/build.mjs" "$replay_dir/node/build_split.mjs"
cp "$code_dir/sgb-kfold-report/build.mjs" "$replay_dir/node/build_report.mjs"
cp "$code_dir/inner-anova-kfold/build_fold.mjs" "$replay_dir/node/build_fold.mjs"

python "$code_dir/shuffled-best-fold/select_split.py"
"$CODEX_PRIMARY_RUNTIME_NODE" "$replay_dir/node/build_split.mjs" "$EI836_RUN_DIR/shuffled-best-fold"
python "$code_dir/shuffled-best-fold/install_split.py"

python "$code_dir/sgb-kfold-report/prepare_report.py"
"$CODEX_PRIMARY_RUNTIME_NODE" "$replay_dir/node/build_report.mjs" "$EI836_RUN_DIR/sgb-kfold-report"
python "$code_dir/sgb-kfold-report/install_report.py"

python "$code_dir/inner-anova-kfold/prepare.py"
for fold in 1 2 3 4 5; do
  for cohort in reduced original; do
    "$CODEX_PRIMARY_RUNTIME_NODE" --max-old-space-size=2800 "$replay_dir/node/build_fold.mjs" \
      "$EI836_RUN_DIR/inner-anova-kfold" "$fold" "$cohort"
  done
done
python "$code_dir/inner-anova-kfold/assemble.py"

python "$code_dir/sgb-k3-default/fit.py"
python "$code_dir/sgb-k3-default/export_report.py"
python "$code_dir/sgb-k3-default/verify_install.py"
```

Set `EI836_ORIGINAL_WORKBOOK` to the original upload if you also want the split script to compare the `Data` sheet against it. The run directory stores row assignments, saved predictions, and verification inputs.

## Rebuild the ANOVA workbook with Python

The portable script takes the existing `Train_Data` worksheet and writes the same 30 sheets. This command can be used in place of the JavaScript ANOVA batch export and assembly after running `inner-anova-kfold/prepare.py`.

```bash
python "$code_dir/inner-anova-kfold/portable/anova_kfold.py" \
  "$EI836_TASK_DIR/Data.xlsx"
```
