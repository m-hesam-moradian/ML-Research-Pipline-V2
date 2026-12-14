"""Reconstruct the SGB fold report from the predictions used to choose the split."""
from hashlib import sha256
import json
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.model_selection import KFold

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from project_paths import TASK_DIR, run_dir

ROOT = run_dir('sgb-kfold-report')
SPLIT_RUN = run_dir('shuffled-best-fold')
BOOK = TASK_DIR / 'Data.xlsx'


def main():
    source_sha = sha256(BOOK.read_bytes()).hexdigest()
    saved = json.loads((SPLIT_RUN / 'manifest.json').read_text())
    row_map = {name: np.asarray(rows) - 2 for name, rows in saved['Original Excel row numbers'].items()}
    with pd.ExcelFile(BOOK) as workbook:
        assert workbook.sheet_names == ['Data', *row_map]
        raw = pd.read_excel(workbook, 'Data')
        for name, indices in row_map.items():
            pd.testing.assert_frame_equal(pd.read_excel(workbook, name),
                                          raw.iloc[indices].reset_index(drop=True), check_dtype=False)

    rng = KFold(n_splits=5, shuffle=True, random_state=saved['Seed'])
    selected = saved['Selected fold']
    fold_rows = []
    with np.load(SPLIT_RUN / 'fold_predictions.npz') as predictions:
        np.testing.assert_array_equal(predictions['actual'], raw.Power.to_numpy())
        for fold, (train, held_out) in enumerate(rng.split(raw), 1):
            previous = saved['Fold scores'][fold-1]
            assert previous['Fold'] == fold and previous['Scored rows'] == len(held_out)
            assert previous['Train rows'] == len(train)
            np.testing.assert_array_equal(held_out, predictions[f'fold_{fold}_index'])
            y = raw.Power.to_numpy()[held_out]
            err = y - predictions[f'fold_{fold}_pred']
            r2 = float(1-np.square(err).sum()/np.square(y-y.mean()).sum())
            rmse = float(np.sqrt(np.square(err).mean()))
            mae = float(np.abs(err).mean())
            np.testing.assert_allclose([r2, rmse], [previous['R2'], previous['RMSE']], atol=1e-14)
            fold_rows.append([fold, len(train), len(held_out), r2, rmse, mae,
                              'Selected' if fold == selected else None])
            if fold == selected:
                np.testing.assert_array_equal(train, row_map['Train_Data'])
                np.testing.assert_array_equal(held_out, np.r_[row_map['Validation_Data'], row_map['Test_Data']])
    winner = max(fold_rows, key=lambda row: row[3])
    assert winner[0] == selected == 5
    metric_values = np.asarray([row[3:6] for row in fold_rows])
    counts = {name: len(idx) for name, idx in row_map.items()}

    header = ['Fold', 'Training rows', 'Scored rows', 'Held-out R²', 'Held-out RMSE', 'Held-out MAE', 'Decision']
    blocks = [
        ['SGB shuffled five-fold report', [
            ['Source data', '43,344 rows from Data, with eight original predictors and target Power'],
            ['Splitter', 'scikit-learn KFold, n_splits=5, shuffle=True, random_state=42'],
            ['Model', 'Stochastic gradient boosting, scikit-learn GradientBoostingRegressor'],
            ['Settings', '100 estimators, learning rate 0.10, depth 3, subsample 0.80, seed 42'],
            ['Selection rule', 'Highest held-out R² across the five folds'],
        ]],
        ['Held-out fold metrics', [
            header, *fold_rows,
            ['Mean', None, None, *metric_values.mean(axis=0).tolist(), None],
            ['Sample SD', None, None, *metric_values.std(axis=0, ddof=1).tolist(), None],
        ]],
        ['Final row assignment', [
            ['Workbook sheet', 'Data rows', 'Assignment'],
            ['Train_Data', counts['Train_Data'], 'Four folds outside fold 5'],
            ['Validation_Data', counts['Validation_Data'], 'First half of fold 5 in source row order'],
            ['Test_Data', counts['Test_Data'], 'Second half of fold 5 in source row order'],
        ]],
        ['Suggested methods wording', [
            ['We partitioned the 43,344 observations using shuffled five-fold cross-validation with a fixed seed of 42.'],
            ['A stochastic gradient boosting regressor was fitted on four folds at a time using all eight original predictors.'],
            ['We evaluated R² on each held-out fold and selected fold 5, which had the highest R² (0.7014).'],
            ['The other four folds formed the training set of 34,676 rows.'],
            ['The 8,668 selected rows were split in original row order into validation and test sets of 4,334 rows each.'],
            ['Both subsets contributed to selecting the fold, so their subsequent performance estimates are exploratory.'],
        ]],
    ]
    # The shared worksheet builder treats multicolumn blocks as tables.
    blocks[0][1].insert(0, ['Setting', 'Value'])
    (ROOT/'report.json').write_text(json.dumps(blocks, ensure_ascii=False, allow_nan=False) + '\n')
    (ROOT/'source.sha256').write_text(source_sha+'\n')
    assert sha256(BOOK.read_bytes()).hexdigest() == source_sha
    print(pd.DataFrame(fold_rows, columns=header).to_string(index=False))
    print('Verified each score and the exact workbook membership of all three partitions.')


if __name__ == '__main__':
    main()
