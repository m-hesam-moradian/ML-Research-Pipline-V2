"""Select the highest-R² shuffled fold and divide its rows in two."""
from hashlib import sha256
import json
import sys
from pathlib import Path
from shutil import copy2

import numpy as np
import pandas as pd
from sklearn.ensemble import GradientBoostingRegressor
from sklearn.metrics import mean_squared_error, r2_score
from sklearn.model_selection import KFold
from threadpoolctl import threadpool_limits

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from project_paths import ORIGINAL_WORKBOOK, TASK_DIR, run_dir

ROOT = run_dir('shuffled-best-fold')
SOURCE = TASK_DIR / 'Data.xlsx'
ORIGINAL = ORIGINAL_WORKBOOK
BACKUP = ROOT / 'previous-workbook.xlsx'
SEED = 42


def main():
    sha = sha256(SOURCE.read_bytes()).hexdigest()
    if BACKUP.exists():
        assert sha256(BACKUP.read_bytes()).hexdigest() == sha, 'Existing backup differs from live source'
    else:
        copy2(SOURCE, BACKUP)
        assert sha256(BACKUP.read_bytes()).hexdigest() == sha
    data = pd.read_excel(BACKUP, sheet_name='Data')
    if ORIGINAL is not None:
        pd.testing.assert_frame_equal(data, pd.read_excel(ORIGINAL, sheet_name='Data'))
    assert data.shape == (43344, 9) and data.columns[-1] == 'Power'
    assert np.isfinite(data.to_numpy()).all()
    X = data.iloc[:, :-1].to_numpy()
    y = data['Power'].to_numpy()
    kf = KFold(n_splits=5, shuffle=True, random_state=SEED)
    candidates, predictions = [], {}
    with threadpool_limits(limits=1):
        for number, (i_train, i_fold) in enumerate(kf.split(X), 1):
            model = GradientBoostingRegressor(subsample=.8, random_state=SEED)
            model.fit(X[i_train], y[i_train])
            predicted = model.predict(X[i_fold])
            r2 = float(r2_score(y[i_fold], predicted))
            rmse = float(np.sqrt(mean_squared_error(y[i_fold], predicted)))
            scores = {'Fold': number, 'Train rows': len(i_train), 'Scored rows': len(i_fold),
                      'R2': r2, 'RMSE': rmse}
            candidates.append((scores, i_train, i_fold))
            predictions[f'fold_{number}_index'] = i_fold
            predictions[f'fold_{number}_pred'] = predicted
            print(f'Fold {number} | R² {r2:.6f} | RMSE {rmse:.6f}', flush=True)

    best, train, holdout = max(candidates, key=lambda candidate: candidate[0]['R2'])
    np.testing.assert_array_equal(
        np.sort(np.concatenate([indices for _, _, indices in candidates])), np.arange(len(data))
    )
    midpoint = len(holdout) // 2
    partitions = {'Train_Data': train, 'Validation_Data': holdout[:midpoint], 'Test_Data': holdout[midpoint:]}
    np.testing.assert_array_equal(np.sort(np.concatenate(list(partitions.values()))), np.arange(len(data)))
    np.testing.assert_array_equal(np.r_[partitions['Validation_Data'], partitions['Test_Data']], holdout)
    assert all(np.all(np.diff(indices)>0) for indices in partitions.values())
    np.savez_compressed(ROOT/'fold_predictions.npz', actual=y, **predictions)
    (ROOT/'manifest.json').write_text(json.dumps({
        'Original workbook SHA-256': sha,
        'Seed': SEED,
        'Rule': 'Maximum R² across shuffled 5-fold SGB, raw eight predictors only',
        'Fold scores': [item[0] for item in candidates],
        'Selected fold': best['Fold'],
        'Original Excel row numbers': {name: (indices+2).tolist() for name,indices in partitions.items()},
    }, indent=2)+'\n')
    (ROOT/'split_data.json').write_text(json.dumps({
        'headers': data.columns.tolist(),
        'sheets': {name: data.iloc[idx].to_numpy().tolist() for name, idx in partitions.items()},
    }, separators=(',', ':')))
    print('Selected fold', best['Fold'], 'with R²', best['R2'])
    print({name: len(indices) for name, indices in partitions.items()})


if __name__ == '__main__':
    main()
