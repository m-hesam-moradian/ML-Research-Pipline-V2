"""Run weather-only five-fold regression on Penmanshiel timestamp blocks."""
import argparse
from concurrent.futures import ProcessPoolExecutor
import json
from multiprocessing import get_context
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.ensemble import GradientBoostingRegressor
from sklearn.metrics import r2_score
from sklearn.model_selection import KFold
from threadpoolctl import threadpool_limits

FEATURES = ['wind_speed', 'wind_speed_std', 'ambient_temp']
TARGET = 'power_pu'
SEED = 42
SGB_SETTINGS = {'n_estimators': 20, 'max_depth': 1, 'learning_rate': 0.1, 'random_state': SEED}


def fit_fold(number, x_train, y_train, x_test, y_test):
    with threadpool_limits(limits=1):
        model = GradientBoostingRegressor(**SGB_SETTINGS)
        model.fit(x_train, y_train)
        predicted = model.predict(x_test)
    assert np.isfinite(predicted).all()
    score = r2_score(y_test, predicted)
    print(f'Fold {number} | R² {score:.6f}', flush=True)
    return predicted, float(score)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('--output-dir', type=Path)
    args = parser.parse_args()

    data = pd.read_csv(args.source, usecols=['timestamp', 'turbine_id', *FEATURES, TARGET])
    timestamps = pd.to_datetime(data['timestamp'], format='%m/%d/%Y %H:%M', errors='raise')
    if pd.DataFrame({'turbine': data['turbine_id'], 'time': timestamps}).duplicated().any():
        raise ValueError('Repeated turbine/timestamp pairs need to be resolved before scoring.')
    keys = pd.DatetimeIndex(timestamps.unique()).sort_values()
    time_positions = keys.get_indexer(timestamps)
    x = data[FEATURES].to_numpy(dtype=float)
    y = data[TARGET].to_numpy(dtype=float)
    if not np.isfinite(x).all() or not np.isfinite(y).all():
        raise ValueError('The selected inputs and target must be finite.')

    splitter = KFold(n_splits=5, shuffle=False)
    gap = pd.Timedelta(minutes=10)
    folds = []
    with ProcessPoolExecutor(max_workers=2, mp_context=get_context('spawn')) as pool:
        for number, (i_train, i_test) in enumerate(splitter.split(keys), 1):
            first, last = keys[i_test[0]], keys[i_test[-1]]
            training_times = keys[i_train]
            i_train = i_train[(training_times < first-gap) | (training_times > last+gap)]
            training_rows = np.flatnonzero(np.isin(time_positions, i_train))
            test_rows = np.flatnonzero(np.isin(time_positions, i_test))
            assert not np.intersect1d(time_positions[training_rows], time_positions[test_rows]).size
            future = pool.submit(fit_fold, number, x[training_rows], y[training_rows], x[test_rows], y[test_rows])
            folds.append((number, first, last, training_rows, test_rows, future))

    predictions = np.empty_like(y)
    fold_numbers = np.empty(len(y), dtype=np.int8)
    scores = []
    for number, first, last, training_rows, test_rows, future in folds:
        predicted, score = future.result()
        predictions[test_rows] = predicted
        fold_numbers[test_rows] = number
        scores.append({
            'fold': number, 'test_start': first.isoformat(), 'test_end': last.isoformat(),
            'train_rows': len(training_rows), 'test_rows': len(test_rows), 'r2': score,
        })
    np.testing.assert_array_equal(np.sort(np.concatenate([fold[4] for fold in folds])), np.arange(len(data)))
    per_fold = [entry['r2'] for entry in scores]
    report = {
        'target': TARGET,
        'features': FEATURES,
        'rows': len(data),
        'turbines': int(data['turbine_id'].nunique()),
        'timestamps': len(keys),
        'folds': scores,
        'mean_r2': float(np.mean(per_fold)),
        'sample_sd_r2': float(np.std(per_fold, ddof=1)),
    }
    if args.output_dir:
        args.output_dir.mkdir(parents=True, exist_ok=True)
        (args.output_dir/'results.json').write_text(json.dumps(report, indent=2, allow_nan=False)+'\n')
        np.savez_compressed(args.output_dir/'predictions.npz', y=y, y_pred=predictions, fold=fold_numbers)
    print(pd.DataFrame(scores).to_string(index=False))
    print(f'Mean R² {report["mean_r2"]:.6f} | Sample SD {report["sample_sd_r2"]:.6f}')


if __name__ == '__main__':
    main()
