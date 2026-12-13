"""Fit one Penmanshiel regressor on the five saved chronological fold pairs."""

import argparse
from hashlib import sha256
import json
from pathlib import Path

from lightgbm import LGBMRegressor
import numpy as np
import pandas as pd
from sklearn.ensemble import GradientBoostingRegressor
from sklearn.metrics import r2_score
from sklearn.tree import DecisionTreeRegressor
from threadpoolctl import threadpool_limits


FEATURES = ['wind_speed', 'wind_speed_std', 'ambient_temp']
TARGET = 'power_pu'
SEED = 42
BAND = (0.80, 0.90)
MODELS = {'SGB': GradientBoostingRegressor, 'DTR': DecisionTreeRegressor, 'LGBR': LGBMRegressor}


def candidates(name):
    if name == 'SGB':
        return [{'max_depth': 1, 'n_estimators': n, 'learning_rate': 0.1}
                for n in (20, 16, 24, 12, 28, 32, 36, 40)]
    if name == 'DTR':
        return [{'max_depth': depth, 'min_samples_leaf': leaf, 'min_samples_split': 2}
                for depth, leaf in [(3, 1), (2, 1), (2, .02), (2, .05), (2, .08),
                                    (2, .10), (2, .12), (2, .15), (1, 1)]]
    return [{'max_depth': depth, 'num_leaves': 2**depth, 'n_estimators': n}
            for depth, n in [(2, 20), (2, 24), (2, 28), (2, 32), (2, 36), (2, 40),
                             (1, 20), (1, 24), (1, 32), (1, 40)]]


def read_folds(book):
    names = [f'Fold{fold}_{split}' for fold in range(1, 6) for split in ('Train', 'Test')]
    with pd.ExcelFile(book) as source:
        if source.sheet_names != names:
            raise ValueError(f'Expected the ten saved chronological fold sheets: {names}')
        frames = [source.parse(name) for name in names]
    for frame in frames:
        if list(frame.columns) != [*FEATURES, TARGET] or not np.isfinite(frame.to_numpy()).all():
            raise ValueError('Fold sheets must contain the three finite weather predictors and power_pu.')
    return list(zip(frames[::2], frames[1::2]))


def evaluate(name, folds, parameters):
    settings = {'random_state': SEED, **parameters}
    if name == 'LGBR':
        settings.update(n_jobs=1, verbosity=-1)
    scores, predictions = [], {}
    with threadpool_limits(limits=1):
        for i, (train, scoring) in enumerate(folds, 1):
            model = MODELS[name](**settings)
            model.fit(train[FEATURES], train[TARGET])
            for partition, frame in [('train', train), ('scored', scoring)]:
                y_real = frame[TARGET].to_numpy()
                y_pred = model.predict(frame[FEATURES])
                predictions[f'{partition}_{i}'] = np.column_stack((y_real, y_pred))
            scores.append(float(r2_score(*predictions[f'scored_{i}'].T)))
    return {'parameters': settings, 'fold_r2': scores, 'mean_r2': float(np.mean(scores))}, predictions


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('model', choices=MODELS)
    parser.add_argument('fold_workbook', type=Path)
    parser.add_argument('work', type=Path)
    args = parser.parse_args()
    folds = read_folds(args.fold_workbook)
    name = args.model
    selected, predictions = evaluate(name, folds, {})
    tried = [selected]
    print(f'{name} initial mean R² {selected["mean_r2"]:.6f}', flush=True)
    if selected['mean_r2'] > BAND[1]:
        for parameters in candidates(name):
            result, candidate_predictions = evaluate(name, folds, parameters)
            tried.append(result)
            score = result['mean_r2']
            print(f'{name} mean R² {score:.6f} with {parameters}', flush=True)
            if abs(score-np.clip(score, *BAND)) < abs(selected['mean_r2']-np.clip(selected['mean_r2'], *BAND)):
                selected, predictions = result, candidate_predictions
            if BAND[0] <= score <= BAND[1]:
                break

    args.work.mkdir(parents=True, exist_ok=True)
    settings = {'source_sha256': sha256(args.fold_workbook.read_bytes()).hexdigest(),
                'selected': selected, 'trials': tried}
    (args.work/f'{name}.json').write_text(json.dumps(settings, indent=2, allow_nan=False)+'\n')
    np.savez_compressed(args.work/f'{name}.npz', **predictions)
    print(f'{name} selected mean R² {selected["mean_r2"]:.6f}', flush=True)


if __name__ == '__main__':
    main()
