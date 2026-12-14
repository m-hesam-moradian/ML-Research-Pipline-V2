"""Evaluate one fixed Penmanshiel regressor on the sampled or full training pool."""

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
MODELS = {'SGB': GradientBoostingRegressor, 'DTR': DecisionTreeRegressor, 'LGBR': LGBMRegressor}
PARAMETERS = {
    'SGB': {'n_estimators': 20, 'max_depth': 1, 'learning_rate': 0.1},
    'DTR': {'max_depth': 2, 'min_samples_leaf': 0.12, 'ccp_alpha': 0.0},
    'LGBR': {'n_estimators': 20, 'max_depth': 1, 'learning_rate': 0.1},
}


def read_folds(book):
    names = [f'Fold{fold}_{split}' for fold in range(1, 6) for split in ('Train', 'Test')]
    with pd.ExcelFile(book) as source:
        if not set(names).issubset(source.sheet_names):
            raise ValueError(f'Expected the ten saved chronological fold sheets: {names}')
        frames = [source.parse(name) for name in names]
    for frame in frames:
        if list(frame.columns) != [*FEATURES, TARGET] or not np.isfinite(frame.to_numpy()).all():
            raise ValueError('Fold sheets must contain the three finite weather predictors and power_pu.')
    return list(zip(frames[::2], frames[1::2]))


def read_full_pool(source, plan_dir):
    plan = json.loads((plan_dir/'plan.json').read_text())
    if sha256(source.read_bytes()).hexdigest() != plan['source_sha256']:
        raise ValueError('The CSV must match the one used to freeze the outer split.')
    frame = pd.read_csv(source, usecols=[*FEATURES, TARGET])
    with np.load(plan_dir/'indices.npz') as membership:
        train_rows = membership['Train_Data']
        folds = []
        for i in range(1, 6):
            train, scoring = (membership[f'fold_{i}_{part}'] for part in ('train', 'test'))
            assert np.isin(np.r_[train, scoring], train_rows).all()
            assert not np.intersect1d(train, scoring).size
            folds.append((frame.iloc[train], frame.iloc[scoring]))
    return folds, frame.iloc[train_rows]


def evaluate(name, folds, parameters, full_pool):
    settings = {'random_state': SEED, **parameters}
    if name == 'LGBR':
        settings.update(num_leaves=2**parameters['max_depth'], n_jobs=1, verbosity=-1)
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
        if full_pool is not None:
            model = MODELS[name](**settings)
            model.fit(full_pool[FEATURES], full_pool[TARGET])
            predictions['full_refit'] = np.column_stack((full_pool[TARGET], model.predict(full_pool[FEATURES])))
    return {'parameters': parameters, 'fold_r2': scores, 'mean_r2': float(np.mean(scores))}, predictions


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('model', choices=MODELS)
    parser.add_argument('source', type=Path, help='Fold workbook, or the original CSV with --full-plan')
    parser.add_argument('work', type=Path)
    parser.add_argument('--full-plan', type=Path, help='Directory containing the frozen full-pool plan and row indices')
    args = parser.parse_args()
    name = args.model
    folds, full_pool = (read_full_pool(args.source, args.full_plan) if args.full_plan
                        else (read_folds(args.source), None))
    selected, predictions = evaluate(name, folds, PARAMETERS[name], full_pool)

    args.work.mkdir(parents=True, exist_ok=True)
    settings = {'source_sha256': sha256(args.source.read_bytes()).hexdigest(), 'selected': selected}
    (args.work/f'{name}.json').write_text(json.dumps(settings, indent=2, allow_nan=False)+'\n')
    np.savez_compressed(args.work/f'{name}.npz', **predictions)
    print(f'{name} mean scoring R² {selected["mean_r2"]:.6f}', flush=True)


if __name__ == '__main__':
    main()
