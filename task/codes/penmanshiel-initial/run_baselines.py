"""Fit the default and fixed lower-capacity baselines on the frozen forward folds."""
import argparse
from concurrent.futures import ProcessPoolExecutor
from hashlib import sha256
import json
from multiprocessing import get_context
from pathlib import Path

import numpy as np
import pandas as pd

from benchmark import FEATURES, SEED, TARGET, fit_fold

SIMPLE = {'n_estimators': 20, 'max_depth': 1}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('work', type=Path)
    args = parser.parse_args()
    plan = json.loads((args.work/'plan.json').read_text())
    assert sha256(args.source.read_bytes()).hexdigest() == plan['source_sha256']
    raw = pd.read_csv(args.source, usecols=[*FEATURES, TARGET])
    x, y = raw[FEATURES].to_numpy(), raw[TARGET].to_numpy()
    arrays = {}
    results = {}

    def run(label, settings, pool, indices):
        print(f'Running {label}', flush=True)
        tasks = []
        for number in range(1, 6):
            train, test = indices[f'fold_{number}_train'], indices[f'fold_{number}_test']
            tasks.append((number, test, pool.submit(fit_fold, number, x[train], y[train], x[test], y[test], settings)))
        folds = []
        for number, test, future in tasks:
            p, score = future.result()
            residual = y[test]-p
            independent = 1 - np.square(residual).sum()/np.square(y[test]-y[test].mean()).sum()
            assert np.isclose(independent, score, rtol=1e-13)
            arrays[f'{label}_{number}'] = p
            folds.append({'r2': score, 'rmse': float(np.sqrt(np.square(residual).mean())),
                          'mae': float(np.abs(residual).mean())})
        results[label] = {
            'settings': {'random_state': SEED, **settings}, 'fold_scores': folds,
            'mean': {name: float(np.mean([row[name] for row in folds])) for name in ('r2','rmse','mae')},
            'r2_sample_sd': float(np.std([row['r2'] for row in folds], ddof=1)),
        }

    with np.load(args.work/'indices.npz') as indices, ProcessPoolExecutor(
        max_workers=2, mp_context=get_context('spawn')
    ) as pool:
        run('Default', {}, pool, indices)
        if results['Default']['mean']['r2'] > 0.90:
            run('Lower capacity', SIMPLE, pool, indices)
    np.savez_compressed(args.work/'predictions.npz', **arrays)
    (args.work/'cv_results.json').write_text(json.dumps(results, indent=2, allow_nan=False)+'\n')
    print({name: row['mean'] for name,row in results.items()})


if __name__ == '__main__':
    main()
