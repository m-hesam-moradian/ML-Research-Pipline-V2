"""Report SGB R² on the full training pool's frozen forward folds."""
import argparse
from concurrent.futures import ProcessPoolExecutor
from hashlib import sha256
import json
from multiprocessing import get_context
from pathlib import Path

import numpy as np
import pandas as pd

from benchmark import FEATURES, TARGET, fit_fold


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
    scores = []
    with np.load(args.work/'indices.npz') as indices, ProcessPoolExecutor(
        max_workers=2, mp_context=get_context('spawn')
    ) as pool:
        tasks = []
        for number in range(1, 6):
            train, test = indices[f'fold_{number}_train'], indices[f'fold_{number}_test']
            future = pool.submit(fit_fold, number, x[train], y[train], x[test], y[test])
            tasks.append((number, test, future))
        for number, test, future in tasks:
            predictions, score = future.result()
            residual = y[test]-predictions
            independent = 1 - np.square(residual).sum()/np.square(y[test]-y[test].mean()).sum()
            assert np.isclose(independent, score, rtol=1e-13)
            arrays[f'predicted_{number}'] = predictions
            scores.append(score)
    results = {'fold_r2': scores, 'mean_r2': float(np.mean(scores))}
    np.savez_compressed(args.work/'predictions.npz', **arrays)
    (args.work/'cv_results.json').write_text(json.dumps(results, indent=2, allow_nan=False)+'\n')
    print(f'Mean R² {results["mean_r2"]:.6f}')


if __name__ == '__main__':
    main()
