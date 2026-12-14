"""Compare Penmanshiel holdout errors with a paired time-block bootstrap."""

import argparse
from hashlib import sha256
from itertools import combinations
import json
from pathlib import Path
import sys

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from threadpoolctl import threadpool_limits

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'penmanshiel-single'))
from fit import FEATURES, MODELS, PARAMETERS, SEED, TARGET


FAMILIES = ('SGB', 'DTR', 'LGBR')
VARIANTS = ('', ' + FOA', ' + OOA')
NAMES = [family + suffix for family in FAMILIES for suffix in VARIANTS]
PARTITIONS = ('Validation', 'Test')
METRICS = ('MAE', 'RMSE', 'R²')
BLOCK_HOURS = (6, 12, 24)
PRIMARY_HOURS = 12
BOOTSTRAP_SEED = 836


def load_inputs(source, plan_dir):
    plan = json.loads((plan_dir / 'plan.json').read_text(encoding='utf-8'))
    if sha256(source.read_bytes()).hexdigest() != plan['source_sha256']:
        raise ValueError('The CSV differs from the one used to freeze the outer split.')
    raw = pd.read_csv(source, usecols=[*FEATURES, TARGET, 'timestamp'])
    raw['timestamp'] = pd.to_datetime(raw['timestamp'], format='%m/%d/%Y %H:%M', errors='raise')
    with np.load(plan_dir / 'indices.npz') as membership:
        data = {part: raw.iloc[membership[f'{part}_Data']] for part in ('Train', *PARTITIONS)}
    return data


def predictions(workbook, data):
    """Use recorded optimizer predictions and reproduce the locked baselines."""
    preds = {part: {} for part in PARTITIONS}
    train = data['Train']
    for model, params in PARAMETERS.items():
        settings = {'random_state': SEED, **params}
        if model == 'LGBR':
            settings.update(num_leaves=2**settings['max_depth'], n_jobs=1, verbosity=-1)
        fitted = MODELS[model](**settings).fit(train[FEATURES], train[TARGET])
        for part in PARTITIONS:
            preds[part][model] = fitted.predict(data[part][FEATURES])

    first_holdout = len(train)+3
    last_holdout = first_holdout + sum(len(data[part]) for part in PARTITIONS)-1
    for name in (name for name in NAMES if ' + ' in name):
        sheet = workbook[name]
        header = next(sheet.iter_rows(min_row=2, max_row=2, max_col=4, values_only=True))
        if header != ('y_real', 'y_pred', 'Set', 'Row in split'):
            raise ValueError(f'Unexpected prediction headers in {name}.')
        rows = list(sheet.iter_rows(min_row=first_holdout, max_row=last_holdout, max_col=4, values_only=True))
        offset = 0
        for part in PARTITIONS:
            target = data[part][TARGET].to_numpy()
            observed, predicted, groups, row_numbers = zip(*rows[offset:offset+len(target)])
            if any(label != part for label in groups):
                raise ValueError(f'{name} has misplaced {part.lower()} rows.')
            np.testing.assert_array_equal(row_numbers, np.arange(2, len(target)+2))
            np.testing.assert_allclose(observed, target, atol=5e-14, rtol=0, err_msg=f'{name} {part} alignment')
            preds[part][name] = np.asarray(predicted, dtype=float)
            offset += len(target)
        print(f'Aligned {name} with both original holdouts.', flush=True)
    return {part: np.column_stack([preds[part][name] for name in NAMES]) for part in PARTITIONS}


def timestamp_totals(timestamps, target, forecast):
    times, inverse = np.unique(timestamps.to_numpy(), return_inverse=True)
    if not np.all(np.diff(times) == np.timedelta64(10, 'm')):
        raise ValueError('Expected consecutive 10-minute timestamps within each holdout.')
    error = forecast-target[:, None]
    values = np.column_stack((np.ones(len(target)), target, target**2, np.abs(error), error**2))
    if not np.isfinite(values).all():
        raise ValueError('The observed and predicted values must be finite.')
    grouped = np.zeros((len(times), values.shape[1]))
    np.add.at(grouped, inverse, values)
    return times, grouped


def metrics(totals):
    n = totals[..., 0, None]
    sst = totals[..., 2, None] - np.square(totals[..., 1, None])/n
    if np.any(sst <= 0):
        raise ValueError('The observed power has zero variation in a bootstrap replicate.')
    absolute, squared = np.split(totals[..., 3:], 2, axis=-1)
    return np.stack((absolute/n, np.sqrt(squared/n), 1 - squared/sst), axis=-1)


def bootstrap(grouped, hours, repetitions, rng):
    """Resample the same consecutive timestamp blocks for all nine models."""
    n = len(grouped)
    length = hours*6
    full, remainder = divmod(n, length)
    prefix = np.vstack((np.zeros((1, grouped.shape[1])), np.cumsum(np.vstack((grouped, grouped)), axis=0)))
    result = []
    for first in range(0, repetitions, 200):
        size = min(200, repetitions-first)
        start = rng.integers(n, size=(size, full))
        draws = np.sum(prefix[start+length] - prefix[start], axis=1)
        if remainder:
            start = rng.integers(n, size=size)
            draws += prefix[start+remainder] - prefix[start]
        result.append(metrics(draws))
    return np.concatenate(result)


def simultaneous_intervals(point, draws, first, second):
    point_delta = point[first, :2]-point[second, :2]
    draw_delta = draws[:, first, :2]-draws[:, second, :2]
    deviation = draw_delta-point_delta
    scaling = np.std(draw_delta, axis=0, ddof=1)
    if np.any(scaling <= 0):
        raise ValueError('An error contrast has zero bootstrap variability.')
    extremes = np.max(np.abs(deviation/scaling), axis=(1, 2))
    cutoff = np.quantile(extremes, .95)
    lower, upper = point_delta-cutoff*scaling, point_delta+cutoff*scaling
    observed = np.abs(point_delta/scaling)
    adjusted_p = (1 + np.sum(extremes[:, None, None] >= observed, axis=0))/(len(extremes)+1)
    return lower, upper, adjusted_p


def analyze(data, predicted, workbook, repetitions):
    reference = {row[0]: row[1:] for row in workbook['Model_Comparison'].iter_rows(
        min_row=6, max_row=14, min_col=1, max_col=8, values_only=True)}
    first, second = np.asarray(list(combinations(range(len(NAMES)), 2))).T
    output = {'repetitions': repetitions, 'seed': BOOTSTRAP_SEED, 'primary_hours': PRIMARY_HOURS, 'partitions': {}}
    for i, part in enumerate(PARTITIONS):
        frame = data[part]
        times, grouped = timestamp_totals(frame['timestamp'], frame[TARGET].to_numpy(), predicted[part])
        point = metrics(grouped.sum(axis=0))
        start = 1+3*i
        reported = np.asarray([reference[name][start:start+3] for name in NAMES])
        np.testing.assert_allclose(point[:, [2,1,0]], reported, atol=1e-10, rtol=0, err_msg=part)
        tests = {}
        for hours in BLOCK_HOURS:
            rng = np.random.default_rng(np.random.SeedSequence([BOOTSTRAP_SEED, i, hours]))
            draws = bootstrap(grouped, hours, repetitions, rng)
            tests[hours] = simultaneous_intervals(point, draws, first, second)
            if hours == PRIMARY_HOURS:
                model_bounds = np.quantile(draws, [.025,.975], axis=0)
        lower, upper, pvalues = tests[PRIMARY_HOURS]
        models = [{'model': name, **{key: [float(point[k,j]), *model_bounds[:,k,j].tolist()]
                                     for j, key in enumerate(METRICS)}} for k, name in enumerate(NAMES)]
        pairs = []
        for k, (a, b) in enumerate(zip(first, second)):
            for j, metric in enumerate(METRICS[:2]):
                both = {str(hours): [float(lo[k,j]), float(hi[k,j])] for hours, (lo, hi, _) in tests.items()}
                stable = ('A lower' if all(interval[1] < 0 for interval in both.values())
                          else 'B lower' if all(interval[0] > 0 for interval in both.values())
                          else 'Unresolved')
                pairs.append({'a': NAMES[a], 'b': NAMES[b], 'metric': metric, 'delta': float(point[a,j]-point[b,j]),
                              'intervals': both, 'p_adjusted': float(pvalues[k,j]), 'stable': stable})
        output['partitions'][part] = {'observations': len(frame), 'timestamps': len(times),
                                     'models': models, 'pairs': pairs}
    return output


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('source_csv', type=Path)
    parser.add_argument('split_work', type=Path)
    parser.add_argument('output_json', type=Path)
    parser.add_argument('--repetitions', default=10000, type=int)
    args = parser.parse_args()
    if args.repetitions < 100:
        parser.error('Use at least 100 bootstrap repetitions.')
    data = load_inputs(args.source_csv, args.split_work)
    workbook = load_workbook(args.workbook, read_only=True, data_only=True)
    try:
        with threadpool_limits(limits=1):
            result = analyze(data, predictions(workbook, data), workbook, args.repetitions)
    finally:
        workbook.close()
    args.output_json.write_text(json.dumps(result, indent=2, allow_nan=False)+'\n', encoding='utf-8')
    for name, result in result['partitions'].items():
        print(f"{name} | {result['observations']:,} paired rows | {result['timestamps']:,} timestamps | {len(result['pairs'])} contrasts")


if __name__ == '__main__':
    main()
