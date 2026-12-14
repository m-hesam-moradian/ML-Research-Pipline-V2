"""Run exploratory Wilcoxon tests on paired, non-overlapping holdout blocks."""

import argparse
from functools import lru_cache
from itertools import combinations
import json
from pathlib import Path

import numpy as np
from openpyxl import load_workbook
from scipy.stats import rankdata
from threadpoolctl import threadpool_limits

from compare_paired_errors import NAMES, PARTITIONS, TARGET, load_inputs, metrics, predictions, timestamp_totals
from plot_best_model_metrics import best_models


BLOCK_HOURS = (24, 12)
METRICS = ('MAE', 'RMSE')


@lru_cache(maxsize=256)
def rank_sum_distribution(ranks):
    counts = np.zeros(sum(ranks)+1, dtype=np.int64)
    counts[0] = 1
    for rank in ranks:
        counts[rank:] += counts[:-rank].copy()
    return counts


def signed_rank(differences):
    # Treat differences below the precision of the saved reports as numerical ties.
    differences = np.round(differences, 12)
    nonzero = differences[differences != 0]
    if not len(nonzero):
        return 0.0, 1.0, 0
    # Double average ranks so exact subset-sum counts also work for tied magnitudes.
    ranks = np.rint(2*rankdata(np.abs(nonzero), method='average')).astype(int)
    positive = ranks[nonzero > 0].sum()
    statistic = min(positive, ranks.sum()-positive)
    counts = rank_sum_distribution(tuple(sorted(ranks)))
    p = min(1.0, 2*counts[:statistic+1].sum() / (2**len(nonzero)))
    return float(statistic/2), float(p), len(nonzero)


def holm(p):
    order = np.argsort(p)
    corrected = np.empty_like(p)
    corrected[order] = np.minimum(1, np.maximum.accumulate(p[order]*np.arange(len(p), 0, -1)))
    return corrected


def compare(grouped, hours):
    length = hours*6
    count = len(grouped)//length
    totals = grouped[:count*length].reshape(count, length, -1).sum(axis=1)
    scores = metrics(totals)
    pairs = []
    for j, metric in enumerate(METRICS):
        for a,b in combinations(range(len(NAMES)), 2):
            differences = scores[:,a,j] - scores[:,b,j]
            w, p, n = signed_rank(differences)
            pairs.append({'a':NAMES[a], 'b':NAMES[b], 'metric':metric, 'n':n, 'w':w, 'p':p,
                          'median_difference':float(np.median(differences))})
    adjusted = holm(np.array([pair['p'] for pair in pairs]))
    for pair, p in zip(pairs, adjusted):
        pair['p_holm'] = float(p)
    return {'hours': hours, 'full_blocks': count, 'used_timestamps': count*length,
            'omitted_timestamps': len(grouped)-count*length, 'used_rows': int(totals[:,0].sum()), 'pairs': pairs}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('source_csv', type=Path)
    parser.add_argument('split_work', type=Path)
    parser.add_argument('output_dir', type=Path)
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    data = load_inputs(args.source_csv, args.split_work)
    workbook = load_workbook(args.workbook, read_only=True, data_only=True)
    try:
        with threadpool_limits(limits=1):
            predicted = predictions(workbook, data)
    finally:
        workbook.close()
    selected = list(best_models(args.workbook))
    report, vectors = {}, {}
    for name in PARTITIONS:
        block = data[name]
        actual = block[TARGET].to_numpy()
        times, grouped = timestamp_totals(block['timestamp'], actual, predicted[name])
        report[name] = {'observations': len(actual), 'timestamps': len(times),
                        'block_tests': [compare(grouped, hours) for hours in BLOCK_HOURS]}
        vectors[f'{name} actual'] = actual
        for model in selected:
            vectors[f'{name} {model}'] = predicted[name][:,NAMES.index(model)]
        for batch in report[name]['block_tests']:
            significant = sum(item['p_holm'] < .05 for item in batch['pairs'])
            print(f"{name} | {batch['hours']}h | {batch['full_blocks']} blocks | {significant} Holm-adjusted p-values below 0.05")
    (args.output_dir/'wilcoxon.json').write_text(json.dumps(report,indent=2,allow_nan=False)+'\n', encoding='utf-8')
    np.savez_compressed(args.output_dir/'residual_vectors.npz', **vectors)


if __name__ == '__main__':
    main()
