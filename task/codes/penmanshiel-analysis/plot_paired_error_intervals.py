"""Plot the simultaneous paired intervals for the validation-selected models."""

import argparse
from itertools import combinations
import json
from pathlib import Path

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.ticker import FormatStrFormatter, MaxNLocator
import numpy as np

from plot_best_model_metrics import best_models


def get_contrasts(report, selected):
    primary = str(report['primary_hours'])
    by_part = {}
    for part, data in report['partitions'].items():
        pairs = {(row['a'], row['b'], row['metric']): row for row in data['pairs']}
        by_part[part] = {}
        for metric in ('MAE', 'RMSE'):
            contrasts = []
            for a, b in combinations(selected, 2):
                if (a, b, metric) in pairs:
                    result = pairs[a, b, metric]
                    contrasts.append([result['delta'], *result['intervals'][primary]])
                else:
                    result = pairs[b, a, metric]
                    low, high = result['intervals'][primary]
                    contrasts.append([-result['delta'], -high, -low])
            by_part[part][metric] = np.asarray(contrasts)
    return by_part


def plot(results, selected, figure_dir):
    labels = [f'{a} − {b}' for a, b in combinations(selected, 2)]
    plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 9, 'svg.fonttype': 'none',
                         'svg.hashsalt': 'penmanshiel-paired-errors'})
    fig, grid = plt.subplots(2, 2, sharey=True, figsize=(9.6, 5.2))
    fig.subplots_adjust(left=.245, right=.985, bottom=.145, top=.78, hspace=.53, wspace=.23)
    fig.text(.245, .94, 'Paired error differences', va='top', fontsize=18, weight='bold', color='#192632')
    fig.text(.245, .864, '95% simultaneous intervals · 12-hour blocks · One model per family selected by validation R²',
             va='top', fontsize=9, color='#4D5C69')
    for column, metric in enumerate(('MAE','RMSE')):
        limit = max(np.abs(block[metric][:, 1:]).max() for block in results.values()) * 1.10
        for row, (part, by_metric) in enumerate(results.items()):
            ax = grid[row, column]
            score, lower, upper = by_metric[metric].T
            y = np.arange(len(score))
            ax.errorbar(score, y, xerr=np.vstack((score-lower, upper-score)), fmt='o',
                        color='#235C8C', markersize=4, capsize=3, elinewidth=1.25, zorder=3)
            ax.axvline(0, color='#9B532C', linestyle='--', linewidth=.9)
            ax.set_title(f'{part} {metric}', loc='left', weight='bold', fontsize=10)
            ax.set_xlim(-limit, limit)
            ax.set_ylim(len(labels)-.45, -.55)
            ax.set_yticks(y, labels)
            ax.tick_params(axis='y', length=0, pad=8, labelsize=8)
            ax.tick_params(axis='x', labelsize=8, length=3, color='#A6B0B9')
            ax.xaxis.set_major_locator(MaxNLocator(5, symmetric=True))
            ax.xaxis.set_major_formatter(FormatStrFormatter('%.3f'))
            ax.grid(axis='x', color='#D9E1E7', linewidth=.65)
            ax.spines[['left', 'right', 'top']].set_visible(False)
            ax.spines['bottom'].set_color('#A6B0B9')
            if row == 1:
                ax.set_xlabel('Error difference (p.u.)', fontsize=8)
    fig.text(.245, .040, 'Negative differences favor the first model.', color='#4D5C69', fontsize=8)
    figure_dir.mkdir(parents=True, exist_ok=True)
    stem = figure_dir/'Paired_Error_Differences'
    fig.savefig(stem.with_suffix('.png'), dpi=300)
    svg = stem.with_suffix('.svg')
    fig.savefig(svg, metadata={'Date': None})
    svg.write_text('\n'.join(line.rstrip() for line in svg.read_text(encoding='utf-8').splitlines())+'\n', encoding='utf-8')
    plt.close(fig)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('results_json', type=Path)
    parser.add_argument('figure_dir', type=Path)
    args = parser.parse_args()
    report = json.loads(args.results_json.read_text(encoding='utf-8'))
    selected = list(best_models(args.workbook))
    plot(get_contrasts(report, selected), selected, args.figure_dir)


if __name__ == '__main__':
    main()
