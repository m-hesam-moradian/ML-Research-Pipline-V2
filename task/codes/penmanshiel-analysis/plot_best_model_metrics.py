"""Export separate validation and test figures for the best model in each family."""

import argparse
from math import ceil, floor, isfinite
from pathlib import Path

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.ticker import FormatStrFormatter, MultipleLocator
from openpyxl import load_workbook


FAMILIES = ('SGB', 'DTR', 'LGBR')
PARTITIONS = (('Validation', 17751), ('Test', 17766))
METRICS = ('R²', 'RMSE', 'MAE')
COLORS = ('#24678D', '#AE502B', '#247960')


def best_models(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = list(workbook['Model_Comparison'].iter_rows(min_row=5, max_row=14, max_col=8, values_only=True))
    finally:
        workbook.close()
    expected = ('Model', 'Mean fold R²', *(f'{part} {metric}' for part, _ in PARTITIONS for metric in METRICS))
    if rows[0] != expected:
        raise ValueError(f'Unexpected Model_Comparison headers: {rows[0]}')
    models = {row[0]: dict(zip(expected[1:], row[1:])) for row in rows[1:]}
    required = {family+suffix for family in FAMILIES for suffix in ('', ' + FOA', ' + OOA')}
    if models.keys() != required or not all(isfinite(x) for scores in models.values() for x in scores.values()):
        raise ValueError('Expected finite scores for the three baselines and six optimizer variants.')
    leaders = [
        max((name for name in models if name.split(' + ')[0] == family),
            key=lambda name: models[name]['Validation R²'])
        for family in FAMILIES
    ]
    return {name: models[name] for name in leaders}


def shared_limits(scores):
    values = {metric: [model[f'{part} {metric}'] for model in scores.values() for part, _ in PARTITIONS]
              for metric in METRICS}
    r2 = values['R²']
    return {
        'R²': (floor((min(r2)-0.0007)*1000)/1000, ceil((max(r2)+0.0014)*1000)/1000),
        **{metric: (0, ceil(max(values[metric])*1.15*100)/100) for metric in ('RMSE','MAE')},
    }


def plot(partition, count, scores, limits, output):
    fig, axes = plt.subplots(1, 3, figsize=(9.4, 3.2), sharey=True)
    fig.subplots_adjust(left=.14, right=.985, bottom=.22, top=.69, wspace=.23)
    fig.text(.14, .92, f'{partition} performance', ha='left', va='top', fontsize=19, weight='bold', color='#192632')
    fig.text(.14, .82, f'{count:,} observations  ·  One model per family selected by validation R²',
             ha='left', va='top', fontsize=9, color='#4D5C69')
    for metric, ax in zip(METRICS, axes):
        vals = [model[f'{partition} {metric}'] for model in scores.values()]
        y = range(len(vals))
        if metric == 'R²':
            ax.scatter(vals, y, color=COLORS, s=52, zorder=3)
        else:
            ax.barh(y, vals, height=.42, color=COLORS, zorder=3)
        ax.set_xlim(*limits[metric])
        ax.set_ylim(len(vals)-.45, -.55)
        ax.set_title(metric if metric == 'R²' else f'{metric} (p.u.)', loc='left', fontsize=11, weight='bold', pad=8)
        ax.set_xlabel('Higher is better' if metric == 'R²' else 'Lower is better', fontsize=8, color='#4D5C69', labelpad=5)
        ax.set_yticks(y, list(scores))
        ax.tick_params(axis='y', length=0, pad=9)
        ax.tick_params(axis='x', labelsize=8, length=3, color='#A6B0B9')
        ax.xaxis.set_major_locator(MultipleLocator(.002 if metric == 'R²' else .01))
        ax.xaxis.set_major_formatter(FormatStrFormatter('%.3f' if metric == 'R²' else '%.2f'))
        ax.grid(axis='x', color='#D9E1E7', linewidth=.65)
        ax.spines[['left', 'right', 'top']].set_visible(False)
        ax.spines['bottom'].set_color('#A6B0B9')
        for i, val in enumerate(vals):
            ax.annotate(f'{val:.5f}', (val, i), xytext=(5, 0), textcoords='offset points',
                        va='center', color='#192632', fontsize=8)
    stem = output/f'Best_Models_{partition}_Metrics'
    fig.savefig(stem.with_suffix('.png'), dpi=300)
    svg = stem.with_suffix('.svg')
    fig.savefig(svg, metadata={'Date': None})
    svg.write_text('\n'.join(line.rstrip() for line in svg.read_text(encoding='utf-8').splitlines())+'\n', encoding='utf-8')
    plt.close(fig)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    scores = best_models(args.workbook)
    limits = shared_limits(scores)
    args.output.mkdir(parents=True, exist_ok=True)
    plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 9, 'svg.fonttype': 'none',
                         'svg.hashsalt': 'penmanshiel-best-model-metrics'})
    for partition, count in PARTITIONS:
        plot(partition, count, scores, limits, args.output)
        for name, model in scores.items():
            print(partition, name, *(f'{model[f"{partition} {metric}"]:.5f}' for metric in METRICS))


if __name__ == '__main__':
    main()
