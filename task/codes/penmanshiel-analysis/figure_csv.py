"""Export the data behind every EI-836 figure and render the figures from CSV."""

import argparse
import csv
from itertools import combinations
import json
from pathlib import Path
import subprocess

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np

import error_frequencies as frequency
import plot_best_model_metrics as metrics
import plot_paired_error_intervals as paired
import plot_residual_diagnostics as residual
import plot_sensitivity as sensitivity


PARTITIONS = ('Validation', 'Test')
DIAGNOSTIC = {part: f'{part}_Residuals_and_Distributions' for part in PARTITIONS}
BASE_STYLE = {'font.family': 'DejaVu Sans', 'font.size': 9, 'svg.fonttype': 'none'}


def read_csv(folder, stem):
    with (folder/f'{stem}.csv').open(encoding='utf-8', newline='') as handle:
        return list(csv.DictReader(handle))


def save_csv(folder, stem, header, rows):
    with (folder/f'{stem}.csv').open('w', encoding='utf-8', newline='') as handle:
        writer = csv.writer(handle)
        writer.writerow(header)
        writer.writerows(rows)


def load_json(folder, name):
    return json.loads((folder/f'{name}.json').read_text(encoding='utf-8'))


def export_csvs(source, folder, flowchart):
    folder.mkdir(parents=True, exist_ok=True)
    summary = load_json(source, 'results')
    models = summary['selected_by_validation_r2']
    scores = {r['model']: r for r in summary['results']}
    actual, forecasts = {}, {}
    predictions = read_csv(source, 'predictions_all_models')
    for part in PARTITIONS:
        rows = [r for r in predictions if r['partition'] == part]
        actual[part] = np.array([float(r['power_pu']) for r in rows])
        forecasts[part] = [np.array([float(r[m]) for r in rows]) for m in models]
        save_csv(folder, f'Best_Models_{part}_Metrics', ('model', 'observations', 'r2', 'rmse', 'mae'),
                 ((m, len(rows), *(scores[m][f'{part.lower()}_{key}'] for key in ('r2','rmse','mae'))) for m in models))
        points = list(zip(actual[part], *forecasts[part], strict=True))
        header = ('observed', *(f'{m} predicted' for m in models))
        save_csv(folder, DIAGNOSTIC[part], header, points)
        if part == 'Test':
            save_csv(folder, 'Test_Residuals', header, points)
    scale = residual.diagnostic_scale(actual, forecasts)
    for part in PARTITIONS:
        save_csv(folder, DIAGNOSTIC[part]+'_Bins', ('model', 'series', 'left_edge', 'right_edge', 'count', 'share_pct'),
                 diagnostic_bins(models, actual[part], forecasts[part], scale))
    _, _, legacy_bins = legacy_scale(actual['Test'], forecasts['Test'])
    save_csv(folder, 'Test_Residuals_Bins', ('model', 'left_edge', 'right_edge', 'count'),
             ((model, low, high, count) for model, predicted in zip(models, forecasts['Test'])
              for low, high, count in zip(legacy_bins[:-1], legacy_bins[1:],
                                         np.histogram(predicted-actual['Test'], bins=legacy_bins)[0])))

    bootstrap = load_json(source, 'paired_results')
    contrasts = paired.get_contrasts(bootstrap, models)
    save_csv(folder, 'Paired_Error_Differences', ('partition', 'metric', 'model_a', 'model_b', 'difference',
                                                 'lower_95', 'upper_95', 'block_hours'),
             ((part, metric, a, b, *bounds, bootstrap['primary_hours']) for part in PARTITIONS
              for metric, values in contrasts[part].items()
              for (a,b), bounds in zip(combinations(models, 2), values, strict=True)))
    report = load_json(source, 'frequencies')
    save_csv(folder, 'Error_Frequencies', ('partition', 'error_type', 'bin_index', 'bin_label', 'lower_edge',
                                           'upper_edge', 'model', 'count', 'rows', 'share'),
             ((part, kind, i, label, edges[i], edges[i+1], model, data['values'][model][kind][i], data['rows'],
               data['values'][model][kind][i]/data['rows'])
              for part, data in report['partitions'].items()
              for kind, edges, labels in [('signed', frequency.SIGNED_EDGES, frequency.SIGNED_LABELS),
                                          ('absolute', frequency.ABS_EDGES, frequency.ABS_LABELS)]
              for model in models for i, label in enumerate(labels)))
    effects = load_json(source, 'sensitivity')
    anova = {(r[0],r[1]):r[5] for r in effects['anova'] if r[2] == 1}
    save_csv(folder, 'Sensitivity_FAST_ANOVA', ('model', 'predictor', 'efast_s1', 'anova_main_effect',
                                               'efast_s1_pct', 'anova_main_effect_pct'),
             ((m, feature, index, anova[m,feature], 100*index, 100*anova[m,feature])
              for m, feature, index, *_ in effects['fast']))
    save_csv(folder, 'Optimizer_Convergence', ('model', 'iteration', 'best_mean_r2_so_far'),
             ((r['model'], r['iteration'], r['best_mean_r2_so_far']) for r in read_csv(source, 'convergence')))
    if flowchart:
        save_csv(folder, 'Flowchart_836', ('line', 'graphviz_dot'), enumerate(flowchart.read_text().splitlines(), 1))


def diagnostic_bins(models, observed, forecasts, scale):
    _, _, power_bins, residual_bins, _, _ = scale
    for model, predicted in zip(models, forecasts, strict=True):
        for series, values, edges in [('Residual', predicted-observed, residual_bins),
                                       ('Observed', observed, power_bins), ('Predicted', predicted, power_bins)]:
            counts = np.histogram(values, bins=edges)[0]
            for low, high, count in zip(edges[:-1], edges[1:], counts, strict=True):
                yield model, series, low, high, count, 100*count/len(values)


def read_points(folder, stem):
    rows = read_csv(folder, stem)
    data = np.array([[float(value) for value in row.values()] for row in rows]).T
    return [header.removesuffix(' predicted') for header in list(rows[0])[1:]], data[0], data[1:]


def plot_convergence(rows, output):
    colors = {'FOA': '#235C8C', 'OOA': '#AC5727'}
    plt.rcParams.update({'font.size': 10, 'axes.spines.top': False, 'axes.spines.right': False,
                         'svg.hashsalt': 'penmanshiel-optimizer-convergence'})
    fig, axes = plt.subplots(1, 3, figsize=(10.8, 3.2), sharey=True, layout='constrained')
    for model, ax in zip(metrics.FAMILIES, axes):
        for optimizer, color in colors.items():
            records = [r for r in rows if r['model'] == f'{model} + {optimizer}']
            ax.step([int(r['iteration']) for r in records], [float(r['best_mean_r2_so_far']) for r in records],
                    where='post', label=optimizer, color=color, lw=1.6)
        ax.set_title(model, fontweight='bold')
        ax.set_xlabel('Iteration')
        ax.set_xlim(1, 200)
        ax.set_ylim(.85, .995)
        ax.grid(axis='y', color='#E1E5EA', linewidth=.6)
    axes[0].set_ylabel('Best mean fold R²')
    axes[-1].legend(frameon=False, loc='lower right')
    svg = output/'Optimizer_Convergence.svg'
    fig.savefig(svg, metadata={'Date': None})
    svg.write_text('\n'.join(line.rstrip() for line in svg.read_text(encoding='utf-8').splitlines())+'\n', encoding='utf-8')
    fig.savefig(output/'Optimizer_Convergence.png', dpi=300)
    plt.close(fig)


def legacy_scale(actual, forecasts):
    residuals = np.asarray(forecasts)-actual
    limit = np.max(np.abs(residuals))*1.02
    return (float(actual.min()), float(actual.max())), limit, np.linspace(-limit, limit, 61)


def plot_test_residuals(models, actual, forecasts, output):
    xlimits, limit, bins = legacy_scale(actual, forecasts)
    plt.rcParams.update({'font.size': 10, 'axes.spines.top': False, 'axes.spines.right': False})
    fig, grid = plt.subplots(2, 3, figsize=(11.4, 5.9), sharey='row', layout='constrained')
    for column, (model, predicted) in enumerate(zip(models, forecasts, strict=True)):
        values = predicted-actual
        scatter, histogram = grid[:, column]
        scatter.hexbin(actual, values, gridsize=42, bins='log', mincnt=1, cmap='Blues',
                       extent=(*xlimits, -limit, limit), linewidths=0)
        scatter.axhline(0, color='#AC5727', lw=.8)
        scatter.set_title(model, fontweight='bold')
        scatter.set_xlim(*xlimits)
        scatter.set_ylim(-limit, limit)
        scatter.set_xlabel('Observed power (p.u.)')
        histogram.hist(values, bins=bins, color='#235C8C')
        histogram.axvline(0, color='#AC5727', lw=.8)
        histogram.set_xlim(-limit, limit)
        histogram.set_xlabel('Prediction − observed (p.u.)')
    grid[0,0].set_ylabel('Prediction − observed (p.u.)')
    grid[1,0].set_ylabel('Test observations')
    fig.savefig(output/'Test_Residuals.png', dpi=300)
    plt.close(fig)


def render_csvs(folder, output):
    output.mkdir(parents=True, exist_ok=True)
    actual, forecasts, scores, sizes = {}, {}, {}, {}
    for part in PARTITIONS:
        models, actual[part], forecasts[part] = read_points(folder, DIAGNOSTIC[part])
        for row in read_csv(folder, f'Best_Models_{part}_Metrics'):
            sizes[part] = int(row['observations'])
            scores.setdefault(row['model'], {}).update({f'{part} {metric}':float(row[key])
                                                        for metric, key in zip(metrics.METRICS, ('r2','rmse','mae'))})
    with plt.rc_context({**BASE_STYLE, 'svg.hashsalt':'penmanshiel-best-model-metrics'}):
        for part in PARTITIONS:
            metrics.plot(part, sizes[part], scores, metrics.shared_limits(scores), output)
    with plt.rc_context({**BASE_STYLE, 'svg.hashsalt':'penmanshiel-residual-diagnostics'}):
        scale = residual.diagnostic_scale(actual, forecasts)
        for part in PARTITIONS:
            residual.diagnostics(part, models, actual[part], forecasts[part], scale, output/DIAGNOSTIC[part])
    with plt.rc_context(BASE_STYLE):
        plot_test_residuals(*read_points(folder, 'Test_Residuals'), output)
    with plt.rc_context(BASE_STYLE):
        plot_convergence(read_csv(folder, 'Optimizer_Convergence'), output)

    rows = read_csv(folder, 'Paired_Error_Differences')
    contrasts = {part: {metric: np.array([[float(r[key]) for key in ('difference','lower_95','upper_95')]
                                          for r in rows if r['partition'] == part and r['metric'] == metric])
                        for metric in ('MAE','RMSE')} for part in PARTITIONS}
    with plt.rc_context(BASE_STYLE):
        paired.plot(contrasts, models, output)

    rows = read_csv(folder, 'Error_Frequencies')
    values = {part: {'rows':sizes[part], 'values':{model: {kind:[int(r['count']) for r in rows
                if (r['partition'],r['model'],r['error_type']) == (part,model,kind)]
                for kind in ('signed','absolute')} for model in models}} for part in PARTITIONS}
    with plt.rc_context(BASE_STYLE):
        frequency.plot({'models':models, 'partitions':values}, output)

    rows = read_csv(folder, 'Sensitivity_FAST_ANOVA')
    effects = {'meta':{'models':models}, 'fast':[(r['model'],r['predictor'],float(r['efast_s1'])) for r in rows],
               'anova':[(r['model'],r['predictor'],1,0,0,float(r['anova_main_effect'])) for r in rows]}
    with plt.rc_context(BASE_STYLE):
        sensitivity.plot(effects, output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    subparsers = parser.add_subparsers(dest='command', required=True)
    export = subparsers.add_parser('export', help='Export the plot inputs from the archived output tables.')
    export.add_argument('results_folder', type=Path)
    export.add_argument('csv_folder', type=Path)
    export.add_argument('--flowchart', type=Path)
    render = subparsers.add_parser('render', help='Render figures using the exported CSV files.')
    render.add_argument('csv_folder', type=Path)
    render.add_argument('figure_folder', type=Path)
    render.add_argument('--flowchart', action='store_true', help='Render the workflow with Graphviz dot.')
    args = parser.parse_args()
    if args.command == 'export':
        export_csvs(args.results_folder, args.csv_folder, args.flowchart)
    else:
        render_csvs(args.csv_folder, args.figure_folder)
        if args.flowchart:
            source = '\n'.join(r['graphviz_dot'] for r in read_csv(args.csv_folder, 'Flowchart_836'))+'\n'
            for kind in ('png','svg'):
                subprocess.run(['dot', '-Gdpi=180', '-T'+kind, '-o', str(args.figure_folder/f'Flowchart_836.{kind}')],
                               input=source, text=True, check=True)


if __name__ == '__main__':
    main()
