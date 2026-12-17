"""Plot complete validation and test diagnostics for the selected models."""

import argparse
from pathlib import Path

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.ticker import FormatStrFormatter, MaxNLocator
import numpy as np

from plot_best_model_metrics import best_models


PARTITIONS = ('Validation', 'Test')
OBSERVED = '#235C8C'
PREDICTED = '#AC5727'
POINT = '#1D6488'
GUIDE = '#59636D'


def diagnostics(part, models, actual, predictions, scale, destination):
    power_limits, residual_limit, power_bins, residual_bins, max_count, max_share = scale
    fig, axes = plt.subplots(4, 3, figsize=(11.4, 10.1), sharex='row', sharey='row', layout='constrained')
    fig.suptitle(f'{part} diagnostics  ·  {len(actual):,} observations', fontsize=17, fontweight='bold')
    for column, (variant, predicted) in enumerate(zip(models, predictions)):
        comparison, residual_plot, histogram, distribution = axes[:,column]
        residual = predicted-actual
        comparison.set_title(variant, fontsize=11, fontweight='bold')
        comparison.scatter(actual, predicted, s=4, alpha=.19, color=POINT, linewidth=0, rasterized=True, zorder=2)
        comparison.plot(power_limits, power_limits, color=GUIDE, linestyle='--', lw=1, zorder=3)
        comparison.set_xlim(*power_limits)
        comparison.set_ylim(*power_limits)
        comparison.set_aspect('equal', adjustable='box')
        comparison.set_xlabel('Observed power (p.u.)')

        residual_plot.scatter(actual, residual, s=4, alpha=.19, color=POINT, linewidth=0, rasterized=True, zorder=2)
        residual_plot.axhline(0, color=GUIDE, linestyle='--', lw=1, zorder=3)
        residual_plot.set_xlim(*power_limits)
        residual_plot.set_ylim(-residual_limit, residual_limit)
        residual_plot.set_xlabel('Observed power (p.u.)')

        histogram.hist(residual, bins=residual_bins, color=POINT, linewidth=0, log=True)
        histogram.axvline(0, color=GUIDE, linestyle='--', lw=1)
        histogram.set_xlim(-residual_limit, residual_limit)
        histogram.set_ylim(.8, max_count*1.35)
        histogram.set_xlabel('Predicted − observed (p.u.)')

        for values, color, label in ((actual, OBSERVED, 'Observed'), (predicted, PREDICTED, 'Predicted')):
            count, _ = np.histogram(values, bins=power_bins)
            distribution.stairs(100*count/len(values), power_bins, color=color, label=label, linewidth=1.35)
        distribution.set_xlim(*power_limits)
        distribution.set_ylim(0, max_share*1.08)
        distribution.set_xlabel('Power (p.u.)')
        if column == 2:
            distribution.legend(frameon=False, loc='upper right', fontsize=8)

        for ax in axes[:,column]:
            ax.tick_params(labelbottom=True, labelsize=8, length=3, color='#A6B0B9')
            ax.spines[['top','right']].set_visible(False)
            ax.spines[['left','bottom']].set_color('#A6B0B9')
            ax.xaxis.set_major_locator(MaxNLocator(5))
            ax.xaxis.set_major_formatter(FormatStrFormatter('%.2f'))
            ax.grid(axis='y', color='#E0E7EE', linewidth=.55, zorder=0)
    for ax, label in zip(axes[:,0], ['Predicted power (p.u.)','Predicted − observed (p.u.)',
                                    'Residual count (log scale)','Share of rows (%)']):
        ax.set_ylabel(label)
    fig.savefig(destination.with_suffix('.png'), dpi=300)
    svg = destination.with_suffix('.svg')
    fig.savefig(svg, dpi=180, metadata={'Date': None})
    svg.write_text('\n'.join(line.rstrip() for line in svg.read_text(encoding='utf-8').splitlines())+'\n', encoding='utf-8')
    plt.close(fig)


def diagnostic_scale(actual, forecasts):
    all_power = [values for part in PARTITIONS for values in (actual[part], *forecasts[part])]
    low, high = min(values.min() for values in all_power), max(values.max() for values in all_power)
    pad = (high-low)*.015
    power_limits = (low-pad, high+pad)
    power_bins = np.linspace(*power_limits, 46)
    residuals = [forecast-actual[part] for part in PARTITIONS for forecast in forecasts[part]]
    limit = max(np.abs(values).max() for values in residuals)*1.02
    residual_bins = np.linspace(-limit, limit, 76)
    max_count = max(np.histogram(values, bins=residual_bins)[0].max() for values in residuals)
    max_share = max(100*np.histogram(values, bins=power_bins)[0].max()/len(values) for values in all_power)
    return power_limits, limit, power_bins, residual_bins, max_count, max_share


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('residual_vectors', type=Path)
    parser.add_argument('figure_dir', type=Path)
    args = parser.parse_args()
    models = list(best_models(args.workbook))
    with np.load(args.residual_vectors) as arrays:
        actual = {part: arrays[f'{part} actual'] for part in PARTITIONS}
        forecasts = {part: [arrays[f'{part} {model}'] for model in models] for part in PARTITIONS}
    scale = diagnostic_scale(actual, forecasts)
    args.figure_dir.mkdir(parents=True, exist_ok=True)
    plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 9, 'svg.fonttype': 'none',
                         'svg.hashsalt': 'penmanshiel-residual-diagnostics'})
    for part in PARTITIONS:
        diagnostics(part, models, actual[part], forecasts[part], scale,
                    args.figure_dir / f'{part}_Residuals_and_Distributions')


if __name__ == '__main__':
    main()
