"""Summarize paired validation and test residuals using common bins."""

import argparse
import json
from pathlib import Path

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.ticker import PercentFormatter, MultipleLocator
import numpy as np

from plot_best_model_metrics import best_models


PARTITIONS = ('Validation', 'Test')
SIGNED_EDGES = (-np.inf, -.10, -.05, -.02, 0, .02, .05, .10, np.inf)
SIGNED_LABELS = ('< −0.10', '[−0.10, −0.05)', '[−0.05, −0.02)', '[−0.02, 0.00)',
                 '[0.00, 0.02)', '[0.02, 0.05)', '[0.05, 0.10)', '≥ 0.10')
ABS_EDGES = (0, .02, .05, .10, np.inf)
ABS_LABELS = ('[0.00, 0.02)', '[0.02, 0.05)', '[0.05, 0.10)', '≥ 0.10')
COLORS = ('#235C8C', '#AD512D', '#257760')


def tabulate(residuals):
    signed = np.histogram(residuals, bins=SIGNED_EDGES)[0]
    absolute = np.histogram(np.abs(residuals), bins=ABS_EDGES)[0]
    n = len(residuals)
    assert signed.sum() == absolute.sum() == n
    assert absolute[:2].sum() == np.count_nonzero(np.abs(residuals)<.05)
    return {'signed': signed.tolist(), 'absolute': absolute.tolist(),
            'under_002': int(absolute[0]), 'under_005': int(absolute[:2].sum()),
            'at_least_010': int(absolute[-1])}


def plot(report, output_dir):
    plt.rcParams.update({'font.family':'DejaVu Sans','font.size':9,'svg.fonttype':'none',
                         'svg.hashsalt':'penmanshiel-error-frequency'})
    fig, grid = plt.subplots(2, 2, sharey='row', figsize=(10.7,6.1))
    fig.subplots_adjust(left=.085,right=.98,bottom=.15,top=.75,hspace=.64,wspace=.10)
    fig.text(.085,.95,'Error frequencies of the selected models',va='top',fontsize=18,weight='bold',color='#192632')
    fig.text(.085,.89,'Common per-unit power bins across models and holdouts',va='top',color='#4D5C69')
    models = report['models']
    width = .245
    for column, (part, data) in enumerate(report['partitions'].items()):
        for row, (key, labels, kind) in enumerate([
            ('signed', ('<−.10','−.10 to −.05','−.05 to −.02','−.02 to 0','0 to .02','.02 to .05','.05 to .10','≥.10'), 'Signed residual'),
            ('absolute', ('0 to .02','.02 to .05','.05 to .10','≥.10'), 'Absolute error'),
        ]):
            ax = grid[row,column]
            x = np.arange(len(labels))
            for j, model in enumerate(models):
                ax.bar(x+(j-1)*width, np.array(data['values'][model][key])/data['rows'], width=width,
                       color=COLORS[j], label=model, zorder=3)
            ax.set_title(f'{part} {kind.lower()}', loc='left', fontsize=11, weight='bold')
            ax.set_xticks(x, labels, rotation=27 if row==0 else 0, ha='right' if row==0 else 'center', fontsize=8)
            ax.yaxis.set_major_locator(MultipleLocator(.2))
            ax.yaxis.set_major_formatter(PercentFormatter(1))
            ax.grid(axis='y',color='#DCE4EB',linewidth=.65)
            ax.spines[['left','right','top']].set_visible(False)
            ax.spines['bottom'].set_color('#A6B0B9')
            ax.tick_params(axis='y', length=0)
            if column==0:
                ax.set_ylabel('Share of rows')
    handles, descriptions = grid[0,0].get_legend_handles_labels()
    fig.legend(handles, descriptions, frameon=False, loc='upper left', ncol=3, bbox_to_anchor=(.08,.862))
    fig.text(.085,.035,'Signed residual = predicted minus observed. Intervals include the lower edge and exclude the upper edge.',
             color='#4D5C69',fontsize=8)
    stem = output_dir/'Error_Frequencies'
    fig.savefig(stem.with_suffix('.png'),dpi=300)
    svg = stem.with_suffix('.svg')
    fig.savefig(svg,metadata={'Date':None})
    svg.write_text('\n'.join(line.rstrip() for line in svg.read_text(encoding='utf-8').splitlines())+'\n',encoding='utf-8')
    plt.close(fig)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook',type=Path)
    parser.add_argument('residual_vectors',type=Path)
    parser.add_argument('output_json',type=Path)
    parser.add_argument('figure_dir',type=Path)
    args = parser.parse_args()
    selected = best_models(args.workbook)
    report = {'models':list(selected),'signed_labels':SIGNED_LABELS,'absolute_labels':ABS_LABELS,'partitions':{}}
    with np.load(args.residual_vectors) as vectors:
        for part in PARTITIONS:
            actual = vectors[f'{part} actual']
            values = {}
            for model,scores in selected.items():
                predicted = vectors[f'{part} {model}']
                assert predicted.shape == actual.shape and np.isfinite(predicted).all() and np.isfinite(actual).all()
                residuals = predicted-actual
                np.testing.assert_allclose([np.mean(np.abs(residuals)),np.sqrt(np.mean(residuals**2))],
                                           [scores[f'{part} MAE'],scores[f'{part} RMSE']],atol=1e-12,rtol=0)
                values[model] = tabulate(residuals)
                print(part,model,len(actual), values[model]['under_005'], values[model]['at_least_010'])
            report['partitions'][part] = {'rows':len(actual),'values':values}
    args.output_json.write_text(json.dumps(report,indent=2,allow_nan=False)+'\n',encoding='utf-8')
    args.figure_dir.mkdir(parents=True,exist_ok=True)
    plot(report,args.figure_dir)


if __name__ == '__main__':
    main()
