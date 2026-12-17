"""Compare eFAST and factorial ANOVA main effects in a publication figure."""

import argparse
import json
from pathlib import Path

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.ticker import FormatStrFormatter, MultipleLocator
import numpy as np


def point_panel(ax, rows, limits, labels, title, tick_step):
    fast, anova = np.asarray(rows).T
    y = np.arange(len(rows))
    for i, (fast_index, anova_index) in enumerate(rows):
        ax.plot([fast_index, anova_index], [i-.11, i+.11], color='#B2BCC7', lw=1.2, zorder=2)
    ax.scatter(fast, y-.11, marker='o', s=38, color='#235C8C', label='eFAST S1', zorder=3)
    ax.scatter(anova, y+.11, marker='s', s=37, facecolors='white', edgecolors='#AC5727', linewidth=1.4,
               label='ANOVA main effect', zorder=3)
    ax.set_xlim(*limits)
    ax.set_ylim(len(rows)-.42,-.58)
    ax.set_yticks(y, labels)
    ax.set_xlabel('Share of predicted variance (%)', fontsize=9)
    ax.set_title(title, fontsize=11, loc='left', fontweight='bold', pad=9)
    ax.grid(axis='x', color='#DCE4EB', linewidth=.65)
    ax.xaxis.set_major_locator(MultipleLocator(tick_step))
    ax.xaxis.set_major_formatter(FormatStrFormatter('%.2f'))
    ax.spines[['left','right','top']].set_visible(False)
    ax.spines['bottom'].set_color('#A6B0B9')
    ax.tick_params(axis='y', length=0, pad=6, labelsize=8)
    ax.tick_params(axis='x', labelsize=8, length=3, color='#A6B0B9')


def plot(data, figure_dir):
    models = data['meta']['models']
    fast = {(row[0], row[1]):100*row[2] for row in data['fast']}
    anova = {(row[0], row[1]):100*row[5] for row in data['anova'] if row[2] == 1}
    wind = [(fast[name,'wind_speed'], anova[name,'wind_speed']) for name in models]
    secondary = [(fast[name,feature], anova[name,feature])
                 for name in models for feature in ('wind_speed_std','ambient_temp')]
    labels = [f'{name} · {label}' for name in models for label in ('wind speed SD','temperature')]
    plt.rcParams.update({'font.family':'DejaVu Sans','font.size':9,'svg.fonttype':'none',
                         'svg.hashsalt':'penmanshiel-sensitivity'})
    fig, axes = plt.subplots(1,2,figsize=(10.7,4.0),gridspec_kw={'width_ratios':[1,1.35]})
    fig.subplots_adjust(left=.105,right=.98,bottom=.18,top=.72,wspace=.75)
    fig.text(.105,.95,'Sensitivity of predicted power',va='top',fontsize=18,weight='bold',color='#192632')
    fig.text(.105,.865,'Independent training-domain inputs  ·  Empirical 5th–95th percentiles',va='top',color='#4D5C69')
    point_panel(axes[0],wind,(np.floor(np.min(wind)*2)/2,100.10),models,'Wind speed',.25)
    point_panel(axes[1],secondary,(-.003,np.ceil(np.max(secondary)*20)/20*1.1),labels,'Other predictors',.02)
    handles, descriptions = axes[0].get_legend_handles_labels()
    fig.legend(handles, descriptions, frameon=False, loc='lower center', ncol=2, bbox_to_anchor=(.50,.015))
    figure_dir.mkdir(parents=True,exist_ok=True)
    stem = figure_dir/'Sensitivity_FAST_ANOVA'
    fig.savefig(stem.with_suffix('.png'),dpi=300)
    svg = stem.with_suffix('.svg')
    fig.savefig(svg,metadata={'Date':None})
    svg.write_text('\n'.join(line.rstrip() for line in svg.read_text(encoding='utf-8').splitlines())+'\n',encoding='utf-8')
    plt.close(fig)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('sensitivity_json', type=Path)
    parser.add_argument('figure_dir', type=Path)
    args = parser.parse_args()
    plot(json.loads(args.sensitivity_json.read_text(encoding='utf-8')), args.figure_dir)


if __name__ == '__main__':
    main()
