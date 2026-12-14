"""Run eFAST and balanced factorial ANOVA on the validation-selected models."""

import argparse
from importlib.metadata import version
from itertools import combinations
import json
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from SALib.analyze import fast
from SALib.sample import fast_sampler
from threadpoolctl import threadpool_limits

from compare_paired_errors import FEATURES, MODELS, PARAMETERS, SEED, TARGET
from plot_best_model_metrics import best_models


P_LO, P_HI = .05, .95
PRIMARY_N, CHECK_N = 4097, 2049
HARMONICS = 6
PHASES = 8
PHASE_SEED = 836
LEVELS, CHECK_LEVELS = 13, 9
PROBLEM = {'num_vars': len(FEATURES), 'names': FEATURES, 'bounds': [[0., 1.] for _ in FEATURES]}


def empirical_quantiles(sorted_columns, quantiles):
    n = len(sorted_columns)
    return np.column_stack([
        np.interp(quantiles[:, i]*(n-1), np.arange(n), sorted_columns[:, i])
        for i in range(len(FEATURES))
    ])


def design_points(sorted_columns, unit_sample):
    physical = empirical_quantiles(sorted_columns, P_LO + (P_HI-P_LO)*unit_sample)
    return pd.DataFrame(physical, columns=FEATURES)


def refit_selected(workbook_path, fold_workbook_path, selected):
    train = pd.read_excel(fold_workbook_path, sheet_name='Full_Train_Data')
    if list(train.columns) != [*FEATURES, TARGET] or len(train) != 142092 or not np.isfinite(train.to_numpy()).all():
        raise ValueError('Expected the verified full training pool and its original column order.')
    models, params_by_model = {}, {}
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        for name in selected:
            sheet = workbook[name]
            family = name.split(' + ')[0]
            parameters = dict(sheet.iter_rows(min_row=3, max_row=5, min_col=6, max_col=7, values_only=True))
            if tuple(parameters) != tuple(PARAMETERS[family]):
                raise ValueError(f'Unexpected hyperparameters for {name}.')
            settings = {'random_state': SEED, **parameters}
            if family == 'LGBR':
                settings.update(num_leaves=2**settings['max_depth'], n_jobs=1, verbosity=-1)
            estimator = MODELS[family](**settings).fit(train[FEATURES], train[TARGET])
            forecast_rows = tuple(sheet.iter_rows(min_row=3, max_row=258, max_col=4, values_only=True))
            actual, predictions, partitions, rows = zip(*forecast_rows)
            assert set(partitions) == {'Train'} and list(rows) == list(range(2, 258))
            np.testing.assert_allclose(actual, train[TARGET].iloc[:256], atol=5e-14, rtol=0)
            np.testing.assert_allclose(estimator.predict(train[FEATURES].iloc[:256]), predictions,
                                       atol=2e-10, rtol=0, err_msg=name)
            models[name], params_by_model[name] = estimator, parameters
    finally:
        workbook.close()
    return train[FEATURES], models, params_by_model


def run_fast(models, sorted_columns, sample_count):
    result = {name: [] for name in models}
    for phase in range(PHASES):
        seed = PHASE_SEED+phase
        points = design_points(sorted_columns, fast_sampler.sample(PROBLEM, sample_count, M=HARMONICS, seed=seed))
        for name, model in models.items():
            values = model.predict(points)
            indices = fast.analyze(PROBLEM, values, M=HARMONICS, num_resamples=20, print_to_console=False, seed=seed)
            result[name].append(np.column_stack((indices['S1'], indices['ST'])))
    return {name: np.asarray(values) for name, values in result.items()}


def factorial_decomposition(cube):
    axes = tuple(range(cube.ndim))
    effects = {(): np.mean(cube, keepdims=True)}
    terms, total = [], float(np.sum((cube-effects[()])**2))
    if total <= 0:
        raise ValueError('The fitted model is constant on the factorial design.')
    for order in range(1,len(axes)+1):
        for subset in combinations(axes, order):
            remaining = tuple(i for i in axes if i not in subset)
            effect = np.mean(cube, axis=remaining, keepdims=True)
            for prior, values in effects.items():
                if set(prior) < set(subset):
                    effect = effect-values
            effects[subset] = effect
            ss = float(np.mean(effect**2)*cube.size)
            terms.append({'term': ' × '.join(FEATURES[i] for i in subset), 'order': order,
                          'df': int(np.prod([cube.shape[i]-1 for i in subset])), 'ss': ss, 'share': ss/total})
    np.testing.assert_allclose(sum(r['ss'] for r in terms), total, rtol=1e-12)
    assert sum(r['df'] for r in terms) == cube.size-1
    return terms


def run_anova(models, sorted_columns, levels):
    midpoint = (np.arange(levels)+.5)/levels
    quantiles = empirical_quantiles(sorted_columns, np.tile((P_LO+(P_HI-P_LO)*midpoint)[:,None], (1,len(FEATURES))))
    if any(len(np.unique(column)) != levels for column in quantiles.T):
        raise ValueError('The chosen ANOVA grid has duplicate levels for one or more predictors.')
    grid = np.meshgrid(*quantiles.T, indexing='ij')
    points = pd.DataFrame({name: axis.ravel() for name,axis in zip(FEATURES, grid)})
    return {name: factorial_decomposition(model.predict(points).reshape(grid[0].shape))
            for name, model in models.items()}, quantiles


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('fold_workbook', type=Path)
    parser.add_argument('output_json', type=Path)
    args = parser.parse_args()
    selected = list(best_models(args.workbook))
    with threadpool_limits(limits=1):
        predictors, models, parameters = refit_selected(args.workbook, args.fold_workbook, selected)
        sorted_columns = np.sort(predictors.to_numpy(), axis=0)
        low, high = empirical_quantiles(sorted_columns, np.tile(np.array([[P_LO],[P_HI]]), (1,len(FEATURES))))
        fast_primary = run_fast(models, sorted_columns, PRIMARY_N)
        fast_check = run_fast(models, sorted_columns, CHECK_N)
        anova_primary, factor_levels = run_anova(models, sorted_columns, LEVELS)
        anova_check, _ = run_anova(models, sorted_columns, CHECK_LEVELS)

    tables = {'fast': [], 'phases': [], 'anova': [], 'input_domain': [], 'factor_levels': []}
    for i, feature in enumerate(FEATURES):
        tables['input_domain'].append([feature, low[i], high[i]])
        tables['factor_levels'].append([feature, *factor_levels[:,i].tolist()])
    for name in selected:
        primary = fast_primary[name]
        mean = primary.mean(axis=0)
        sd = primary.std(axis=0, ddof=1)
        check = fast_check[name].mean(axis=0)
        for i, feature in enumerate(FEATURES):
            tables['fast'].append([name, feature, *mean[i].tolist(), *sd[i].tolist(), *check[i].tolist()])
            for phase in range(PHASES):
                tables['phases'].append([name, feature, PHASE_SEED+phase,
                                         *primary[phase,i].tolist(), *fast_check[name][phase,i].tolist()])
        for row, check_row in zip(anova_primary[name], anova_check[name]):
            assert row['term'] == check_row['term']
            tables['anova'].append([name, row['term'], row['order'], row['df'], row['ss'], row['share'], check_row['share']])
    meta = {'training_rows':len(predictors), 'features':FEATURES, 'models':selected, 'parameters':parameters,
            'sample_count':PRIMARY_N, 'check_count':CHECK_N, 'harmonics':HARMONICS, 'phases':PHASES,
            'levels':LEVELS, 'check_levels':CHECK_LEVELS, 'p_lo':P_LO, 'p_hi':P_HI, 'salib':version('SALib'),
            'spearman':predictors.corr(method='spearman').to_numpy().tolist()}
    args.output_json.write_text(json.dumps({'meta':meta, **tables}, indent=2, allow_nan=False)+'\n', encoding='utf-8')
    for row in tables['fast']:
        print(f'{row[0]} | {row[1]} | eFAST S1 {row[2]:.6f} | ST {row[3]:.6f}')
    for name in selected:
        interactions = sum(row[5] for row in tables['anova'] if row[0] == name and row[2] > 1)
        print(f'{name} | factorial ANOVA interactions {interactions:.6%}')


if __name__ == '__main__':
    main()
