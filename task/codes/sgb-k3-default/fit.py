"""Fit default gradient boosting on the five saved k=3 folds."""
from hashlib import sha256
import json
import sys
from pathlib import Path
from time import perf_counter

import numpy as np
import pandas as pd
from sklearn.ensemble import GradientBoostingRegressor
from sklearn.feature_selection import f_regression
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score
from threadpoolctl import threadpool_limits

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from project_paths import REPO_ROOT, TASK_DIR, run_dir

ROOT = run_dir('sgb-k3-default')
REPO = REPO_ROOT
BOOK = TASK_DIR / 'Data.xlsx'
ANOVA = TASK_DIR / 'ANOVA_KFold_Data.xlsx'
INNER = run_dir('inner-anova-kfold') / 'manifest.json'
OUTER = run_dir('shuffled-best-fold') / 'manifest.json'
SEED = 42
TARGET = 'Power'
SHEET = 'SGB_K3'


def evaluate(y_true, y_pred):
    assert y_true.shape == y_pred.shape and np.isfinite(y_pred).all()
    return {
        'R2': float(r2_score(y_true, y_pred)),
        'RMSE': float(np.sqrt(mean_squared_error(y_true, y_pred))),
        'MAE': float(mean_absolute_error(y_true, y_pred)),
    }


def main():
    workbook_sha = sha256(BOOK.read_bytes()).hexdigest()
    folds_sha = sha256(ANOVA.read_bytes()).hexdigest()
    inner = json.loads(INNER.read_text())
    outer = json.loads(OUTER.read_text())
    index_by_partition = {
        name: np.asarray(rows)-2 for name,rows in outer['Original Excel row numbers'].items()
    }
    with pd.ExcelFile(BOOK) as f:
        assert SHEET not in f.sheet_names
        data = pd.read_excel(f, 'Data')
        train = pd.read_excel(f, 'Train_Data')
        expected_counts = {'Train_Data': 34676, 'Validation_Data': 4334, 'Test_Data': 4334}
        for name, idx in index_by_partition.items():
            assert len(idx) == expected_counts[name]
            attached = train if name == 'Train_Data' else pd.read_excel(f, name)
            pd.testing.assert_frame_equal(attached, data.iloc[idx].reset_index(drop=True), check_dtype=False)
    np.testing.assert_array_equal(np.sort(np.hstack(list(index_by_partition.values()))), np.arange(len(data)))
    assert list(train.columns) == inner['headers']
    assert len(data) == 43344

    predictions, fold_scores, fold_inputs = {}, [], []
    with pd.ExcelFile(ANOVA) as pairs, threadpool_limits(limits=1):
        for fold in inner['folds']:
            fold_id = fold['number']
            training = pd.read_excel(pairs, f'K3_Fold{fold_id}_Train')
            heldout = pd.read_excel(pairs, f'K3_Fold{fold_id}_Test')
            features = train.columns[fold['column_positions']['3']].tolist()
            columns = [*features, TARGET]
            pd.testing.assert_frame_equal(training, train.iloc[fold['train']][columns].reset_index(drop=True),
                                          check_dtype=False)
            pd.testing.assert_frame_equal(heldout, train.iloc[fold['test']][columns].reset_index(drop=True),
                                          check_dtype=False)
            fold_inputs.append(features)
            model = GradientBoostingRegressor(random_state=SEED)
            t0 = perf_counter()
            y_train, y_cv = training[TARGET].to_numpy(), heldout[TARGET].to_numpy()
            model.fit(training[features], y_train)
            elapsed = perf_counter()-t0
            p_train, p_cv = model.predict(training[features]), model.predict(heldout[features])
            training_score, validation_score = evaluate(y_train, p_train), evaluate(y_cv, p_cv)
            fold_scores.append({
                'Fold': fold_id, 'Train rows': len(y_train), 'Held-out rows': len(y_cv),
                **{f'Train {name}': value for name,value in training_score.items()},
                **{f'CV {name}': value for name,value in validation_score.items()},
                'Fit seconds': elapsed,
            })
            predictions[f'fold_{fold_id}_train_actual'] = y_train
            predictions[f'fold_{fold_id}_train_pred'] = p_train
            predictions[f'fold_{fold_id}_cv_actual'] = y_cv
            predictions[f'fold_{fold_id}_cv_pred'] = p_cv
            print(f'Fold {fold_id}: R² {validation_score["R2"]:.6f}, '
                  f'RMSE {validation_score["RMSE"]:.6f}', flush=True)

        # Lock final predictors from the full training partition alone.
        input_columns = train.columns[:-1]
        f_values, _ = f_regression(train[input_columns], train[TARGET])
        retained = input_columns[sorted(np.argsort(-f_values, kind='stable')[:3])].tolist()
        assert all(retained == features for features in fold_inputs)
        final = GradientBoostingRegressor(random_state=SEED)
        t0 = perf_counter()
        final.fit(train[retained], train[TARGET])
        final_seconds = perf_counter()-t0
        final_prediction = final.predict(data[retained])

    scores = pd.DataFrame(fold_scores)
    cv_mean = scores[['CV R2','CV RMSE','CV MAE']].mean().to_dict()
    cv_sd = scores[['CV R2','CV RMSE','CV MAE']].std(ddof=1).to_dict()
    y = data[TARGET].to_numpy()
    final_scores = {
        name: evaluate(y[idx], final_prediction[idx]) for name,idx in index_by_partition.items()
    }
    assert sha256(BOOK.read_bytes()).hexdigest() == workbook_sha
    assert sha256(ANOVA.read_bytes()).hexdigest() == folds_sha
    np.savez_compressed(ROOT/'predictions.npz', y_real=y, y_pred=final_prediction, **predictions)
    scores.to_csv(ROOT/'cv_metrics.csv', index=False)
    (ROOT/'results.json').write_text(json.dumps({
        'source_workbook_sha256': workbook_sha,
        'anova_workbook_sha256': folds_sha,
        'features': retained,
        'parameters': final.get_params(),
        'cv_mean': cv_mean,
        'cv_sample_sd': cv_sd,
        'refit_seconds': final_seconds,
        'final_partition_scores': final_scores,
    }, indent=2, allow_nan=False)+'\n')
    print('Mean CV:', cv_mean)
    print('Final refit:', final_scores)


if __name__ == '__main__':
    main()
