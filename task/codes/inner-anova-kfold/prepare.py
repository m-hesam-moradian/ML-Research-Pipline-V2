"""Make five shuffled folds inside Train_Data and rank each training fold by F."""
from hashlib import sha256
import json
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.feature_selection import f_regression
from sklearn.model_selection import KFold

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from project_paths import TASK_DIR, run_dir

ROOT = run_dir('inner-anova-kfold')
BOOK = TASK_DIR / 'Data.xlsx'
TARGET = 'Power'
SEED = 42
FEATURE_COUNTS = (3, 5, 8)


def main():
    start_sha = sha256(BOOK.read_bytes()).hexdigest()
    development = pd.read_excel(BOOK, sheet_name='Train_Data')
    assert development.shape == (34676, 9) and development.columns[-1] == TARGET
    assert np.isfinite(development.to_numpy()).all()
    features = development.columns[:-1].tolist()
    X = development[features].to_numpy()
    y = development[TARGET].to_numpy()
    row_count = len(development)
    splitter = KFold(n_splits=5, shuffle=True, random_state=SEED)
    folds = []

    for number, (i_train, i_test) in enumerate(splitter.split(X), 1):
        assert np.intersect1d(i_train, i_test).size == 0
        np.testing.assert_array_equal(np.sort(np.r_[i_train, i_test]), np.arange(row_count))
        train_X, train_y = X[i_train], y[i_train]
        test = f_regression(train_X, train_y)
        f_scores, p_values = test
        r = np.corrcoef(np.column_stack([train_X, train_y]), rowvar=False)[:-1, -1]
        r_squared = np.square(r)
        np.testing.assert_allclose(f_scores, (len(i_train)-2)*r_squared/(1-r_squared), rtol=1e-11)
        ranking = np.argsort(-f_scores, kind='stable')
        by_k = {str(k): sorted(ranking[:k].tolist()) for k in FEATURE_COUNTS}
        assert by_k['8'] == list(range(8))
        ranks = [
            {'feature': features[i], 'f': float(f_scores[i]), 'p': float(p_values[i])}
            for i in ranking
        ]
        folds.append({
            'number': number,
            'train': i_train.tolist(),
            'test': i_test.tolist(),
            'ranks': ranks,
            'column_positions': by_k,
        })
        print(f'Fold {number} | {len(i_train)} train | {len(i_test)} test')
        print('Top 3:', ', '.join(entry['feature'] for entry in ranks[:3]))
        print('Top 5:', ', '.join(entry['feature'] for entry in ranks[:5]), flush=True)

    np.testing.assert_array_equal(
        np.sort(np.concatenate([fold['test'] for fold in folds])), np.arange(row_count)
    )
    manifest = {
        'source_sheet': 'Train_Data',
        'source_sha256': start_sha,
        'seed': SEED,
        'feature_counts': FEATURE_COUNTS,
        'headers': development.columns.tolist(),
        'folds': folds,
    }
    (ROOT/'manifest.json').write_text(json.dumps(manifest, indent=2) + '\n')
    (ROOT/'source_values.json').write_text(json.dumps(development.to_numpy().tolist(), separators=(',', ':')))
    assert sha256(BOOK.read_bytes()).hexdigest() == start_sha


if __name__ == '__main__':
    main()
