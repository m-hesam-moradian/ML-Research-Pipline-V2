"""Prepare Penmanshiel workbook data and freeze a chronological split."""
import argparse
from hashlib import sha256
import json
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.model_selection import TimeSeriesSplit

from benchmark import FEATURES, TARGET

PARTITIONS = ('Train_Data', 'Validation_Data', 'Test_Data')
GAP = pd.Timedelta(minutes=10)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('work', type=Path)
    args = parser.parse_args()
    args.work.mkdir(parents=True, exist_ok=True)

    original = pd.read_csv(args.source)
    assert not original.isna().any().any()
    timestamps = pd.to_datetime(original['timestamp'], format='%m/%d/%Y %H:%M', errors='raise')
    assert not pd.DataFrame({'turbine': original['turbine_id'], 'time': timestamps}).duplicated().any()
    encoded = original[[*FEATURES, TARGET]].astype('float64')
    assert np.isfinite(encoded.to_numpy()).all()

    unique = pd.DatetimeIndex(timestamps.unique()).sort_values()
    positions = unique.get_indexer(timestamps)
    row_counts = np.bincount(positions)
    cumulative = np.r_[0, row_counts.cumsum()]
    cuts = [
        int(np.argmin(np.abs(cumulative[1:-1] - fraction*len(original))))+1
        for fraction in (0.8, 0.9)
    ]
    assert 0 < cuts[0] < cuts[1] < len(unique)
    boundaries = (0, *cuts, len(unique))
    splits = {}
    arrays = {}
    tabs = [('Data', original), ('Encoded_Data', encoded)]
    for (name, left, right) in zip(PARTITIONS, boundaries[:-1], boundaries[1:]):
        indices = np.flatnonzero((positions >= left) & (positions < right))
        arrays[name] = indices
        splits[name] = {
            'rows': len(indices), 'first': unique[left].isoformat(), 'last': unique[right-1].isoformat(),
        }
        tabs.append((name, encoded.iloc[indices]))
    np.testing.assert_array_equal(np.sort(np.concatenate(list(arrays.values()))), np.arange(len(original)))

    fold_plan = []
    dev_times = unique[:cuts[0]]
    for number, (i_train, i_cv) in enumerate(TimeSeriesSplit(n_splits=5).split(dev_times), 1):
        cv_first = dev_times[i_cv[0]]
        i_train = i_train[dev_times[i_train] < cv_first-GAP]
        assert len(i_train) and i_train[-1] < i_cv[0] and i_cv[-1] < cuts[0]
        training = np.flatnonzero(np.isin(positions, i_train))
        heldout = np.flatnonzero(np.isin(positions, i_cv))
        arrays[f'fold_{number}_train'] = training
        arrays[f'fold_{number}_test'] = heldout
        fold_plan.append({
            'fold': number, 'train_rows': len(training), 'test_rows': len(heldout),
            'train_first': dev_times[i_train[0]].isoformat(), 'train_last': dev_times[i_train[-1]].isoformat(),
            'test_first': cv_first.isoformat(), 'test_last': dev_times[i_cv[-1]].isoformat(),
        })
    np.savez_compressed(args.work/'indices.npz', **arrays)
    plan = {
        'source_name': args.source.name, 'source_sha256': sha256(args.source.read_bytes()).hexdigest(),
        'rows': len(original), 'turbines': int(original.turbine_id.nunique()),
        'timestamps': len(unique), 'partitions': splits, 'folds': fold_plan, 'sheets': [],
    }

    chunks = args.work/'chunks'
    chunks.mkdir(exist_ok=True)
    for name, frame in tabs:
        batch_size = 17000 if name == 'Data' else 55000
        sheet = {'name': name, 'columns': frame.columns.tolist(), 'rows': len(frame), 'chunks': []}
        for number, start in enumerate(range(0, len(frame), batch_size), 1):
            part = f'{name}_{number:02d}'
            values = frame.iloc[start:start+batch_size].to_numpy(dtype=object).tolist()
            (chunks/f'{part}.json').write_text(json.dumps(values, separators=(',', ':'), allow_nan=False))
            sheet['chunks'].append({'part': part, 'rows': len(values)})
        plan['sheets'].append(sheet)
    (args.work/'plan.json').write_text(json.dumps(plan, indent=2)+'\n')
    for name, entry in splits.items():
        print(name, entry)
    print(pd.DataFrame(fold_plan).to_string(index=False))


if __name__ == '__main__':
    main()
