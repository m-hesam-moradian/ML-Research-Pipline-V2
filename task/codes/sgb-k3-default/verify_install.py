"""Verify the saved fold report and install the workbook atomically."""
from hashlib import sha256
import json
from zipfile import ZIP_DEFLATED, ZipFile

import numpy as np
from openpyxl import load_workbook
import pandas as pd

from fit import ANOVA, BOOK, OUTER, ROOT, SHEET


def independent_metrics(y, predicted):
    residual = y-predicted
    squared = np.square(residual)
    return [1-squared.sum()/np.square(y-y.mean()).sum(), np.sqrt(squared.mean()), np.abs(residual).mean()]


def assemble(candidate, installed):
    original = load_workbook(BOOK, read_only=True)
    updated = load_workbook(candidate, read_only=True)
    assert updated.sheetnames == original.sheetnames + [SHEET]
    assert updated._cell_styles[:len(original._cell_styles)] == original._cell_styles
    assert updated._number_formats[:len(original._number_formats)] == original._number_formats
    old_sheet_count = len(original.sheetnames)
    original.close()
    updated.close()
    old_sheets = {f'xl/worksheets/sheet{i}.xml' for i in range(1,old_sheet_count+1)}
    with ZipFile(BOOK) as old, ZipFile(candidate) as new, ZipFile(installed,'w',ZIP_DEFLATED) as output:
        assert old_sheets.issubset(new.namelist())
        for part in new.namelist():
            output.writestr(part, old.read(part) if part in old_sheets else new.read(part))
    with ZipFile(BOOK) as old, ZipFile(installed) as new:
        assert new.testzip() is None
        assert all(new.read(part) == old.read(part) for part in old_sheets)


def verify(installed):
    results = json.loads((ROOT/'results.json').read_text())
    layout = json.loads((ROOT/'layout.json').read_text())
    cv = pd.read_csv(ROOT/'cv_metrics.csv', float_precision='round_trip')
    outer = json.loads(OUTER.read_text())
    index_by_partition = {
        name: np.asarray(rows)-2 for name,rows in outer['Original Excel row numbers'].items()
    }
    metrics = ('R2','RMSE','MAE')
    book = load_workbook(installed, read_only=True, data_only=True)
    sheet = book[SHEET]
    with np.load(ROOT/'predictions.npz') as saved:
        y, pred = saved['y_real'], saved['y_pred']
        all_rows = list(sheet.iter_rows(
            max_row=len(y)+2, max_col=max(layout['partitions'].values())+2, values_only=True
        ))
        assert all_rows[1][:2] == ('y_real','y_pred')
        np.testing.assert_allclose(np.asarray([row[:2] for row in all_rows[2:]], dtype=float),
                                   np.column_stack([y,pred]), rtol=1e-14, atol=1e-14)
        for part, column in layout['partitions'].items():
            idx = index_by_partition[part]
            np.testing.assert_allclose(
                np.asarray([row[column:column+2] for row in all_rows[2:len(idx)+2]], dtype=float),
                np.column_stack([y[idx],pred[idx]]), rtol=1e-14, atol=1e-14,
            )
            np.testing.assert_allclose(
                independent_metrics(y[idx], pred[idx]),
                list(results['final_partition_scores'][part].values()), atol=1e-13,
            )

        cv_row,cv_col = layout['cv']
        cv_width = len(cv.columns)
        assert all_rows[cv_row][cv_col:cv_col+cv_width] == tuple(cv.columns)
        collected = []
        for ix in range(len(cv)):
            number = ix+1
            row = all_rows[cv_row+1+ix][cv_col:cv_col+cv_width]
            assert row[0] == number
            for label, tag, start in [('Train','train',3), ('CV','cv',6)]:
                actual, prediction = (saved[f'fold_{number}_{tag}_{key}'] for key in ('actual','pred'))
                calc = independent_metrics(actual, prediction)
                np.testing.assert_allclose(calc, row[start:start+3], atol=1e-13)
                np.testing.assert_allclose(calc, cv.loc[ix,[f'{label} {name}' for name in metrics]],
                                           atol=1e-13)
                if tag == 'cv':
                    collected.append(calc)
        np.testing.assert_allclose(np.mean(collected,axis=0), list(results['cv_mean'].values()), atol=1e-13)
        mean = all_rows[cv_row+len(cv)+1][cv_col:cv_col+cv_width]
        assert mean[0] == 'Mean'
        np.testing.assert_allclose(mean[6:9], np.mean(collected,axis=0), atol=1e-13)
        sd = all_rows[cv_row+len(cv)+2][cv_col:cv_col+cv_width]
        assert sd[0] == 'Sample SD'
        np.testing.assert_allclose(sd[6:9], np.std(collected,axis=0,ddof=1), atol=1e-13)

        metric_row, metric_col = layout['final_metrics']
        assert all_rows[metric_row][metric_col:metric_col+4] == ('Set','R2','RMSE','MAE')
        partitions = {
            'All': np.arange(len(y)), 'Train': index_by_partition['Train_Data'],
            'Holdout': np.r_[index_by_partition['Validation_Data'], index_by_partition['Test_Data']],
            'Validation': index_by_partition['Validation_Data'], 'Test': index_by_partition['Test_Data'],
        }
        for position, (label, indices) in enumerate(partitions.items(), metric_row+1):
            row = all_rows[position][metric_col:metric_col+4]
            assert row[0] == label
            np.testing.assert_allclose(independent_metrics(y[indices],pred[indices]), row[1:4],
                                       rtol=1e-13, atol=1e-13)
    book.close()


def main():
    results = json.loads((ROOT/'results.json').read_text())
    assert sha256(BOOK.read_bytes()).hexdigest() == results['source_workbook_sha256']
    assert sha256(ANOVA.read_bytes()).hexdigest() == results['anova_workbook_sha256']
    installed = ROOT / 'installed.xlsx'
    assemble(ROOT/'candidate.xlsx', installed)
    verify(installed)
    assert sha256(BOOK.read_bytes()).hexdigest() == results['source_workbook_sha256']
    installed.replace(BOOK)
    print('Installed SGB_K3. Verified five fold scores, means, all 43,344 predictions, and existing sheets.')


if __name__ == '__main__':
    main()
