"""Write SGB k=3 with the repository's regression Excel exporter."""
from hashlib import sha256
import importlib.util
import json
from shutil import copy2

import numpy as np
from openpyxl.utils import get_column_letter
import pandas as pd

from fit import BOOK, OUTER, REPO, ROOT, SHEET


def main():
    results = json.loads((ROOT/'results.json').read_text())
    assert sha256(BOOK.read_bytes()).hexdigest() == results['source_workbook_sha256']
    candidate = ROOT/'candidate.xlsx'
    copy2(BOOK, candidate)
    spec = importlib.util.spec_from_file_location('regression_exporter', REPO/'RegressionFunctionModelToExcel.py')
    exporter = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(exporter)

    with np.load(ROOT/'predictions.npz') as saved:
        y, pred = saved['y_real'], saved['y_pred']
    outer = json.loads(OUTER.read_text())
    indices = {name: np.asarray(rows)-2 for name,rows in outer['Original Excel row numbers'].items()}
    train, val, test = (indices[name] for name in ('Train_Data','Validation_Data','Test_Data'))
    reporting_order = np.r_[train, val, test]
    assert len(val) == len(test)
    metrics = exporter.build_metrics_table(y[reporting_order], pred[reporting_order], split_idx=len(train))
    metrics['Set'] = metrics['Set'].replace({'Test': 'Holdout', 'Value': 'Validation', 'Value-test': 'Test'})

    forecasts = pd.DataFrame({'y_real': y, 'y_pred': pred})
    visible = ('n_estimators', 'learning_rate', 'max_depth')
    params = pd.DataFrame([(name,results['parameters'][name]) for name in visible],
                          columns=['parameters', 'values'])
    rec = exporter.build_rec_curve(y[test], pred[test])
    relative = exporter.build_relative_error_table(y[test], pred[test])
    relative.loc[y[test] == 0, 'Relative_Error'] = np.nan
    cv_scores = pd.read_csv(ROOT/'cv_metrics.csv', float_precision='round_trip')
    measurements = cv_scores.columns[3:]
    summary = pd.DataFrame({
        'Fold': ['Mean', 'Sample SD'],
        **{name: [cv_scores[name].mean(), cv_scores[name].std(ddof=1)] for name in measurements},
    })
    cv_report = pd.concat([cv_scores, summary], ignore_index=True)

    params_col = len(forecasts.columns)+1
    metrics_col = params_col+len(params.columns)+1
    train_col = metrics_col+len(metrics.columns)+1
    test_col, val_col = train_col+3, train_col+6
    cv_col = metrics_col+3
    layout = {
        'final_metrics': [1, metrics_col],
        'cv': [9, cv_col],
        'partitions': {'Train_Data': train_col, 'Test_Data': test_col, 'Validation_Data': val_col},
    }
    with pd.ExcelWriter(candidate, mode='a', engine='openpyxl', if_sheet_exists='overlay') as writer:
        assert SHEET not in writer.book.sheetnames
        sheet = writer.book.create_sheet(SHEET)
        sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=val_col+2)
        sheet['A1'] = 'SGB k=3 | Regression report'
        sheet['A1'].font = exporter.Font(bold=True)
        sheet['A1'].alignment = exporter.Alignment(horizontal='center', vertical='center')
        sheet['A1'].fill = exporter.PatternFill(start_color='E1DFFF', end_color='E1DFFF', fill_type='solid')

        tables = [
            (forecasts, 1, 0, 'value_pred'),
            (params, 1, params_col, 'params'),
            (metrics, 1, metrics_col, 'metrics'),
            (rec, len(params)+3, params_col, 'rec_curve'),
            (relative, len(metrics)+3, metrics_col, 'error'),
            (cv_report, *layout['cv'], 'metrics'),
        ]
        for prefix, rows, column, style in (
            ('Train', train, train_col, 'train_data'),
            ('Test', test, test_col, 'test_data'),
            ('Val', val, val_col, 'val_data'),
        ):
            partition = pd.DataFrame({f'{prefix}_Real': y[rows], f'{prefix}_Pred': pred[rows]})
            tables.append((partition, 1, column, style))
        for table, row, column, style in tables:
            exporter.write_table(table, row, column, style, sheet, writer, SHEET)

        sheet.cell(9, cv_col+1, 'Five inner-fold scores and their arithmetic mean')
        notes = [
            'All five folds and the final refit use '+', '.join(results['features'])+'.',
            'Scikit-learn default hyperparameters with random_state=42 and subsample=1.0.',
            'The final model was refitted on all 34,676 training rows. All predictions follow source row order.',
            'Holdout combines the two exploratory outer blocks. Both contributed to outer fold selection.',
            'REC and relative error use Test rows. Relative error is blank when Power is zero.',
        ]
        for row, text in enumerate(notes, 19):
            sheet.cell(row, cv_col+1, text)
        for column in range(1, val_col+3):
            sheet.column_dimensions[get_column_letter(column)].width = 15
        sheet.column_dimensions['D'].width = 22
        sheet.column_dimensions[get_column_letter(cv_col+1)].width = 20
        for row in range(11, 16):
            for offset in (1, 2):
                sheet.cell(row, cv_col+1+offset).number_format = '#,##0'
        sheet.freeze_panes = 'C3'
    (ROOT/'layout.json').write_text(json.dumps(layout, indent=2)+'\n')
    print(f'Staged {SHEET} with {len(y)} original-order predictions.')


if __name__ == '__main__':
    main()
