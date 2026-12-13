"""Append three chronological CV sheets with the repository regression exporter."""

import argparse
from hashlib import sha256
import json
from pathlib import Path
from shutil import copy2, copyfileobj
import sys
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


REPO = Path(__file__).resolve().parents[3]
MODELS = ('SGB', 'DTR', 'LGBR')


def preserve_source_sheets(source, output):
    original = load_workbook(source, read_only=True)
    exported = load_workbook(output, read_only=True)
    unchanged = [name for name in original.sheetnames if name not in MODELS]
    assert original.sheetnames[:len(unchanged)] == exported.sheetnames[:len(unchanged)] == unchanged
    assert original._cell_styles == exported._cell_styles[:len(original._cell_styles)]
    original.close()
    exported.close()

    sheets = {f'xl/worksheets/sheet{i}.xml' for i in range(1, len(unchanged)+1)}
    strings = 'xl/sharedStrings.xml'
    rels = 'xl/_rels/workbook.xml.rels'
    types = '[Content_Types].xml'
    with TemporaryDirectory(dir=output.parent) as temp:
        candidate = Path(temp)/output.name
        with ZipFile(source) as old, ZipFile(output) as new, ZipFile(candidate, 'w', ZIP_DEFLATED, compresslevel=4) as archive:
            old_names = set(old.namelist())
            assert sheets <= old_names and sheets <= set(new.namelist())
            overrides = {}
            if strings in old_names:
                assert strings not in new.namelist()
                for part, key in [(rels, 'Target'), (types, 'PartName')]:
                    incoming = ET.fromstring(new.read(part))
                    original_entry = next(item for item in ET.fromstring(old.read(part))
                                          if (item.get(key) or '').lstrip('/') == strings)
                    assert not any(item.get('Id') == original_entry.get('Id') for item in incoming if key == 'Target')
                    incoming.append(original_entry)
                    overrides[part] = ET.tostring(incoming, encoding='utf-8')
                archive.writestr(strings, old.read(strings))
            for name in new.namelist():
                if name in overrides:
                    archive.writestr(name, overrides[name])
                else:
                    owner = old if name in sheets else new
                    with owner.open(name) as part, archive.open(name, 'w') as destination:
                        copyfileobj(part, destination)
        candidate.replace(output)


def metrics_tables(exporter, predictions):
    rows = []
    with np.errstate(divide='ignore', invalid='ignore'):
        for i in range(1, 6):
            for key, partition in [('train', 'Train'), ('scored', 'Scoring')]:
                values = predictions[f'{key}_{i}']
                metrics = exporter.compute_regression_metrics(*values.T)
                rows.append({'Fold': i, 'Set': partition, 'Rows': len(values), **metrics})
        pooled = np.concatenate([predictions[f'scored_{i}'] for i in range(1, 6)])
        pooled_metrics = exporter.compute_regression_metrics(*pooled.T)
    details = pd.DataFrame(rows)
    metrics_order = ['R2', 'RMSE', 'MAE'] + [name for name in pooled_metrics if name not in {'R2', 'RMSE', 'MAE'}]
    details = details[['Fold', 'Set', 'Rows', *metrics_order]]
    summary = details.groupby('Set', sort=False)[metrics_order].mean().reset_index()
    summary['Set'] = summary['Set'] + ' mean across folds'
    summary.loc[len(summary)] = ['Scoring pooled', *(pooled_metrics[name] for name in metrics_order)]
    return summary, details, pooled


def write_model(writer, exporter, name, selected, predictions):
    summary, details, pooled = metrics_tables(exporter, predictions)
    scored = details[details['Set'] == 'Scoring']
    np.testing.assert_allclose(scored['R2'], selected['fold_r2'], rtol=1e-14)
    assert np.isclose(summary.loc[1, 'R2'], selected['mean_r2'], rtol=1e-14)
    forecasts = pd.DataFrame(pooled, columns=['y_real', 'y_pred'])
    forecasts['Fold'] = np.repeat(scored['Fold'].to_numpy(), scored['Rows'].to_numpy())
    params = pd.DataFrame(list(selected['parameters'].items()), columns=['parameters', 'values'])
    rec = exporter.build_rec_curve(*pooled.T)
    errors = exporter.build_relative_error_table(*pooled.T)
    errors.loc[forecasts['y_real'] == 0, 'Relative_Error'] = np.nan
    forecasts['Relative_Error'] = errors['Relative_Error']

    sheet = writer.book.create_sheet(name)
    metrics_col = 8
    sheet.merge_cells('A1:H1')
    sheet['A1'] = f'{name} | Five-fold regression report'
    sheet['A1'].font = exporter.Font(bold=True)
    sheet['A1'].alignment = exporter.Alignment(horizontal='center')
    sheet['A1'].fill = exporter.PatternFill(fill_type='solid', fgColor='E1DFFF')
    for frame, row, col, style in (
        (forecasts, 1, 0, 'value_pred'),
        (params, 1, 5, 'params'),
        (rec, 11, 5, 'rec_curve'),
        (summary, 1, metrics_col, 'metrics'),
        (details, 7, metrics_col, 'metrics'),
    ):
        exporter.write_table(frame, row, col, style, sheet, writer, name)

    notes = [
        'Each mean gives equal weight to all five folds. Scoring pooled uses all scored rows together.',
        'Train metrics are in-sample. Scoring metrics use the later block of each saved fold.',
        'The configuration was selected using the scoring folds and the requested R² range.',
        'Outer Validation_Data and Test_Data are reserved. These are development results.',
        'REC and relative errors use pooled scoring rows. Relative error is blank for zero actual power.',
        'Percentage metrics can be large near zero. Log and deviance metrics follow the exporter’s domain rules.',
    ]
    for row, note in enumerate(notes, 21):
        sheet.cell(row, metrics_col+1, note)
    for col in range(1, metrics_col+len(details.columns)+1):
        sheet.column_dimensions[get_column_letter(col)].width = 15
    sheet.column_dimensions['F'].width = 23
    sheet.column_dimensions['I'].width = 27
    sheet.freeze_panes = 'C3'


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source_workbook', type=Path)
    parser.add_argument('fold_workbook', type=Path)
    parser.add_argument('work', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    if args.source_workbook.resolve() == args.output.resolve():
        parser.error('Write the candidate to a path distinct from the source workbook.')
    sys.argv = sys.argv[:1]
    sys.path.insert(0, str(REPO))
    import RegressionFunctionModelToExcel as exporter

    source_hash = sha256(args.fold_workbook.read_bytes()).hexdigest()
    copy2(args.source_workbook, args.output)
    with pd.ExcelWriter(args.output, mode='a', engine='openpyxl', if_sheet_exists='overlay') as writer:
        for name in MODELS:
            settings = json.loads((args.work/f'{name}.json').read_text())
            if settings['source_sha256'] != source_hash:
                raise ValueError(f'{name} predictions came from a different fold workbook.')
            if name in writer.book.sheetnames:
                del writer.book[name]
            with np.load(args.work/f'{name}.npz') as predictions:
                write_model(writer, exporter, name, settings['selected'], predictions)
    preserve_source_sheets(args.source_workbook, args.output)
    report = load_workbook(args.output, read_only=True, data_only=True)
    for name in MODELS:
        chosen = json.loads((args.work/f'{name}.json').read_text())['selected']
        sheet = report[name]
        assert sheet['I4'].value == 'Scoring mean across folds'
        assert np.isclose(sheet['J4'].value, chosen['mean_r2'], rtol=1e-14)
        print(f'{name} | Mean scoring R² {sheet["J4"].value:.6f}')
    report.close()


if __name__ == '__main__':
    main()
