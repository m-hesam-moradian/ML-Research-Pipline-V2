"""Write the three full-run single-model tabs in the optimizer report layout."""

import argparse
import csv
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from threadpoolctl import threadpool_limits

from fit import FEATURES, MODELS, PARAMETERS, SEED, TARGET

sys.path.insert(0, str(Path(__file__).resolve().parents[3]))
from RegressionFunctionModelToExcel import build_rec_curve, build_relative_error_table, compute_regression_metrics


PARTITIONS = {'Train': 'Full_Train_Data', 'Validation': 'Validation_Data', 'Test': 'Test_Data'}
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
REL_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
CELL_COLUMN = re.compile(r'[A-Z]+')


def workbook_parts(package):
    relationships = etree.fromstring(package.read('xl/_rels/workbook.xml.rels'))
    targets = {rel.get('Id'): rel.get('Target') for rel in relationships}
    tabs = etree.fromstring(package.read('xl/workbook.xml')).find(NS+'sheets')
    return {tab.get('name'): target.lstrip('/') if target.startswith('/') else 'xl/'+target
            for tab in tabs for target in [targets[tab.get(REL_ID)]]}


def replace_value(cell, value):
    for element in list(cell):
        cell.remove(element)
    cell.attrib.pop('t', None)
    if isinstance(value, str):
        cell.set('t', 'inlineStr')
        etree.SubElement(etree.SubElement(cell, NS+'is'), NS+'t').text = value
    elif np.isfinite(value):
        etree.SubElement(cell, NS+'v').text = str(value)


def fit_full(model_name, blocks):
    parameters = PARAMETERS[model_name]
    settings = {'random_state': SEED, **parameters}
    if model_name == 'LGBR':
        settings.update(num_leaves=2**parameters['max_depth'], n_jobs=1, verbosity=-1)
    train = blocks['Train']
    fitted = MODELS[model_name](**settings).fit(train[FEATURES], train[TARGET])
    return {name: (frame[TARGET].to_numpy(), fitted.predict(frame[FEATURES])) for name, frame in blocks.items()}


def write_sheet(template, name, forecasts, metric_names):
    sheet = etree.fromstring(template)
    rows = sheet.find(NS+'sheetData')
    test = forecasts['Test']
    rec = list(build_rec_curve(*test).itertuples(index=False, name=None))
    relative = build_relative_error_table(*test)['Relative_Error'].to_numpy()
    relative[test[0] == 0] = np.nan
    params = list(PARAMETERS[name].values())
    metrics = []
    for _, (actual, predicted) in forecasts.items():
        with np.errstate(divide='ignore', invalid='ignore'):
            scores = compute_regression_metrics(actual, predicted)
        metrics.append([len(actual), *(scores[key] for key in metric_names)])
    actual = np.concatenate([pair[0] for pair in forecasts.values()])
    predicted = np.concatenate([pair[1] for pair in forecasts.values()])
    if len(rows) != len(actual)+2:
        raise ValueError(f'{name}: optimizer layout and outer split have different row counts.')
    for row in rows:
        index = int(row.get('r'))
        cells = {CELL_COLUMN.match(cell.get('r')).group(): cell for cell in row}
        if index == 1:
            replace_value(cells['A'], f'{name}_Full | Penmanshiel power estimation')
        if index <= 2:
            continue
        if abs(float(cells['A'].findtext(NS+'v'))-actual[index-3]) > 5e-14:
            raise ValueError(f'{name}: target order differs from the optimizer at row {index}.')
        cells['B'].find(NS+'v').text = repr(float(predicted[index-3]))
        if index <= 5:
            replace_value(cells['G'], params[index-3])
            columns = list(cells).index('J')
            for column, value in zip(list(cells)[columns:], metrics[index-3], strict=True):
                replace_value(cells[column], value)
        elif index >= 6:
            for column, cell in cells.items():
                if column not in ('A', 'B', 'C', 'D', 'F', 'G'):
                    row.remove(cell)
            if 11 <= index <= 210:
                for column, value in zip(('F', 'G'), rec[index-11], strict=True):
                    replace_value(cells[column], value)
            elif 215 <= index < len(relative)+215:
                cell = cells.get('F')
                if cell is None:
                    cell = etree.SubElement(row, NS+'c', r=f'F{index}')
                replace_value(cell, relative[index-215])
    return etree.tostring(sheet, encoding='UTF-8', xml_declaration=True), metrics


def save_development_scores(workbook, output):
    with output.open('w', encoding='utf-8', newline='') as handle:
        writer = csv.writer(handle)
        for i, name in enumerate(MODELS):
            sheet = workbook[f'{name}_Full']
            rows = list(sheet.iter_rows(min_row=8, max_row=18, min_col=9, max_col=43, values_only=True))
            if rows[0][:3] != ('Fold', 'Set', 'Rows'):
                raise ValueError('Expected the original full-pool fold reports for the CSV export.')
            if i == 0:
                writer.writerow(['model', *rows[0]])
            writer.writerows([name, *row] for row in rows[1:])
            for label, *values in sheet.iter_rows(min_row=3, max_row=6, min_col=9, max_col=41, values_only=True):
                writer.writerow([name, '', label, '', *values])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('fold_workbook', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--development-csv', type=Path, help='Save the earlier full-pool fold metrics before replacement.')
    args = parser.parse_args()
    if args.workbook.resolve() == args.output.resolve():
        parser.error('Choose a separate output workbook.')
    source = load_workbook(args.workbook, read_only=True, data_only=True)
    try:
        if args.development_csv:
            save_development_scores(source, args.development_csv)
        reference = {row[0]: row[2:] for row in source['Model_Comparison'].iter_rows(
            min_row=6, max_row=14, max_col=8, values_only=True)}
        metric_names = {name: next(source[f'{name} + FOA'].iter_rows(min_row=2, max_row=2, min_col=11,
                                                                  max_col=42, values_only=True)) for name in MODELS}
    finally:
        source.close()
    frames = pd.read_excel(args.fold_workbook, sheet_name=list(PARTITIONS.values()))
    blocks = {name: frames[sheet] for name, sheet in PARTITIONS.items()}
    with ZipFile(args.workbook) as original, TemporaryDirectory(dir=args.output.parent) as tmp:
        parts = workbook_parts(original)
        replacements = {}
        for name in MODELS:
            with threadpool_limits(limits=1):
                forecasts = fit_full(name, blocks)
            payload, metrics = write_sheet(original.read(parts[f'{name} + FOA']), name, forecasts, metric_names[name])
            np.testing.assert_allclose([*metrics[1][1:4], *metrics[2][1:4]], reference[name], rtol=0, atol=1e-10)
            replacements[parts[f'{name}_Full']] = Path(tmp)/f'{name}.xml'
            replacements[parts[f'{name}_Full']].write_bytes(payload)
            print(f'{name}_Full verified at {[int(row[0]) for row in metrics]} rows', flush=True)
        candidate = Path(tmp)/'candidate.xlsx'
        with ZipFile(candidate, 'w', ZIP_DEFLATED, compresslevel=6) as out:
            for item in original.infolist():
                part = item.filename
                if part in replacements:
                    out.write(replacements[part], part)
                else:
                    out.writestr(item, original.read(item))
        with ZipFile(candidate) as out:
            if out.testzip() is not None:
                raise ValueError('The updated workbook failed its archive integrity check.')
        candidate.replace(args.output)


if __name__ == '__main__':
    main()
