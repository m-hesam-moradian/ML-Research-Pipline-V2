"""Assemble the authored sheets into one workbook and verify every cell."""
from contextlib import ExitStack
from hashlib import sha256
import json
from pathlib import Path, PurePosixPath
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import numpy as np
from openpyxl import load_workbook
import pandas as pd

from prepare import BOOK, ROOT

SPREADSHEET = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
BOOK_XML = 'xl/workbook.xml'
REL_XML = 'xl/_rels/workbook.xml.rels'
TYPES_XML = '[Content_Types].xml'
SHEET_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
COMMON_PARTS = ('docProps/app.xml', 'docProps/core.xml', 'xl/theme/theme1.xml',
                'xl/styles.xml', '_rels/.rels')
OUTPUT = BOOK.parent / 'ANOVA_KFold_Data.xlsx'


def tag(name):
    return f'{{{SPREADSHEET}}}{name}'


def serialize(root):
    ET.register_namespace('', root.tag.split('}', 1)[0][1:])
    ET.register_namespace('r', REL)
    return ET.tostring(root, encoding='utf-8')


def catalog(package):
    sheets = ET.fromstring(package.read(BOOK_XML)).find(tag('sheets'))
    relationships = {
        node.get('Id'): node.get('Target')
        for node in ET.fromstring(package.read(REL_XML))
        if node.get('Type').endswith('/worksheet')
    }
    return {
        sheet.get('name'): (target[1:] if target.startswith('/') else str(PurePosixPath('xl') / target))
        for sheet in sheets
        for target in [relationships[sheet.get(f'{{{REL}}}id')]]
    }


def new_catalog(source, names):
    workbook = ET.fromstring(source.read(BOOK_XML))
    workbook.find(tag('sheets')).clear()
    defined = workbook.find(tag('definedNames'))
    assert defined is None or len(defined) == 0

    relationships = ET.fromstring(source.read(REL_XML))
    rel_tag = relationships[0].tag
    for node in list(relationships):
        if node.get('Type').endswith('/worksheet'):
            relationships.remove(node)

    types = ET.fromstring(source.read(TYPES_XML))
    override_tag = next(node.tag for node in types if node.get('PartName') is not None)
    for node in list(types):
        if node.get('ContentType') == SHEET_CONTENT_TYPE:
            types.remove(node)

    targets = {}
    for index, name in enumerate(names, 1):
        rel_id = f'rId{100+index}'
        part = f'xl/worksheets/sheet{index}.xml'
        ET.SubElement(workbook.find(tag('sheets')), tag('sheet'), {
            'name': name, 'sheetId': str(index), 'state': 'visible', f'{{{REL}}}id': rel_id,
        })
        ET.SubElement(relationships, rel_tag, {'Type': f'{REL}/worksheet', 'Id': rel_id, 'Target': f'/{part}'})
        ET.SubElement(types, override_tag, {'PartName': f'/{part}', 'ContentType': SHEET_CONTENT_TYPE})
        targets[name] = part

    return {
        BOOK_XML: serialize(workbook), REL_XML: serialize(relationships), TYPES_XML: serialize(types)
    }, targets


def check_sheet(part, strings, headers, values):
    root = ET.fromstring(part)
    rows = root.find(tag('sheetData'))
    assert len(rows) == len(values)+1
    first = rows[0]
    assert first.get('r') == '1' and len(first) == len(headers)
    for cell, label in zip(first, headers):
        if cell.get('t') == 's':
            text = strings[int(cell.find(tag('v')).text)]
        elif cell.get('t') == 'str':
            text = cell.find(tag('v')).text
        else:
            inline = cell.find(tag('is'))
            assert inline is not None
            text = ''.join(inline.itertext())
        assert text == label, (text, label)
        for child in list(cell):
            cell.remove(child)
        cell.set('t', 'inlineStr')
        cell.set('s', '4')  # Plain centered heading from the existing data sheets.
        inline = ET.SubElement(cell, tag('is'))
        ET.SubElement(inline, tag('t')).text = text

    actual = np.empty(values.shape)
    for index, row in enumerate(rows[1:]):
        assert int(row.get('r')) == index+2 and len(row) == len(headers)
        for pos, cell in enumerate(row):
            assert cell.get('t') in (None, 'n') and cell.find(tag('f')) is None
            actual[index, pos] = float(cell.find(tag('v')).text)
            cell.attrib.pop('s', None)
    np.testing.assert_array_equal(actual, values)
    dimension = root.find(tag('dimension'))
    if dimension is None:
        dimension = ET.Element(tag('dimension'))
        root.insert(1 if root.find(tag('sheetPr')) is not None else 0, dimension)
    dimension.set('ref', f'A1:{chr(64 + len(headers))}{len(values)+1}')
    return serialize(root)


def main():
    manifest = json.loads((ROOT/'manifest.json').read_text())
    assert sha256(BOOK.read_bytes()).hexdigest() == manifest['source_sha256']
    source_data = pd.read_excel(BOOK, sheet_name=manifest['source_sheet'])
    assert source_data.columns.tolist() == manifest['headers']
    data = source_data.to_numpy()
    specs = [
        (f"K{k}_Fold{fold['number']}_{kind}", k, fold, kind)
        for k in manifest['feature_counts']
        for fold in manifest['folds']
        for kind in ('Train', 'Test')
    ]
    names = [item[0] for item in specs]
    assert len(names) == len(set(names)) == 30

    candidate = ROOT/'candidate.xlsx'
    with ExitStack() as stack:
        source = stack.enter_context(ZipFile(BOOK))
        archives = {
            (fold['number'], cohort): stack.enter_context(ZipFile(ROOT/f"fold-{fold['number']}-{cohort}.xlsx"))
            for fold in manifest['folds']
            for cohort in ('reduced', 'original')
        }
        parts = {number: catalog(package) for number,package in archives.items()}
        strings = {
            number: [''.join(item.itertext()) for item in ET.fromstring(package.read('xl/sharedStrings.xml'))]
            if 'xl/sharedStrings.xml' in package.namelist() else []
            for number,package in archives.items()
        }
        metadata, addresses = new_catalog(source, names)
        with ZipFile(candidate, 'w', ZIP_DEFLATED, compresslevel=5) as out:
            for name in COMMON_PARTS:
                out.writestr(name, source.read(name))
            for name, content in metadata.items():
                out.writestr(name, content)
            for name, k, fold, kind in specs:
                number = fold['number']
                archive_key = (number, 'original' if k == 8 else 'reduced')
                columns = [*fold['column_positions'][str(k)], data.shape[1]-1]
                rows = fold[kind.lower()]
                expected = data[np.ix_(rows, columns)]
                headers = source_data.columns[columns].tolist()
                part = archives[archive_key].read(parts[archive_key][name])
                out.writestr(addresses[name], check_sheet(part, strings[archive_key], headers, expected))
                print(f'Verified {name} | {len(rows)} rows', flush=True)

    with ZipFile(candidate) as saved:
        assert saved.testzip() is None
        assert sum(name.startswith('xl/worksheets/sheet') for name in saved.namelist()) == 30
    review = load_workbook(candidate, read_only=True, data_only=True)
    assert review.sheetnames == names
    for name,k,fold,kind in specs:
        sheet = review[name]
        assert (sheet.max_row, sheet.max_column) == (len(fold[kind.lower()])+1, k+1)
    review.close()
    assert sha256(BOOK.read_bytes()).hexdigest() == manifest['source_sha256']
    assert not OUTPUT.exists(), f'{OUTPUT} already exists'
    candidate.replace(OUTPUT)
    print(f'Installed {OUTPUT} | {OUTPUT.stat().st_size} bytes')


if __name__ == '__main__':
    main()
