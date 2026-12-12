"""Install the three new partition sheets and preserve the original raw sheet."""
from copy import deepcopy
from hashlib import sha256
import json
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import numpy as np
from openpyxl import load_workbook
import pandas as pd
from sklearn.model_selection import KFold

from select_split import BACKUP, ROOT, SOURCE

TAB_NAMES = ['Data', 'Train_Data', 'Validation_Data', 'Test_Data']
SPREADSHEET = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
BOOK_XML = 'xl/workbook.xml'
REL_XML = 'xl/_rels/workbook.xml.rels'
TYPES_XML = '[Content_Types].xml'
KEEP_PARTS = {
    'docProps/app.xml', 'docProps/core.xml', 'xl/theme/theme1.xml', 'xl/styles.xml', '_rels/.rels',
    BOOK_XML, REL_XML, TYPES_XML, *(f'xl/worksheets/sheet{i}.xml' for i in range(1, 5)),
}


def tag(name):
    return f'{{{SPREADSHEET}}}{name}'


def xml_bytes(root):
    ET.register_namespace('', root.tag.split('}', 1)[0][1:])
    return ET.tostring(root, encoding='utf-8')


def retain_workbook_tabs(xml):
    root = ET.fromstring(xml)
    sheets = root.find(tag('sheets'))
    for sheet in list(sheets):
        if sheet.get('name') not in TAB_NAMES:
            sheets.remove(sheet)
    assert [sheet.get('name') for sheet in sheets] == TAB_NAMES
    names = root.find(tag('definedNames'))
    assert names is None or len(names) == 0
    ET.register_namespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    return xml_bytes(root)


def retain_relationships(xml):
    root = ET.fromstring(xml)
    for child in list(root):
        target = child.get('Target')
        if child.get('Type').endswith('/worksheet') and target.lstrip('/') not in KEEP_PARTS:
            root.remove(child)
    assert sum(child.get('Type').endswith('/worksheet') for child in root) == 4
    return xml_bytes(root)


def retain_content_types(xml):
    root = ET.fromstring(xml)
    for child in list(root):
        part = child.get('PartName')
        if part and part.lstrip('/') not in KEEP_PARTS:
            root.remove(child)
    return xml_bytes(root)


def partition_content(xml, shared_strings, expected_count):
    root = ET.fromstring(xml)
    rows = root.find(tag('sheetData'))
    assert len(rows) == expected_count+1
    for row in rows:
        assert len(row) == 9
        for cell in row:
            if row.get('r') == '1':
                cell.set('s', '4')  # Match the previous partition sheet header format.
            else:
                cell.attrib.pop('s', None)
                assert cell.get('t') in (None, 'n')
            if cell.get('t') == 's':
                original = cell.find(tag('v'))
                cell.remove(original)
                cell.set('t', 'inlineStr')
                value = ET.SubElement(cell, tag('is'))
                value.extend(deepcopy(list(shared_strings[int(original.text)])))
            assert cell.find(tag('f')) is None
    dimension = root.find(tag('dimension'))
    if dimension is None:
        dimension = ET.Element(tag('dimension'))
        position = 1 if root.find(tag('sheetPr')) is not None else 0
        root.insert(position, dimension)
    dimension.set('ref', f'A1:I{expected_count+1}')
    return xml_bytes(root)


def verify_results(candidate, source, manifest):
    data = pd.read_excel(BACKUP, sheet_name='Data')
    row_map = {name: np.asarray(rows) - 2 for name,rows in manifest['Original Excel row numbers'].items()}
    splitter = KFold(n_splits=5, shuffle=True, random_state=manifest['Seed'])
    with np.load(ROOT/'fold_predictions.npz') as predictions:
        np.testing.assert_array_equal(predictions['actual'], data['Power'])
        for number, (train, scored) in enumerate(splitter.split(data), 1):
            result = manifest['Fold scores'][number-1]
            assert result['Fold'] == number
            np.testing.assert_array_equal(predictions[f'fold_{number}_index'], scored)
            actual = predictions['actual'][scored]
            error = actual-predictions[f'fold_{number}_pred']
            expected_r2 = 1-np.square(error).sum()/np.square(actual-actual.mean()).sum()
            assert np.isclose(result['R2'], expected_r2, atol=1e-14)
            if number == manifest['Selected fold']:
                np.testing.assert_array_equal(row_map['Train_Data'], train)
                np.testing.assert_array_equal(np.r_[row_map['Validation_Data'], row_map['Test_Data']], scored)
    assert manifest['Selected fold'] == max(manifest['Fold scores'], key=lambda x: x['R2'])['Fold']
    np.testing.assert_array_equal(np.sort(np.hstack(list(row_map.values()))), np.arange(len(data)))
    with ZipFile(candidate) as target:
        assert target.testzip() is None
        assert set(target.namelist()) == KEEP_PARTS
        assert target.read('xl/worksheets/sheet1.xml') == source.read('xl/worksheets/sheet1.xml')
    book = load_workbook(candidate, read_only=True, data_only=True)
    assert book.sheetnames == TAB_NAMES
    for name, idx in row_map.items():
        sheet = book[name]
        assert sheet.max_row == len(idx)+1 and sheet.max_column == len(data.columns)
        values = sheet.values
        assert list(next(values)) == list(data.columns)
        np.testing.assert_array_equal(np.asarray(list(values)), data.iloc[idx].to_numpy())
    book.close()


def main():
    manifest = json.loads((ROOT/'manifest.json').read_text())
    expected_sha = manifest['Original workbook SHA-256']
    assert all(sha256(p.read_bytes()).hexdigest() == expected_sha for p in (SOURCE, BACKUP))
    candidate = ROOT/'candidate.xlsx'
    with ZipFile(BACKUP) as source, ZipFile(ROOT/'split-sheets.xlsx') as split:
        assert 'xl/worksheets/_rels/sheet1.xml.rels' not in source.namelist()
        shared = (ET.fromstring(split.read('xl/sharedStrings.xml'))
                  if 'xl/sharedStrings.xml' in split.namelist() else [])
        edits = {
            BOOK_XML: retain_workbook_tabs(source.read(BOOK_XML)),
            REL_XML: retain_relationships(source.read(REL_XML)),
            TYPES_XML: retain_content_types(source.read(TYPES_XML)),
        }
        for number, name in enumerate(TAB_NAMES[1:], 1):
            edits[f'xl/worksheets/sheet{number+1}.xml'] = partition_content(
                split.read(f'xl/worksheets/sheet{number}.xml'),
                shared, len(manifest['Original Excel row numbers'][name]),
            )
        with ZipFile(candidate, 'w', ZIP_DEFLATED) as target:
            for entry in source.namelist():
                if entry in KEEP_PARTS:
                    target.writestr(entry, edits[entry] if entry in edits else source.read(entry))
        verify_results(candidate, source, manifest)
    assert sha256(SOURCE.read_bytes()).hexdigest() == expected_sha
    candidate.replace(SOURCE)
    print(f'Installed {SOURCE}. Verified four sheets, exact raw values, and selected-fold row membership.')


if __name__ == '__main__':
    main()
