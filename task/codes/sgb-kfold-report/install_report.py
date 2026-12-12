"""Insert the authored diagnostic sheet while preserving the existing OOXML parts."""
from copy import deepcopy
from hashlib import sha256
import json
from math import isclose
from pathlib import Path
import sys
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from project_paths import TASK_DIR, run_dir

ROOT = run_dir('sgb-kfold-report')
SOURCE = TASK_DIR / 'Data.xlsx'
MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACKAGE = 'http://schemas.openxmlformats.org/package/2006/relationships'
NS = {'m': MAIN}
SHEET = 'SGB_KFold_Report'
BOOK_XML = 'xl/workbook.xml'
RELS_XML = 'xl/_rels/workbook.xml.rels'
TYPES_XML = '[Content_Types].xml'


def append_xml(xml, needle, element):
    assert xml.count(needle) == 1
    return xml.replace(needle, element.encode() + needle)


def sheet_content(report):
    data = ET.fromstring(report.read('xl/worksheets/sheet1.xml'))
    styles = ET.fromstring(report.read('xl/styles.xml'))
    fonts = styles.find('m:fonts', NS)
    xfs = styles.find('m:cellXfs', NS)
    existing_strings = 'xl/sharedStrings.xml' in report.namelist()
    strings = ET.fromstring(report.read('xl/sharedStrings.xml')) if existing_strings else []
    for cell in data.findall('.//m:c', NS):
        style = xfs[int(cell.get('s', '0'))]
        numeric = int(style.get('numFmtId', '0'))
        bold = fonts[int(style.get('fontId', '0'))].find('m:b', NS) is not None
        if numeric:
            assert not bold
            cell.set('s', '22')  # The existing benchmark's six-decimal numeric format.
        elif bold:
            cell.set('s', '4')  # The existing benchmark's column-heading format.
        else:
            cell.attrib.pop('s', None)
        if cell.get('t') == 's':
            value = cell.find('m:v', NS)
            content = strings[int(value.text)]
            cell.remove(value)
            cell.set('t', 'inlineStr')
            target = ET.SubElement(cell, f'{{{MAIN}}}is')
            target.extend(deepcopy(list(content)))
    assert not data.findall('.//m:f', NS)
    ET.register_namespace('', MAIN)
    return ET.tostring(data, encoding='utf-8')


def reinstall():
    source_sha = (ROOT / 'source.sha256').read_text().strip()
    assert sha256(SOURCE.read_bytes()).hexdigest() == source_sha
    candidate = ROOT / 'Data.xlsx'
    with ZipFile(SOURCE) as src, ZipFile(ROOT / 'report_sheet.xlsx') as report:
        workbook = src.read(BOOK_XML)
        relationships = src.read(RELS_XML)
        types = src.read(TYPES_XML)
        sheets = ET.fromstring(workbook).find('m:sheets', NS)
        assert SHEET not in [row.get('name') for row in sheets]
        sheet_id = 1 + max(int(row.get('sheetId')) for row in sheets)
        new_part = f'xl/worksheets/sheet{sheet_id}.xml'
        assert new_part not in src.namelist()
        relationships_id = [row.get('Id') for row in ET.fromstring(relationships)]
        rel_id = 'rId' + str(1 + max(int(r[3:]) for r in relationships_id))
        edited = {
            BOOK_XML: append_xml(workbook, b'</sheets>',
                f'<sheet xmlns:r="{REL}" name="{SHEET}" sheetId="{sheet_id}" state="visible" r:id="{rel_id}"/>'),
            RELS_XML: append_xml(relationships, b'</Relationships>',
                f'<Relationship Type="{REL}/worksheet" Target="/{new_part}" Id="{rel_id}"/>'),
            TYPES_XML: append_xml(types, b'</Types>',
                f'<Override PartName="/{new_part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'),
        }
        with ZipFile(candidate, 'w', ZIP_DEFLATED) as out:
            for name in src.namelist():
                out.writestr(name, edited[name] if name in edited else src.read(name))
            out.writestr(new_part, sheet_content(report))
        with ZipFile(candidate) as out:
            assert out.testzip() is None
            assert set(out.namelist()) - set(src.namelist()) == {new_part}
            assert all(out.read(part) == src.read(part) for part in src.namelist() if part not in edited)

    with SOURCE.open('rb') as original, candidate.open('rb') as new:
        old = load_workbook(original, read_only=True)
        updated = load_workbook(new, read_only=True, data_only=True)
        assert updated.sheetnames == old.sheetnames + [SHEET]
        table = updated[SHEET]
        blocks = json.loads((ROOT / 'report.json').read_text())
        expected_row = 1
        all_rows = list(table.iter_rows(values_only=True))
        for title, records in blocks:
            assert all_rows[expected_row-1][0] == title
            for i, record in enumerate(records, start=expected_row):
                for actual, expected in zip(all_rows[i], record):
                    if isinstance(expected, (int, float)):
                        assert isclose(actual, expected, rel_tol=1e-13, abs_tol=1e-200), (actual, expected)
                    else:
                        assert actual == expected, (actual, expected)
            expected_row += len(records) + 3
        old.close()
        updated.close()

    assert sha256(SOURCE.read_bytes()).hexdigest() == source_sha
    candidate.replace(SOURCE)
    print(f'Installed {SHEET} in {SOURCE}. All earlier sheet and drawing parts match byte for byte.')


if __name__ == '__main__':
    reinstall()
