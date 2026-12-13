"""Merge the authored data shards and verify the Penmanshiel workbook."""
import argparse
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import numpy as np
from openpyxl import load_workbook

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'


def tag(name):
    return f'{{{NS}}}{name}'


def row_bytes(row):
    return ET.tostring(row, encoding='utf-8').replace(f' xmlns="{NS}"'.encode(), b'', 1)


def write_shard(stream, work, part, width, offset):
    expected = json.loads((work/'chunks'/f'{part["part"]}.json').read_text())
    with ZipFile(work/'parts'/f'{part["part"]}.xlsx') as shard:
        rows = ET.fromstring(shard.read('xl/worksheets/sheet1.xml')).find(tag('sheetData'))
        if 'xl/sharedStrings.xml' in shard.namelist():
            strings = [''.join(item.itertext()) for item in ET.fromstring(shard.read('xl/sharedStrings.xml'))]
        else:
            strings = []
    assert len(rows) == len(expected) == part['rows']
    output = []
    for index, (row, values) in enumerate(zip(rows, expected), start=1):
        assert int(row.get('r')) == index and len(row) == len(values) == width
        row.set('r', str(offset+index))
        for column, (cell, value) in enumerate(zip(row, values)):
            assert cell.find(tag('f')) is None
            cell.set('r', f'{chr(65+column)}{offset+index}')
            cell.attrib.pop('s', None)
            code = cell.get('t')
            v = cell.find(tag('v'))
            if isinstance(value, str):
                if code == 's':
                    actual = strings[int(v.text)]
                elif code == 'inlineStr':
                    actual = ''.join(cell.find(tag('is')).itertext())
                else:
                    assert code == 'str'
                    actual = v.text
                assert value == actual
                cell.clear()
                cell.set('r', f'{chr(65+column)}{offset+index}')
                cell.set('t', 'inlineStr')
                inline = ET.SubElement(cell, tag('is'))
                ET.SubElement(inline, tag('t')).text = actual
            else:
                assert code in (None, 'n')
                assert float(v.text) == value, (part['part'], index, column, v.text, value)
        output.append(row_bytes(row))
    stream.write(b''.join(output))
    print(f'Checked {part["part"]} | {len(expected):,} rows', flush=True)


def write_sheet(out, name, template, work, spec):
    root = ET.fromstring(template)
    sheet_data = root.find(tag('sheetData'))
    assert len(sheet_data) == 1
    header = row_bytes(sheet_data[0])
    sheet_data.clear()
    dimension = root.find(tag('dimension'))
    if dimension is None:
        dimension = ET.Element(tag('dimension'))
        root.insert(1 if root.find(tag('sheetPr')) is not None else 0, dimension)
    width = len(spec['columns'])
    dimension.set('ref', f'A1:{chr(64+width)}{spec["rows"]+1}')
    pre, post = ET.tostring(root, encoding='utf-8').split(b'<sheetData />', 1)
    with out.open(name, 'w') as stream:
        stream.write(pre+b'<sheetData>'+header)
        offset = 1
        for part in spec['chunks']:
            write_shard(stream, work, part, width, offset)
            offset += part['rows']
        stream.write(b'</sheetData>'+post)
    assert offset == spec['rows']+1


def verify(candidate, work, plan):
    with ZipFile(candidate) as package:
        assert package.testzip() is None
    results = json.loads((work/'cv_results.json').read_text())
    workbook = load_workbook(candidate, read_only=True, data_only=True)
    assert workbook.sheetnames == [spec['name'] for spec in plan['sheets']] + ['Split_Report']
    for spec in plan['sheets']:
        sheet = workbook[spec['name']]
        assert sheet.max_row == spec['rows']+1 and sheet.max_column == len(spec['columns'])
        assert list(next(sheet.values)) == spec['columns']
    report = workbook['Split_Report']
    assert [report[f'B{row}'].value for row in (9,10,11)] == [p['rows'] for p in plan['partitions'].values()]
    for row, (label, scores) in enumerate(results.items(), start=26):
        assert report[f'A{row}'].value == label
        assert np.isclose(report[f'B{row}'].value, scores['mean']['r2'], rtol=1e-14)
    workbook.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('work', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    assert not args.output.exists(), f'{args.output} already exists'
    plan = json.loads((args.work/'plan.json').read_text())
    parts = {f'xl/worksheets/sheet{number}.xml': spec for number, spec in enumerate(plan['sheets'], 1)}
    ET.register_namespace('', NS)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=args.output.parent) as temp:
        candidate = Path(temp)/args.output.name
        with ZipFile(args.work/'template.xlsx') as source, ZipFile(candidate, 'w', ZIP_DEFLATED, compresslevel=4) as output:
            for name in source.namelist():
                if name in parts:
                    write_sheet(output, name, source.read(name), args.work, parts[name])
                else:
                    output.writestr(name, source.read(name))
        verify(candidate, args.work, plan)
        candidate.replace(args.output)
    print(f'Verified and installed {args.output} | {args.output.stat().st_size:,} bytes')


if __name__ == '__main__':
    main()
