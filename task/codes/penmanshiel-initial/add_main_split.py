"""Append the frozen main Penmanshiel split to the sampled fold workbook."""

import argparse
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import load_workbook

from assemble_workbook import NS, tag, write_sheet
from install_sampled_folds import BOOK, REL, RELS, TYPES, xml


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('fold_workbook', type=Path)
    parser.add_argument('sample_work', type=Path)
    parser.add_argument('full_work', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()

    sample = json.loads((args.sample_work/'folds.json').read_text())
    full = json.loads((args.full_work/'plan.json').read_text())
    partitions = {sheet['name']: sheet for sheet in full['sheets']}
    additions = [
        ('Full_Train_Data', args.full_work, partitions['Train_Data']),
        ('Train_Data', args.sample_work, sample['train_sheet']),
        ('Validation_Data', args.full_work, partitions['Validation_Data']),
        ('Test_Data', args.full_work, partitions['Test_Data']),
    ]
    fold_names = [sheet['name'] for sheet in sample['sheets']]
    additions_names = [name for name, _, _ in additions]

    with TemporaryDirectory(dir=args.output.parent) as temp:
        candidate = Path(temp)/args.output.name
        template_path = args.sample_work/'fold_template.xlsx'
        with ZipFile(args.fold_workbook) as source, ZipFile(template_path) as template, \
             ZipFile(candidate, 'w', ZIP_DEFLATED, compresslevel=4) as output:
            for entry in ('xl/sharedStrings.xml', 'xl/styles.xml'):
                assert source.read(entry) == template.read(entry)
            header = template.read('xl/worksheets/sheet1.xml')
            book, rels, types = [ET.fromstring(source.read(name)) for name in (BOOK, RELS, TYPES)]
            tabs = book.find(tag('sheets'))
            names = [tab.get('name') for tab in tabs]
            if names != fold_names:
                raise ValueError('Start from the ten-sheet workbook created by install_sampled_folds.py.')
            worksheet_type = next(node for node in types if node.get('PartName') == '/xl/worksheets/sheet1.xml')
            for i, (name, work, spec) in enumerate(additions, len(names)+1):
                part = f'xl/worksheets/sheet{i}.xml'
                relation = f'rId{200+i}'
                ET.SubElement(tabs, tag('sheet'), {'name': name, 'sheetId': str(i), f'{{{REL}}}id': relation})
                ET.SubElement(rels, rels[0].tag, {'Id': relation, 'Type': f'{REL}/worksheet', 'Target': f'/{part}'})
                ET.SubElement(types, worksheet_type.tag, {'PartName': f'/{part}', 'ContentType': worksheet_type.get('ContentType')})
                ET.register_namespace('', NS)
                write_sheet(output, part, header, work, spec)
            overrides = {BOOK: xml(book), RELS: xml(rels), TYPES: xml(types)}
            for name in source.namelist():
                output.writestr(name, overrides[name] if name in overrides else source.read(name))

        workbook = load_workbook(candidate, read_only=True, data_only=True)
        assert workbook.sheetnames == fold_names + additions_names
        for name, _, spec in additions:
            sheet = workbook[name]
            assert sheet.max_row == spec['rows']+1 and list(next(sheet.values)) == spec['columns']
        workbook.close()
        with ZipFile(candidate) as output:
            assert output.testzip() is None
        candidate.replace(args.output)
    print(f'Added {", ".join(additions_names)} to {args.output}.')


if __name__ == '__main__':
    main()
