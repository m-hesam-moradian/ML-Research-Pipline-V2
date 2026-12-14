"""Verify and install the sampled training workbook and the ten fold sheets."""
import argparse
import json
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import numpy as np
from openpyxl import load_workbook

from assemble_workbook import NS, tag, write_sheet

REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
RELS = 'xl/_rels/workbook.xml.rels'
BOOK = 'xl/workbook.xml'
TYPES = '[Content_Types].xml'
REPORTS = ('Sampling_Report','SGB_KFold_Report','VIF_Report')


def xml(root):
    ET.register_namespace('', root.tag.split('}')[0][1:])
    ET.register_namespace('r', REL)
    return ET.tostring(root, encoding='utf-8')


def install_main(source, template, output, work, plan):
    wb = load_workbook(source, read_only=True)
    style = wb['Split_Report']
    heading, decimal, percent, bold, bold_decimal = [style[k]._style_id for k in ('A17','G18','C9','A24','B24')]
    wb.close()
    with ZipFile(source) as old, ZipFile(template) as new, ZipFile(output,'w',ZIP_DEFLATED,compresslevel=4) as dest:
        book, rels, types = [ET.fromstring(old.read(part)) for part in (BOOK, RELS, TYPES)]
        tabs = book.find(tag('sheets'))
        assert [x.get('name') for x in tabs] == ['Data','Encoded_Data','Train_Data','Validation_Data','Test_Data','Split_Report']
        tabs[-1].set('name','Full_Pool_Report')
        overrides = {}
        strings = [''.join(n.itertext()) for n in ET.fromstring(new.read('xl/sharedStrings.xml'))]
        for i,name in enumerate(REPORTS, 7):
            part = f'xl/worksheets/sheet{i}.xml'
            relation = f'rId{100+i}'
            ET.SubElement(tabs, tag('sheet'), {'name':name,'sheetId':str(i),f'{{{REL}}}id':relation})
            ET.SubElement(rels, rels[0].tag, {'Id':relation,'Type':REL+'/worksheet','Target':'/'+part})
            kind = next(n.tag for n in types if n.get('PartName') is not None)
            ET.SubElement(types,kind,{'PartName':'/'+part,'ContentType':'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'})
            chart = ET.fromstring(new.read(f'xl/worksheets/sheet{i-5}.xml'))
            for row in chart.find(tag('sheetData')):
                number = int(row.get('r'))
                for cell in row:
                    c = cell.get('r')[0]
                    cell.attrib.pop('s',None)
                    if cell.get('t') == 's':
                        text = strings[int(cell.find(tag('v')).text)]
                        cell.remove(cell.find(tag('v')))
                        cell.set('t','inlineStr')
                        ET.SubElement(ET.SubElement(cell,tag('is')),tag('t')).text = text
                    if number in {'Sampling_Report':{8,14,16+len(plan['sample']['coverage'])},
                                  'SGB_KFold_Report':{4},'VIF_Report':{5}}[name]:
                        cell.set('s',str(heading))
                    elif name == 'SGB_KFold_Report' and number == 11:
                        cell.set('s', str(bold if c == 'A' else bold_decimal))
                    elif name == 'Sampling_Report' and 15 <= number <= 14+len(plan['sample']['coverage']) and c in 'CD':
                        cell.set('s',str(percent))
                    elif ((name == 'Sampling_Report' and 9 <= number <= 12 and c != 'A')
                          or (name == 'SGB_KFold_Report' and 5 <= number <= 9 and c == 'G')
                          or (name == 'VIF_Report' and number >= 6 and c == 'D')):
                        cell.set('s',str(decimal))
            overrides[part] = xml(chart)
        overrides.update({BOOK:xml(book),RELS:xml(rels),TYPES:xml(types)})
        for name in old.namelist():
            if name == 'xl/worksheets/sheet3.xml':
                ET.register_namespace('', NS)
                write_sheet(dest,name,new.read('xl/worksheets/sheet1.xml'),work,plan['train_sheet'])
            elif name not in overrides:
                dest.writestr(name,old.read(name))
        for name,content in overrides.items():
            dest.writestr(name,content)


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('work',type=Path)
    p.add_argument('task',type=Path)
    args = p.parse_args()
    plan = json.loads((args.work/'folds.json').read_text())
    source = args.task/'Data.xlsx'
    staged = args.work/'Data_sampled.xlsx'
    fold_staged = args.work/'Fold_Data.xlsx'
    ET.register_namespace('',NS)
    with ZipFile(args.work/'fold_template.xlsx') as src, ZipFile(fold_staged,'w',ZIP_DEFLATED,compresslevel=4) as dest:
        sheets = {f'xl/worksheets/sheet{i}.xml':s for i,s in enumerate(plan['sheets'],1)}
        for name in src.namelist():
            if name in sheets:
                write_sheet(dest,name,src.read(name),args.work,sheets[name])
            else:
                dest.writestr(name,src.read(name))
    install_main(source,args.work/'report_template.xlsx',staged,args.work,plan)
    with ZipFile(source) as old, ZipFile(staged) as new:
        for i in (1,2,4,5,6):
            name=f'xl/worksheets/sheet{i}.xml'
            assert old.read(name)==new.read(name)
    wb = load_workbook(staged,read_only=True,data_only=True)
    assert wb['Train_Data'].max_row-1 == plan['sample']['sample_rows']
    np.testing.assert_allclose([wb['VIF_Report'][f'D{i}'].value for i in range(6,21)],
                               [row[3] for row in plan['vif']],rtol=1e-14)
    np.testing.assert_allclose([wb['SGB_KFold_Report'][f'G{i}'].value for i in range(5,10)],
                               [row[6] for row in plan['scores']],rtol=1e-14)
    assert np.isclose(wb['SGB_KFold_Report']['B11'].value, plan['mean_r2'], rtol=1e-14)
    wb.close()
    folds = load_workbook(fold_staged,read_only=True,data_only=True)
    assert folds.sheetnames == [s['name'] for s in plan['sheets']] and len(folds.sheetnames)==10
    for spec in plan['sheets']:
        sheet = folds[spec['name']]
        assert sheet.max_row-1 == spec['rows'] and list(next(sheet.values)) == spec['columns']
    folds.close()
    with ZipFile(staged) as a, ZipFile(fold_staged) as b:
        assert a.testzip() is None and b.testzip() is None
    staged.replace(source)
    fold_staged.replace(args.task/'Fold_Data.xlsx')
    print('Verified and installed sampled Data.xlsx and the ten-sheet Fold_Data.xlsx.')


if __name__ == '__main__':
    main()
