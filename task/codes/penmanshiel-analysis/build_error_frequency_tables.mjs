import fs from 'node:fs/promises';
import path from 'node:path';
import { Workbook, SpreadsheetFile } from '@oai/artifact-tool';

const [input, outputDir] = process.argv.slice(2);
const report = JSON.parse(await fs.readFile(input, 'utf8'));
const workbook = Workbook.create();

function label(sheet, row, text, bold = false) {
  const c = sheet.getRange(`A${row}`);
  c.values = [[text]];
  c.format.font.bold = bold;
}

function table(sheet, row, first, data) {
  const headers = [first, ...report.models.flatMap(name => [`${name} count`, `${name} share`])];
  sheet.getRangeByIndexes(row-1, 0, data.length+1, 7).values = [headers, ...data];
  const heading = sheet.getRangeByIndexes(row-1, 0, 1, 7);
  heading.format.font.bold = true;
  heading.format.horizontalAlignment = 'center';
  heading.format.borders = { preset: 'all', style: 'thin', color: '#000000' };
  for (const column of ['B','D','F']) sheet.getRange(`${column}${row+1}:${column}${row+data.length}`).setNumberFormat('#,##0');
  for (const column of ['C','E','G']) sheet.getRange(`${column}${row+1}:${column}${row+data.length}`).setNumberFormat('0.00%');
}

for (const [part, data] of Object.entries(report.partitions)) {
  const sheet = workbook.worksheets.add(`${part}_Error_Frequency`);
  for (let i=0; i<7; i++) sheet.getCell(0,i).format.columnWidth = i===0 ? 25 : 21;
  label(sheet, 1, `${part} error frequencies`, true);
  label(sheet, 2, `${data.rows.toLocaleString('en-US')} matched observations per model. The same bins apply to validation and test.`);
  label(sheet, 3, 'Residual is predicted power minus observed power. Intervals include their lower edge and exclude their upper edge.');
  function counts(key, labels) {
    const body = labels.map((name,i) => [name, ...report.models.flatMap(model => {
      const count = data.values[model][key][i];
      return [count,count/data.rows];
    })]);
    return [...body, ['Total',...report.models.flatMap(() => [data.rows,1])]];
  }
  label(sheet, 5, 'Signed residuals', true);
  table(sheet, 6, 'Signed residual bin (p.u.)', counts('signed',report.signed_labels));
  label(sheet, 17, 'Absolute errors', true);
  table(sheet, 18, 'Absolute error bin (p.u.)', counts('absolute',report.absolute_labels));
  label(sheet, 25, 'Cumulative error thresholds', true);
  table(sheet,26,'Threshold (p.u.)', [['under_002','Absolute error < 0.02'], ['under_005','Absolute error < 0.05'],
    ['at_least_010','Absolute error ≥ 0.10']].map(([key,name]) => [name,...report.models.flatMap(model => {
      const count = data.values[model][key];
      return [count,count/data.rows];
    })]));
}

workbook.recalculate();
for (const part of Object.keys(report.partitions)) {
  const chart = await workbook.render({sheetName: `${part}_Error_Frequency`, range: 'A1:G29', scale: .80, format: 'png'});
  await fs.writeFile(path.join(outputDir, `${part}_Frequency_Preview.png`), new Uint8Array(await chart.arrayBuffer()));
}
await (await SpreadsheetFile.exportXlsx(workbook)).save(path.join(outputDir,'frequency_tables.xlsx'));
