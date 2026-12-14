import fs from 'node:fs/promises';
import path from 'node:path';
import { Workbook, SpreadsheetFile } from '@oai/artifact-tool';

const [input, outputDir] = process.argv.slice(2);
const reports = JSON.parse(await fs.readFile(input, 'utf8'));
const workbook = Workbook.create();

function label(sheet, row, text, bold = false) {
  const cell = sheet.getRange(`A${row}`);
  cell.values = [[text]];
  cell.format.font.bold = bold;
}

for (const [part, data] of Object.entries(reports)) {
  const [day, halfDay] = data.block_tests;
  const sheet = workbook.worksheets.add(`${part}_Wilcoxon`);
  const widths = [13, 18, 18, 19, 13, 12, 14, 14, 19, 13, 12, 14, 14];
  widths.forEach((width, i) => { sheet.getCell(0, i).format.columnWidth = width; });
  label(sheet, 1, `${part} Wilcoxon signed-rank comparison`, true);
  label(sheet, 2, 'The test pairs model errors within complete, non-overlapping timestamp blocks. All turbines at a timestamp stay together.');
  label(sheet, 3, `${data.observations.toLocaleString('en-US')} holdout rows. 24 h uses ${day.full_blocks} blocks and ${day.used_rows.toLocaleString('en-US')} rows. 12 h uses ${halfDay.full_blocks} blocks and ${halfDay.used_rows.toLocaleString('en-US')} rows.`);
  label(sheet, 4, `The partial tail is excluded from this test (${day.omitted_timestamps} timestamps at 24 h and ${halfDay.omitted_timestamps} at 12 h). The complete holdout was used in the block bootstrap.`);
  label(sheet, 5, 'The two-sided signed-rank p-value uses the exact sign distribution. Zero differences are dropped. Holm adjustment covers 72 contrasts per block length and holdout.');
  label(sheet, 6, 'A − B is the median paired block error difference in per-unit power. A negative difference favors A. W is the smaller signed rank sum.');
  label(sheet, 7, 'These are supplementary tests. Serial dependence can remain across blocks, and the paired signed-rank test assumes symmetric block differences.');
  const headers = ['Metric','Model A','Model B','24 h median A − B','24 h W','24 h n','24 h raw p','24 h Holm p',
    '12 h median A − B','12 h W','12 h n','12 h raw p','12 h Holm p'];
  const rows = day.pairs.map((record, i) => {
    const other = halfDay.pairs[i];
    if (record.metric !== other.metric || record.a !== other.a || record.b !== other.b) throw new Error('Unmatched contrasts');
    return [record.metric, record.a, record.b, record.median_difference, record.w, record.n, record.p, record.p_holm,
      other.median_difference, other.w, other.n, other.p, other.p_holm];
  });
  sheet.getRangeByIndexes(8, 0, rows.length+1, headers.length).values = [headers, ...rows];
  const header = sheet.getRangeByIndexes(8, 0, 1, headers.length);
  header.format.font.bold = true;
  header.format.horizontalAlignment = 'center';
  header.format.borders = { preset: 'all', style: 'thin', color: '#000000' };
  for (const column of ['D','I']) sheet.getRange(`${column}10:${column}81`).setNumberFormat('0.00000');
  for (const column of ['G','H','L','M']) sheet.getRange(`${column}10:${column}81`).setNumberFormat('0.000000');
  for (const column of ['E','J']) sheet.getRange(`${column}10:${column}81`).setNumberFormat('0.0');
}

workbook.recalculate();
const image = await workbook.render({sheetName: 'Test_Wilcoxon', range: 'A1:M15', scale: .72, format: 'png'});
await fs.writeFile(path.join(outputDir, 'Wilcoxon_Preview.png'), new Uint8Array(await image.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(workbook)).save(path.join(outputDir, 'wilcoxon_tables.xlsx'));
