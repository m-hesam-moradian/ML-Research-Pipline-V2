import fs from 'node:fs/promises';
import path from 'node:path';
import { Workbook, SpreadsheetFile } from '@oai/artifact-tool';

const [input, outputDir] = process.argv.slice(2);
const report = JSON.parse(await fs.readFile(input, 'utf8'));
const workbook = Workbook.create();

function table(sheet, row, headers, values) {
  sheet.getRangeByIndexes(row-1, 0, 1+values.length, headers.length).values = [headers, ...values];
  const heading = sheet.getRangeByIndexes(row-1, 0, 1, headers.length);
  heading.format.font.bold = true;
  heading.format.horizontalAlignment = 'center';
  heading.format.borders = { preset: 'all', style: 'thin', color: '#000000' };
}

function label(sheet, row, value, bold = false) {
  const cell = sheet.getRange(`A${row}`);
  cell.values = [[value]];
  cell.format.font.bold = bold;
}

for (const [part, data] of Object.entries(report.partitions)) {
  const sheet = workbook.worksheets.add(`${part}_Stats`);
  for (const [i, width] of [19, 20, 20, 14, 14, 14, 18, 14, 14, 14, 14, 22].entries()) {
    sheet.getCell(0, i).format.columnWidth = width;
  }
  label(sheet, 1, `${part} model comparison`, true);
  label(sheet, 2, `${data.observations.toLocaleString('en-US')} paired rows at ${data.timestamps.toLocaleString('en-US')} timestamps. ${report.repetitions.toLocaleString('en-US')} circular block bootstrap replicates at each block length.`);
  label(sheet, 3, 'Model intervals are pointwise 95% intervals. Paired intervals are simultaneous across 72 MAE and RMSE contrasts within this set.');
  label(sheet, 4, 'Differences are model A minus model B in per-unit power. Negative values favor model A.');
  table(sheet, 6, ['Model', 'R²', 'R² lower', 'R² upper', 'MAE', 'MAE lower', 'MAE upper', 'RMSE', 'RMSE lower', 'RMSE upper'],
    data.models.map(model => [model.model, ...model['R²'], ...model.MAE, ...model.RMSE]));
  sheet.getRange('B7:J15').setNumberFormat('0.00000');

  label(sheet, 17, 'Paired error differences', true);
  label(sheet, 18, 'The 12-hour block is the main estimate. A direction is stable when all three block lengths resolve the same sign.');
  const pairs = ['MAE', 'RMSE'].flatMap(metric => data.pairs.filter(row => row.metric === metric));
  table(sheet, 20, ['Metric', 'Model A', 'Model B', 'A − B', '12 h lower', '12 h upper', '12 h adjusted p',
    '6 h lower', '6 h upper', '24 h lower', '24 h upper', 'Stable direction'], pairs.map(row => [
    row.metric, row.a, row.b, row.delta, ...row.intervals['12'], row.p_adjusted,
    ...row.intervals['6'], ...row.intervals['24'], row.stable,
  ]));
  sheet.getRange('D21:K92').setNumberFormat('0.00000');
  sheet.getRange('G21:G92').setNumberFormat('0.0000');
  label(sheet, 94, 'Resampling keeps all turbines at each timestamp together and uses identical block draws for all models.');
  label(sheet, 95, 'Approximate 95% simultaneous intervals use the maximum standardized bootstrap deviation within this set.');
  label(sheet, 96, 'Intervals describe these fixed predictions over a holdout of about ten days. Wider temporal generalization needs more holdout periods.');
}

workbook.recalculate();
for (const part of Object.keys(report.partitions)) {
  const preview = await workbook.render({sheetName: `${part}_Stats`, range: 'A1:L25', scale: .75, format: 'png'});
  await fs.writeFile(path.join(outputDir, `${part}_Stats_Preview.png`), new Uint8Array(await preview.arrayBuffer()));
}
const file = await SpreadsheetFile.exportXlsx(workbook);
await file.save(path.join(outputDir, 'paired_stats.xlsx'));
