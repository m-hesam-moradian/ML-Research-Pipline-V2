import fs from 'node:fs/promises';
import path from 'node:path';
import { Workbook, SpreadsheetFile } from '@oai/artifact-tool';

const [input, outputDir] = process.argv.slice(2);
const data = JSON.parse(await fs.readFile(input, 'utf8'));
const meta = data.meta;
const workbook = Workbook.create();
const fast = workbook.worksheets.add('FAST_Sensitivity');
const anova = workbook.worksheets.add('ANOVA_Sensitivity');

function label(sheet, row, text, bold = false) {
  const cell = sheet.getRange(`A${row}`);
  cell.values = [[text]];
  cell.format.font.bold = bold;
}

function table(sheet, row, headers, rows) {
  sheet.getRangeByIndexes(row-1, 0, rows.length+1, headers.length).values = [headers, ...rows];
  const header = sheet.getRangeByIndexes(row-1, 0, 1, headers.length);
  header.format.font.bold = true;
  header.format.horizontalAlignment = 'center';
  header.format.borders = { preset: 'all', style: 'thin', color: '#000000' };
}

for (const sheet of [fast, anova]) {
  [24, 58, 18, 18, 18, 19, 20, 20, 13, 13, 13, 13, 13, 13].forEach((width, i) => {
    sheet.getCell(0, i).format.columnWidth = width;
  });
}

label(fast, 1, 'Extended Fourier Amplitude Sensitivity Test (eFAST)', true);
label(fast, 2, `Selected models were refit on ${meta.training_rows.toLocaleString('en-US')} training rows. Inputs vary independently over their empirical 5th–95th percentiles.`);
label(fast, 3, `${meta.phases} random phases per design, ${meta.sample_count.toLocaleString('en-US')} points per factor in the main design, and ${meta.harmonics} harmonics. The lower-resolution check uses ${meta.check_count.toLocaleString('en-US')} points per factor.`);
label(fast, 4, 'S1 measures the main effect. ST includes interactions involving the factor. The SD columns describe variability across random phases.');
table(fast, 6, ['Model','Predictor','S1 mean','ST mean','S1 phase SD','ST phase SD','S1 check mean','ST check mean'], data.fast);
fast.getRange('C7:H15').setNumberFormat('0.0000%');

label(fast, 17, 'Training-domain bounds and correlations', true);
table(fast, 18, ['Predictor', '5th percentile', '95th percentile'], data.input_domain);
fast.getRange('B19:C21').setNumberFormat('0.00000');
table(fast, 23, ['Training Spearman ρ', ...meta.features], meta.spearman.map((row,i) => [meta.features[i], ...row]));
fast.getRange('B24:D26').setNumberFormat('0.0000');
label(fast, 28, 'The independent-input design describes model response under this sampling distribution, including combinations that may be rare in the training data.');
label(fast, 30, 'Per-phase results', true);
table(fast, 31, ['Model','Predictor','Phase seed','S1','ST','S1 check','ST check'], data.phases);
fast.getRange(`D32:G${31+data.phases.length}`).setNumberFormat('0.0000%');

label(anova, 1, 'Balanced factorial ANOVA of model predictions', true);
label(anova, 2, `${meta.levels} equiprobable midpoint levels per predictor, independently crossed in ${meta.levels**meta.features.length} combinations. The grid-resolution check uses ${meta.check_levels} levels per predictor.`);
label(anova, 3, 'Sums of squares partition the predicted output variation into main effects and interactions. Variance shares sum to 100% within each model and grid.');
label(anova, 4, 'The grid uses fixed fitted predictions and one response per combination. The reported shares are descriptive measures of model sensitivity.');
table(anova, 6, ['Model','Effect','Order','df','Sum of squares','Variance share','Variance share check'], data.anova);
anova.getRange('E7:E27').setNumberFormat('0.000000');
anova.getRange('F7:G27').setNumberFormat('0.0000%');

label(anova, 29, 'Combined interaction effects', true);
const totals = meta.models.map(name => {
  const rows = data.anova.filter(row => row[0] === name && row[2] > 1);
  return [name, rows.reduce((sum,row) => sum+row[5],0), rows.reduce((sum,row) => sum+row[6],0)];
});
table(anova, 30, ['Model','Interaction share','Interaction share check'], totals);
anova.getRange('B31:C33').setNumberFormat('0.0000%');
label(anova, 35, 'Factor levels in the 13-level grid', true);
table(anova, 36, ['Predictor', ...Array.from({ length: meta.levels }, (_,i) => `Level ${i+1}`)], data.factor_levels);
anova.getRange('B37:N39').setNumberFormat('0.00000');

workbook.recalculate();
for (const [sheet, range] of [[fast,'A1:H21'],[anova,'A1:G34']]) {
  const preview = await workbook.render({sheetName: sheet.name, range, scale: .74, format: 'png'});
  await fs.writeFile(path.join(outputDir, `${sheet.name}_Preview.png`), new Uint8Array(await preview.arrayBuffer()));
}
await (await SpreadsheetFile.exportXlsx(workbook)).save(path.join(outputDir, 'sensitivity_tables.xlsx'));
