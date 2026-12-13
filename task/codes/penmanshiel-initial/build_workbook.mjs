import fs from "node:fs/promises";
import path from "node:path";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const [root, part] = process.argv.slice(2);
const book = Workbook.create();

if (part) {
  const rows = JSON.parse(await fs.readFile(path.join(root, "chunks", `${part}.json`), "utf8"));
  const sheet = book.worksheets.add("Rows");
  for (let first = 0; first < rows.length; first += 2000) {
    const batch = rows.slice(first, first + 2000);
    sheet.getRangeByIndexes(first, 0, batch.length, rows[0].length).values = batch;
  }
  const file = await SpreadsheetFile.exportXlsx(book);
  await file.save(path.join(root, "parts", `${part}.xlsx`));
  console.log(`Exported ${part} with ${rows.length} rows`);
} else {
  const plan = JSON.parse(await fs.readFile(path.join(root, "plan.json"), "utf8"));
  const results = JSON.parse(await fs.readFile(path.join(root, "cv_results.json"), "utf8"));
  const headerStyle = (range) => {
    range.format.font.bold = true;
    range.format.horizontalAlignment = "center";
    range.format.borders = { preset: "all", style: "thin", color: "#000000" };
  };
  for (const spec of plan.sheets) {
    const sheet = book.worksheets.add(spec.name);
    const header = sheet.getRangeByIndexes(0, 0, 1, spec.columns.length);
    header.values = [spec.columns];
    headerStyle(header);
    spec.columns.forEach((name, index) => {
      sheet.getCell(0, index).format.columnWidth = Math.max(16, name.length + 4);
    });
  }

  const summary = book.worksheets.add("Split_Report");
  const widths = [30, 18, 19, 24, 24, 24, 18, 18, 18, 18, 20];
  widths.forEach((width, index) => { summary.getCell(0, index).format.columnWidth = width; });
  const line = (row, value) => { summary.getCell(row - 1, 0).values = [[value]]; };
  const section = (row, text) => {
    line(row, text);
    summary.getCell(row - 1, 0).format.font.bold = true;
  };
  const table = (row, headers, rows) => {
    const n = headers.length;
    summary.getRangeByIndexes(row - 1, 0, rows.length + 1, n).values = [headers, ...rows];
    headerStyle(summary.getRangeByIndexes(row - 1, 0, 1, n));
  };

  section(1, "Penmanshiel data and initial split");
  line(2, `${plan.source_name} has ${plan.rows.toLocaleString("en-US")} rows across ${plan.turbines} turbines.`);
  line(3, "The target is power_pu. The predictors are wind_speed, wind_speed_std, and ambient_temp.");
  line(4, "Encoded_Data contains numeric model columns. Data retains the original CSV columns in source row order.");
  line(5, "Raw power, rotor speed, regime, and identifiers are excluded from modeling.");
  line(6, "All turbines at a timestamp stay together. The outer split is chronological and approximately 80/10/10.");

  table(8, ["Partition", "Rows", "Share", "First timestamp", "Last timestamp"],
    Object.entries(plan.partitions).map(([name, p]) => [name, p.rows, p.rows / plan.rows, p.first, p.last]));
  summary.getRange("C9:C11").setNumberFormat("0.00%");

  section(13, "SGB on five forward folds in the original training pool");
  line(14, "Each training window precedes its scoring window and excludes timestamps within 10 minutes of that window.");
  line(15, "Validation_Data and Test_Data are reserved for later scoring. The inputs describe weather in the same interval.");
  table(17, ["Fold", "Train rows", "Scored rows", "Train ends", "Scoring starts", "Scoring ends", "R²"],
    plan.folds.map((f, index) => [f.fold, f.train_rows, f.test_rows, f.train_last, f.test_first, f.test_last, results.fold_r2[index]]));
  summary.getRange("G18:G22").setNumberFormat("0.00000");
  summary.getRange("A24:B24").values = [["Mean R²", results.mean_r2]];
  summary.getRange("A24:B24").format.font.bold = true;
  summary.getRange("B24").setNumberFormat("0.00000");
  book.recalculate();
  const audit = await book.inspect({
    kind: "table", range: "Split_Report!A17:G24",
    include: "values,formulas", tableMaxRows: 8, tableMaxCols: 7, maxChars: 2500,
  });
  console.log(audit.ndjson);
  const preview = await book.render({sheetName: "Split_Report", range: "A1:G24", scale: 1, format: "png"});
  await fs.writeFile(path.join(root, "split-preview.png"), new Uint8Array(await preview.arrayBuffer()));
  const file = await SpreadsheetFile.exportXlsx(book);
  await file.save(path.join(root, "template.xlsx"));
}
