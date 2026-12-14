import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const [root, mode] = process.argv.slice(2);
const preview = async (workbook, sheetName, range, filename) => {
  const blob = await workbook.render({ sheetName, range, scale: 1, format: "png" });
  await fs.writeFile(path.join(root, filename), new Uint8Array(await blob.arrayBuffer()));
};

if (mode === "template") {
  const input = await FileBlob.load(path.join(root, "template_preview.xlsx"));
  const workbook = await SpreadsheetFile.importXlsx(input);
  await preview(workbook, "Model_Benchmark", "A1:F9", "template.png");
  process.exit(0);
}

const workbook = Workbook.create();
const name = "SGB_KFold_Report";
const sheet = workbook.worksheets.add(name);
const blocks = JSON.parse(await fs.readFile(path.join(root, "report.json"), "utf8"));
const widths = [22, 19, 18, 19, 20, 20, 17];
widths.forEach((width, col) => {
  sheet.getRangeByIndexes(0, col, 1, 1).format.columnWidth = width;
});

let row = 0;
for (const [title, records] of blocks) {
  const titleCell = sheet.getCell(row++, 0);
  titleCell.values = [[title]];
  titleCell.format.font.bold = true;

  const ncols = records[0].length;
  const range = sheet.getRangeByIndexes(row, 0, records.length, ncols);
  range.values = records;
  if (ncols > 1) {
    const heading = sheet.getRangeByIndexes(row, 0, 1, ncols);
    heading.format.font.bold = true;
    heading.format.horizontalAlignment = "center";
    heading.format.borders = { preset: "all", style: "thin", color: "#000000" };
    for (let i = 1; i < records.length; i++) {
      for (let j = 0; j < ncols; j++) {
        const value = records[i][j];
        const header = records[0][j];
        if (typeof value === "number" && !Number.isInteger(value) && !header.startsWith("Nominal")) {
          sheet.getCell(row + i, j).setNumberFormat("0.000000");
        }
      }
    }
  }
  row += records.length + 2;
}

workbook.recalculate();
const result = await workbook.inspect({
  kind: "table",
  range: "SGB_KFold_Report!A10:G18",
  include: "values,formulas",
  tableMaxRows: 6,
  tableMaxCols: 8,
  maxChars: 2600,
});
console.log(result.ndjson);
const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!",
  options: { useRegex: true, maxResults: 5 },
  summary: "New report formula error scan",
});
console.log(errors.ndjson);
await preview(workbook, name, "A1:G34", "report.png");
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(path.join(root, "report_sheet.xlsx"));
