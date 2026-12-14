import fs from "node:fs/promises";
import path from "node:path";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const root = process.argv[2];
const { headers, sheets } = JSON.parse(
  await fs.readFile(path.join(root, "split_data.json"), "utf8")
);
const workbook = Workbook.create();

for (const [name, rows] of Object.entries(sheets)) {
  const sheet = workbook.worksheets.add(name);
  const header = sheet.getRangeByIndexes(0, 0, 1, headers.length);
  header.values = [headers];
  header.format.font.bold = true;
  header.format.horizontalAlignment = "center";
  header.format.borders = { preset: "all", style: "thin", color: "#000000" };
  const widths = [20, 24, 18, 19, 20, 24, 25, 19, 12];
  widths.forEach((width, index) => {
    sheet.getCell(0, index).format.columnWidth = width;
  });

  const blockSize = 2000;
  for (let start = 0; start < rows.length; start += blockSize) {
    const block = rows.slice(start, start + blockSize);
    sheet.getRangeByIndexes(start + 1, 0, block.length, headers.length).values = block;
  }
  console.log(`${name} contains ${rows.length} data rows`);
}

workbook.recalculate();
const check = await workbook.inspect({
  kind: "table",
  range: "Train_Data!A1:I3",
  include: "values,formulas",
  tableMaxRows: 3,
  tableMaxCols: 9,
  maxChars: 1000,
});
console.log(check.ndjson);
const previews = await workbook.render({
  sheetName: "Train_Data", range: "A1:I5", scale: 1, format: "png"
});
await fs.writeFile(path.join(root, "preview.png"), new Uint8Array(await previews.arrayBuffer()));
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(path.join(root, "split-sheets.xlsx"));
