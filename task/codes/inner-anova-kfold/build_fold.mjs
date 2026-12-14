import fs from "node:fs/promises";
import path from "node:path";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const [root, foldArg, cohort] = process.argv.slice(2);
const foldNumber = Number(foldArg);
const manifest = JSON.parse(await fs.readFile(path.join(root, "manifest.json"), "utf8"));
const values = JSON.parse(await fs.readFile(path.join(root, "source_values.json"), "utf8"));
const fold = manifest.folds.find((item) => item.number === foldNumber);
const workbook = Workbook.create();
const blockSize = 2000;

const counts = cohort === "reduced" ? [3, 5] : [8];
for (const k of counts) {
  const positions = [...fold.column_positions[String(k)], manifest.headers.length - 1];
  const labels = positions.map((index) => manifest.headers[index]);
  for (const kind of ["Train", "Test"]) {
    const rows = fold[kind.toLowerCase()];
    const name = `K${k}_Fold${foldNumber}_${kind}`;
    const sheet = workbook.worksheets.add(name);
    const heading = sheet.getRangeByIndexes(0, 0, 1, positions.length);
    heading.values = [labels];
    heading.format.font.bold = true;
    heading.format.horizontalAlignment = "center";
    heading.format.borders = { preset: "all", style: "thin", color: "#000000" };
    labels.forEach((label, index) => {
      sheet.getCell(0, index).format.columnWidth = Math.max(12, label.length + 4);
    });
    for (let start = 0; start < rows.length; start += blockSize) {
      const block = rows.slice(start, start + blockSize)
        .map((row) => positions.map((index) => values[row][index]));
      sheet.getRangeByIndexes(start + 1, 0, block.length, positions.length).values = block;
    }
    console.log(`${name} | ${rows.length} rows | ${k} predictors`);
  }
}

workbook.recalculate();
if (foldNumber === 1) {
  for (const k of counts) {
    const sheetName = `K${k}_Fold1_Train`;
    const lastColumn = String.fromCharCode(65 + k);
    const inspect = await workbook.inspect({
      kind: "table",
      range: `${sheetName}!A1:${lastColumn}3`,
      include: "values,formulas",
      tableMaxRows: 3,
      tableMaxCols: k + 1,
    });
    console.log(inspect.ndjson);
    const preview = await workbook.render({
      sheetName, range: `A1:${lastColumn}5`, scale: 1, format: "png",
    });
    await fs.writeFile(
      path.join(root, `preview-k${k}.png`), new Uint8Array(await preview.arrayBuffer())
    );
  }
}

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(path.join(root, `fold-${foldNumber}-${cohort}.xlsx`));
