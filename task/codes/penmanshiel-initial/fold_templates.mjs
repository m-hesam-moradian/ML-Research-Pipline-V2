import fs from "node:fs/promises";
import path from "node:path";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const root = process.argv[2];
const plan = JSON.parse(await fs.readFile(path.join(root, "folds.json"), "utf8"));
const table = (sheet, row, headers, rows) => {
  sheet.getRangeByIndexes(row - 1, 0, rows.length + 1, headers.length).values = [headers, ...rows];
  const heading = sheet.getRangeByIndexes(row - 1, 0, 1, headers.length);
  heading.format.font.bold = true;
  heading.format.horizontalAlignment = "center";
  heading.format.borders = { preset: "all", style: "thin", color: "#000000" };
  headers.forEach((name, i) => { sheet.getCell(0, i).format.columnWidth = Math.max(19, name.length + 4); });
};
const save = async (book, name) => {
  book.recalculate();
  await (await SpreadsheetFile.exportXlsx(book)).save(path.join(root, name));
};

const data = Workbook.create();
for (const spec of plan.sheets) table(data.worksheets.add(spec.name), 1, spec.columns, []);
await save(data, "fold_template.xlsx");

const reports = Workbook.create();
if (plan.train_sheet) {
  table(reports.worksheets.add("Train_Data"), 1, plan.train_sheet.columns, []);
  const sampling = reports.worksheets.add("Sampling_Report");
  const s = plan.sample;
  sampling.getRange("A1:A6").values = [
    ["Penmanshiel training sample"],
    [`Train_Data contains ${s.sample_rows} of ${s.pool_rows} original training rows.`],
    [`Sampled ${s.sample_times} of ${s.pool_times} timestamps without replacement using seed 42.`],
    ["Strata combine calendar month with mean wind speed bands across turbines at each timestamp."],
    ["All turbine records at selected timestamps are retained. The target is used only to audit the sample."],
    ["Full_Pool_Report records the earlier full-training-pool run. The two outer evaluation sets keep their original assignments."],
  ];
  table(sampling, 8, ["Variable", "Pool mean", "Sample mean", "Pool SD", "Sample SD", "Mean shift / pool SD", "KS distance",
    "Pool P10", "Pool P50", "Pool P90", "Sample P10", "Sample P50", "Sample P90"], s.diagnostics);
  sampling.getRange("B9:M12").setNumberFormat("0.00000");
  table(sampling, 14, ["Group type", "Group", "Pool row share", "Sample row share"], s.coverage);
  sampling.getRange(`C15:D${14+s.coverage.length}`).setNumberFormat("0.00%");
  table(sampling, 16+s.coverage.length, ["Month", "Wind speed band", "Pool timestamps", "Sample timestamps"], s.strata);
}
const cv = reports.worksheets.add("SGB_KFold_Report");
cv.getRange("A1:A4").values = [
  ["Five forward folds within Train_Data"],
  ["Each scoring block follows its training window, with a 10-minute boundary exclusion."],
  ["Lower-capacity gradient boosting uses 20 depth-1 trees, learning rate 0.1, and seed 42."],
  ["Default gradient boosting uses 100 depth-3 trees, learning rate 0.1, and seed 42."],
];
table(cv, 6, ["Fold", "Train rows", "Scored rows", "Train ends", "Scoring starts", "Scoring ends",
  "Lower capacity R²", "Lower capacity RMSE", "Lower capacity MAE", "Default R²", "Default RMSE", "Default MAE"], plan.scores);
cv.getRange("G7:L11").setNumberFormat("0.00000");
table(cv, 13, ["Configuration", "Mean R²", "Sample SD R²", "Mean RMSE", "Mean MAE"],
  Object.entries(plan.models).map(([name,s]) => [name, s.mean.r2, s.r2_sample_sd, s.mean.rmse, s.mean.mae]));
cv.getRange("B14:E15").setNumberFormat("0.00000");
cv.getRange("A17").values = [["The fold workbook labels later, within-training scoring blocks Test. Validation_Data and Test_Data are reserved outer sets."]];

const vif = reports.worksheets.add("VIF_Report");
vif.getRange("A1:A3").values = [
  ["Variance inflation factors by training fold"],
  ["VIF is 1 divided by (1 minus R²) from regressing each predictor on the other two predictors with an intercept."],
  ["Each calculation uses only that fold’s training rows. All three predictors are retained."],
];
table(vif, 5, ["Fold", "Train rows", "Predictor", "VIF", "Decision"], plan.vif);
vif.getRange("D6:D20").setNumberFormat("0.00000");
await save(reports, "report_template.xlsx");
for (const name of ["SGB_KFold_Report", "VIF_Report"]) {
  const preview = await reports.render({sheetName:name, range:name === "VIF_Report" ? "A1:E20" : "A1:L17",scale:1,format:"png"});
  await fs.writeFile(path.join(root, `${name}.png`), new Uint8Array(await preview.arrayBuffer()));
}
