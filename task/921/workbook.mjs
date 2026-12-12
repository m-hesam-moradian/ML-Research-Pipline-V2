// Keep the previous command usable. The repository Python exporter owns Data.xlsx.
import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";
execFileSync(process.env.PYTHON || "python", [fileURLToPath(new URL("./MultiClassificationModelToExcel.py", import.meta.url))], {stdio:"inherit"});
