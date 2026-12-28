#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
for RUN in MLR_MAOA MLR_SDOA ADAC_MAOA ADAC_SDOA; do
  python3 optimize_1069.py --run "$RUN"
  python3 export_step04_excel.py --run "$RUN"
done
echo "=== All 4 runs finished and exported to Data.xlsx ==="
