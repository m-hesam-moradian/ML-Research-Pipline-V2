#!/bin/sh
set -eu
cd "$(dirname "$0")"
python prepare.py
python baseline.py HGBC
python baseline.py RFC
python verify.py
python summarize.py
python MultiClassificationModelToExcel.py
python report.py
