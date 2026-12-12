#!/bin/sh
set -eu
cd "$(dirname "$0")"
python prepare.py
python baseline.py HGBC
python baseline.py RFC
python baseline.py HGBC Shallow
python baseline.py HGBC Compact
python baseline.py HGBC Stumps
python baseline.py HGBC WideLeaves
python baseline.py HGBC Balanced
python baseline.py RFC Shallow
python baseline.py RFC Compact
python baseline.py RFC Stumps
python baseline.py RFC WideLeaves
python baseline.py RFC Balanced
python baseline.py HGBC NoStatus
python baseline.py HGBC NoPID
python baseline.py HGBC Neither
python baseline.py HGBC Balanced_NoStatus
python baseline.py HGBC Balanced_NoPID
python baseline.py HGBC Balanced_Neither
python baseline.py RFC NoStatus
python baseline.py RFC NoPID
python baseline.py RFC Neither
python baseline.py RFC Balanced_NoStatus
python baseline.py RFC Balanced_NoPID
python baseline.py RFC Balanced_Neither
python verify.py
python summarize.py
python MultiClassificationModelToExcel.py
python report.py
