@echo off
cd /d "%~dp0"
python prepare.py || exit /b 1
python baseline.py HGBC || exit /b 1
python baseline.py RFC || exit /b 1
python baseline.py HGBC Shallow || exit /b 1
python baseline.py HGBC Compact || exit /b 1
python baseline.py HGBC Stumps || exit /b 1
python baseline.py HGBC WideLeaves || exit /b 1
python baseline.py HGBC Balanced || exit /b 1
python baseline.py RFC Shallow || exit /b 1
python baseline.py RFC Compact || exit /b 1
python baseline.py RFC Stumps || exit /b 1
python baseline.py RFC WideLeaves || exit /b 1
python baseline.py RFC Balanced || exit /b 1
python baseline.py HGBC NoStatus || exit /b 1
python baseline.py HGBC NoPID || exit /b 1
python baseline.py HGBC Neither || exit /b 1
python baseline.py HGBC Balanced_NoStatus || exit /b 1
python baseline.py HGBC Balanced_NoPID || exit /b 1
python baseline.py HGBC Balanced_Neither || exit /b 1
python baseline.py RFC NoStatus || exit /b 1
python baseline.py RFC NoPID || exit /b 1
python baseline.py RFC Neither || exit /b 1
python baseline.py RFC Balanced_NoStatus || exit /b 1
python baseline.py RFC Balanced_NoPID || exit /b 1
python baseline.py RFC Balanced_Neither || exit /b 1
python verify.py || exit /b 1
python summarize.py || exit /b 1
python MultiClassificationModelToExcel.py || exit /b 1
python report.py || exit /b 1
