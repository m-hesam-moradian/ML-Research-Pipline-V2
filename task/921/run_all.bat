@echo off
cd /d "%~dp0"
python prepare.py || exit /b 1
python baseline.py HGBC || exit /b 1
python baseline.py RFC || exit /b 1
python verify.py || exit /b 1
python summarize.py || exit /b 1
python MultiClassificationModelToExcel.py || exit /b 1
python report.py || exit /b 1
