@echo off
cd /d "%~dp0"
echo === Running Step 4 Hybrid Optimization (Project 1069) ===
python optimize_1069.py --run MLR_MAOA && python export_step04_excel.py --run MLR_MAOA
python optimize_1069.py --run MLR_SDOA && python export_step04_excel.py --run MLR_SDOA
python optimize_1069.py --run ADAC_MAOA && python export_step04_excel.py --run ADAC_MAOA
python optimize_1069.py --run ADAC_SDOA && python export_step04_excel.py --run ADAC_SDOA
echo === All 4 runs finished and exported to Data.xlsx ===
pause
