import os
import openpyxl
from openpyxl.styles import PatternFill

def close_excel_file(filepath):
    try:
        import win32com.client
        excel = win32com.client.GetActiveObject("Excel.Application")
        for wb in excel.Workbooks:
            if os.path.abspath(wb.FullName) == os.path.abspath(filepath):
                wb.Save()
                wb.Close(SaveChanges=False)
                print("Saved and Closed Excel file:", filepath)
                break
    except Exception:
        pass

excel_path = r'task/BMM-EI. No.219/Data.xlsx'
close_excel_file(excel_path)

wb = openpyxl.load_workbook(excel_path)
yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

# 1. Highlight chi2_report (Top 10 Selected Features & Description note)
print("Highlighting chi2_report...")
ws_chi = wb['chi2_report']
for r in range(2, 12): # Top 10 rows
    for c in range(1, 5): # Cols A to D
        ws_chi.cell(r, c).fill = yellow_fill

# Description in F1 & F2
ws_chi.cell(1, 6).fill = yellow_fill
ws_chi.cell(2, 6).fill = yellow_fill

# 2. Highlight RFE_Report (Top 10 Kept Features)
print("Highlighting RFE_Report...")
ws_rfe = wb['RFE_Report']
for r in range(2, 12): # Top 10 rows
    for c in range(1, 8): # Cols A to G
        ws_rfe.cell(r, c).fill = yellow_fill

wb.save(excel_path)
print("Successfully applied yellow highlights strictly to feature selection sheets (chi2_report and RFE_Report)!")
