import os
import openpyxl
import pandas as pd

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

df = pd.read_excel(excel_path, sheet_name='RFE_Report')

# Check if there is an empty column
cols_to_keep = [c for c in df.columns if not str(c).startswith('Unnamed:')]
df_clean = df[cols_to_keep].copy()

# Load workbook with openpyxl
wb = openpyxl.load_workbook(excel_path)
ws = wb['RFE_Report']

# Clear the sheet
for row in ws.iter_rows():
    for cell in row:
        cell.value = None

# Write clean columns
headers = list(df_clean.columns)
for c_idx, h in enumerate(headers, 1):
    ws.cell(1, c_idx, h)

for r_idx, row in df_clean.iterrows():
    row_num = r_idx + 2
    for c_idx, val in enumerate(row, 1):
        ws.cell(row_num, c_idx, val)

wb.save(excel_path)
print("Successfully cleaned RFE_Report sheet in Data.xlsx!")
