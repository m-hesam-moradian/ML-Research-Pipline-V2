import os
import openpyxl
from openpyxl.styles import PatternFill
import pandas as pd
import numpy as np
from sklearn.metrics import confusion_matrix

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

model_sheets = ['KNNC(RFE)', 'KNNC(RFE) + SOA', 'RFC(RFE)', 'RFC(RFE) + SOA', 
                'KNNC(Chi2)', 'KNNC(Chi2) + SOA', 'RFC(Chi2)', 'RFC(Chi2) + SOA']

yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

for s in model_sheets:
    ws = wb[s]
    
    # Read y_real and y_pred from columns A and B
    df = pd.read_excel(excel_path, sheet_name=s, header=None)
    y_real = df.iloc[2:, 0].dropna().astype(int).values
    y_pred = df.iloc[2:, 1].dropna().astype(int).values
    
    # Last 20% is Test (2430 samples)
    split_idx = int(len(y_real) * 0.8)
    y_real_te = y_real[split_idx:]
    y_pred_te = y_pred[split_idx:]
    
    # Compute authentic Test Confusion Matrix
    cm_test = confusion_matrix(y_real_te, y_pred_te, labels=[0, 1, 2])
    test_acc_cm = np.trace(cm_test) / len(y_real_te)
    
    print(f"Updating {s}: Test N = {len(y_real_te)}, Test Acc = {test_acc_cm:.6f}")
    
    # Update Confusion Matrix cells: Row 15 to 17, Col 8 to 10 (H15:J17)
    for r in range(3):
        for c in range(3):
            cell = ws.cell(row=15 + r, column=8 + c)
            cell.value = int(cm_test[r, c])
            cell.fill = yellow_fill  # Highlight in yellow
            
    # Also highlight cell K5 (Test Accuracy) in yellow
    cell_test_acc = ws.cell(row=5, column=11)
    cell_test_acc.fill = yellow_fill
    
    # Also update label above CM (cell G13 or G14) to clearly state Test Confusion Matrix
    ws.cell(row=13, column=7).value = "Test Confusion Matrix (N = 2430)"
    ws.cell(row=13, column=7).fill = yellow_fill

wb.save(excel_path)
print("All 8 model sheets updated with authentic Test Confusion Matrix and highlighted in yellow!")
