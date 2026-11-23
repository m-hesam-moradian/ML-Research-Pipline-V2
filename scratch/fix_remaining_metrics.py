import sys
import os
sys.path.insert(0, r'F:\ML - V2')

import openpyxl
from openpyxl.styles import PatternFill
import pandas as pd
import numpy as np
from MultiClassificationModelToExcel import build_unified_reports
import zipfile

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

yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

wb = openpyxl.load_workbook(excel_path)

baseline_models = [
    ('RFE', 'KNNC(RFE)'),
    ('RFE', 'RFC(RFE)'),
    ('Chi2', 'KNNC(Chi2)'),
    ('Chi2', 'RFC(Chi2)')
]

for tag, sheet_name in baseline_models:
    ws = wb[sheet_name]
    df_pred = pd.read_excel(excel_path, sheet_name=f'predicts({tag})')
    y_real = df_pred[sheet_name].values.astype(int)
    y_pred = df_pred[f'{sheet_name}.1'].values.astype(int)
    
    df_prob = pd.read_excel(excel_path, sheet_name=f'Probs({tag})')
    p_cols = [f'{sheet_name}_prob_0', f'{sheet_name}_prob_1', f'{sheet_name}_prob_2']
    probs = df_prob[p_cols].values
    
    df_combined, roc_df, cm_df = build_unified_reports(y_real, y_pred, probs)
    
    print(f"\n=== Updating {sheet_name} ===")
    
    for row_idx in range(6):
        r_excel = 3 + row_idx
        row_data = df_combined.iloc[row_idx]
        
        # Col 10: Set name
        ws.cell(r_excel, 10).value = str(row_data['Set'])
        # Col 11: Accuracy
        ws.cell(r_excel, 11).value = float(row_data['Accuracy'])
        # Col 12: Precision
        ws.cell(r_excel, 12).value = float(row_data['Precision'])
        # Col 13: Recall
        ws.cell(r_excel, 13).value = float(row_data['Recall'])
        # Col 14: F1
        ws.cell(r_excel, 14).value = float(row_data['F1'])
        
        # Col 15: MCC
        if row_idx < 3: # All, Train, Test
            ws.cell(r_excel, 15).value = float(row_data['MCC'])
        else:
            ws.cell(r_excel, 15).value = None
            
        # Col 16: Kappa
        ws.cell(r_excel, 16).value = float(row_data['Kappa'])
        # Col 17: Class-Wise Error
        ws.cell(r_excel, 17).value = float(row_data['Class-Wise Error'])
        # Col 18: Markedness
        ws.cell(r_excel, 18).value = float(row_data['Markedness'])
        # Col 19: Brier Score
        ws.cell(r_excel, 19).value = float(row_data['Brier Score'])
        
    # Re-apply yellow highlight to Test Accuracy (Cell K5)
    ws.cell(5, 11).fill = yellow_fill
    
    # Test Confusion Matrix (cells H15:J17)
    for r_i in range(3):
        for c_i in range(3):
            cell = ws.cell(15 + r_i, 8 + c_i)
            cell.value = int(cm_df.iloc[r_i, c_i])
            cell.fill = yellow_fill
            
    print(f"[+] Successfully updated all columns (K to S) for {sheet_name}")

# Save workbook
wb.save(excel_path)
print(f"[*] Successfully saved updated Data.xlsx!")

# Update zip archive
zip_path = r'task/BMM-EI. No.219.zip'
folder_path = r'task/BMM-EI. No.219'
if os.path.exists(zip_path):
    os.remove(zip_path)
with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
    for root, dirs, files in os.walk(folder_path):
        for file in files:
            full_path = os.path.join(root, file)
            rel_path = os.path.relpath(full_path, folder_path)
            zipf.write(full_path, rel_path)
print(f"[*] Successfully updated {zip_path} ({os.path.getsize(zip_path)} bytes)")
