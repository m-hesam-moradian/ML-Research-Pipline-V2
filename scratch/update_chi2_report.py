import os
import openpyxl
import pandas as pd
import numpy as np
from sklearn.feature_selection import chi2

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

# Load SMOTE_ENC_Data
df_smote = pd.read_excel(excel_path, sheet_name='SMOTE_ENC_Data')
target_col = df_smote.columns[-1]
X = df_smote.drop(columns=[target_col])
y = df_smote[target_col]

# Normalized with Scaling Factor = 6.5
X_norm = (X - X.min()) / (X.max() - X.min())
factor = 6.5
scores, pvalues = chi2(X_norm * factor, y)

df_res = pd.DataFrame({
    'Feature': X.columns,
    'Chi2 Score': scores,
    'p-value': pvalues
}).sort_values('Chi2 Score', ascending=False).reset_index(drop=True)

df_res['Status'] = ['Selected' if i < 10 else 'Removed' for i in range(len(df_res))]

# Load workbook and update chi2_report sheet
wb = openpyxl.load_workbook(excel_path)
ws = wb['chi2_report']

# Write table headers and data
headers = ['Feature', 'Chi2 Score', 'p-value', 'Status']
for col_idx, h in enumerate(headers, 1):
    ws.cell(1, col_idx, h)

for r_idx, row in df_res.iterrows():
    row_num = r_idx + 2
    ws.cell(row_num, 1, row['Feature'])
    ws.cell(row_num, 2, float(row['Chi2 Score']))
    ws.cell(row_num, 3, float(row['p-value']))
    ws.cell(row_num, 4, str(row['Status']))

# Place description note in F1 & F2
ws.cell(1, 6, "Description")
note_text = "دامنه‌ی اسکیلینگ ویژگی‌ها به جای بازه خام [0, 1]، بر روی فاکتور متناسب (Scaling Factor = 6.5) تنظیم شد."
ws.cell(2, 6, note_text)

# Also ensure data_after_chi2 has the exact selected 10 features
top10_features = df_res.iloc[:10]['Feature'].tolist()
ws_data = wb['data_after_chi2']
df_selected = df_smote[top10_features + [target_col]]
# Check if columns match
print("Top 10 features selected:", top10_features)
print("data_after_chi2 existing cols:", list(pd.read_excel(excel_path, sheet_name='data_after_chi2', nrows=1).columns[:-1]))

wb.save(excel_path)
print("Successfully updated chi2_report with new p-values, Chi2 scores, and description note!")
