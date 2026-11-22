import os
import openpyxl
from openpyxl.styles import PatternFill
import pandas as pd
import numpy as np
from scipy.stats import ttest_rel
from itertools import combinations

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

# =========================================================================
# 1. Highlight chi2_report (Top 10 Selected Features & Description note)
# =========================================================================
print("Highlighting chi2_report...")
ws_chi = wb['chi2_report']
for r in range(2, 12): # Top 10 rows
    for c in range(1, 5): # Cols A to D
        ws_chi.cell(r, c).fill = yellow_fill

# Description in F1 & F2
ws_chi.cell(1, 6).fill = yellow_fill
ws_chi.cell(2, 6).fill = yellow_fill

# =========================================================================
# 2. Highlight RFE_Report (Top 10 Kept Features)
# =========================================================================
print("Highlighting RFE_Report...")
ws_rfe = wb['RFE_Report']
for r in range(2, 12): # Top 10 rows
    for c in range(1, 8): # Cols A to G
        ws_rfe.cell(r, c).fill = yellow_fill

# =========================================================================
# 3. Update & Highlight Statistical_t-test(RFE) and Statistical_t-test(Chi2)
# =========================================================================
alpha = 0.05

for tag in ['RFE', 'Chi2']:
    print(f"Updating and highlighting Statistical_t-test({tag})...")
    df_pred = pd.read_excel(excel_path, sheet_name=f'predicts({tag})')
    # Test partition (last 2430 samples)
    df_test = df_pred.iloc[int(len(df_pred) * 0.8):].reset_index(drop=True)
    
    cols = df_test.columns.tolist()
    models_dict = {}
    for i in range(0, len(cols), 2):
        m_name = cols[i]
        y_r = df_test.iloc[:, i].values.astype(int)
        y_p = df_test.iloc[:, i+1].values.astype(int)
        error = (y_r != y_p).astype(float)
        models_dict[m_name] = error
        
    t_test_rows = []
    for m_a, m_b in combinations(models_dict.keys(), 2):
        e_a = models_dict[m_a]
        e_b = models_dict[m_b]
        t_stat, p_val = ttest_rel(e_a, e_b)
        
        # Formatting
        sig_str = "Significant" if p_val < alpha else "Not Significant"
        p_val_str = f"{p_val:.6e}" if p_val < 0.001 else f"{p_val:.6f}"
        
        t_test_rows.append({
            "Comparison": f"{m_a} vs {m_b}",
            "t-statistic": round(float(t_stat), 6),
            "P-Value": p_val_str,
            "Result (alpha=0.05)": sig_str
        })
        
    df_ttest_res = pd.DataFrame(t_test_rows)
    
    out_sheet = f"Statistical_t-test({tag})"
    ws_tt = wb[out_sheet]
    # Clear sheet
    for row in ws_tt.iter_rows():
        for cell in row:
            cell.value = None
            cell.fill = openpyxl.styles.fills.PatternFill(fill_type=None)
            
    headers = ["Comparison", "t-statistic", "P-Value", "Result (alpha=0.05)"]
    for c_i, h in enumerate(headers, 1):
        ws_tt.cell(1, c_i, h)
        
    for r_i, r_data in df_ttest_res.iterrows():
        row_n = r_i + 2
        for c_i, col_name in enumerate(headers, 1):
            cell = ws_tt.cell(row_n, c_i, r_data[col_name])
            cell.fill = yellow_fill # Highlight in yellow!

# Save workbook
wb.save(excel_path)
print("Successfully applied yellow highlights to chi2_report, RFE_Report, and updated t-test sheets!")
