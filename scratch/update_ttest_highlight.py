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
alpha = 0.05

for tag in ['RFE', 'Chi2']:
    df_pred = pd.read_excel(excel_path, sheet_name=f'predicts({tag})')
    # Test partition (last 2430 samples)
    split_idx = int(len(df_pred) * 0.8)
    df_test = df_pred.iloc[split_idx:].reset_index(drop=True)
    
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
    
    headers = ["Comparison", "t-statistic", "P-Value", "Result (alpha=0.05)"]
    for c_i, h in enumerate(headers, 1):
        ws_tt.cell(1, c_i, h)
        
    for r_i, r_data in df_ttest_res.iterrows():
        row_n = r_i + 2
        # Comparison (Col A) is kept normal (unhighlighted)
        ws_tt.cell(row_n, 1, r_data["Comparison"])
        
        # Changed values: t-statistic, P-Value, Result (Cols B, C, D) are highlighted in yellow!
        cell_t = ws_tt.cell(row_n, 2, r_data["t-statistic"])
        cell_t.fill = yellow_fill
        
        cell_p = ws_tt.cell(row_n, 3, r_data["P-Value"])
        cell_p.fill = yellow_fill
        
        cell_r = ws_tt.cell(row_n, 4, r_data["Result (alpha=0.05)"])
        cell_r.fill = yellow_fill

wb.save(excel_path)
print("Successfully updated Statistical_t-test sheets and highlighted changed values in yellow!")
