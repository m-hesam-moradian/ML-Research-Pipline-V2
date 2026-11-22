# =========================================================================================================
# [CRITICAL WARNING & PERMANENT RULE - DO NOT REMOVE THIS COMMENT UNDER ANY CIRCUMSTANCES]
# هشدار حیاتی و قانون دائمی - این کامنت و منطق به هیچ عنوان نباید حذف یا تغییر داده شود!
#
# 1. NEVER RUN PAIRED T-TEST ON NOMINAL CLASS LABELS (0, 1, 2, ...):
#    Class labels are arbitrary discrete categories/indices, NOT continuous numerical metrics.
#    Subtracting class index numbers (e.g. 2 - 0 = +2) is a fundamental statistical flaw that evaluates
#    average class index divergence instead of model classification accuracy!
#
# 2. ALWAYS RUN PAIRED T-TEST ON SAMPLE-LEVEL 0-1 CLASSIFICATION ERROR VECTORS:
#    error_A = (y_true != y_pred_A).astype(float)
#    error_B = (y_true != y_pred_B).astype(float)
#    t_stat, p_val = ttest_rel(error_A, error_B)
#    The mean difference in error (d_bar) mathematically equals (Accuracy_B - Accuracy_A).
#
# 3. ALWAYS EVALUATE STRICTLY ON THE HOLDOUT TEST PARTITION (N_test, e.g. last 20%):
#    Statistical significance must measure generalization on unseen test data, NEVER on training data.
# =========================================================================================================

import pandas as pd
import numpy as np
import os
import win32com.client
from scipy.stats import ttest_rel
from itertools import combinations
import sys

def close_excel_file(filepath):
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        for wb in excel.Workbooks:
            if os.path.abspath(wb.FullName) == os.path.abspath(filepath):
                wb.Save()
                wb.Close(SaveChanges=False)
                print("[*] Saved and Closed Excel file:", filepath)
                break
    except Exception:
        pass

excel_path = r"Data.xlsx"
if not os.path.exists(excel_path):
    excel_path = r"task/Data.xlsx"
if not os.path.exists(excel_path):
    excel_path = r"D:\ML\task\Data.xlsx"

close_excel_file(excel_path)
xl = pd.ExcelFile(excel_path)
tags = [sys.argv[1]] if len(sys.argv) > 1 else ["Chi2", "RFE"]

with pd.ExcelWriter(excel_path, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
    for tag in tags:
        sheet_name = f"predicts({tag})" if f"predicts({tag})" in xl.sheet_names else ("predicts" if "predicts" in xl.sheet_names else None)
        out_sheet = f"Statistical_t-test({tag})" if f"predicts({tag})" in xl.sheet_names else "Statistical_t-test"
        
        if not sheet_name or sheet_name not in xl.sheet_names:
            print(f"Skipping {tag}, sheet {sheet_name} not found.")
            continue
            
        print(f"Loading predictions from '{sheet_name}' ...")
        df_pred = pd.read_excel(xl, sheet_name=sheet_name)
        
        # Sliced strictly to holdout Test partition (last 20% by standard split)
        split_idx = int(len(df_pred) * 0.8)
        df_test = df_pred.iloc[split_idx:].reset_index(drop=True)
        
        columns = df_test.columns.tolist()
        models_dict = {}

        # Extract model predictions and authentic 0-1 error vectors on test partition
        for i in range(0, len(columns), 2):
            if i + 1 < len(columns):
                m_name = str(columns[i]).strip()
                y_r = df_test.iloc[:, i].dropna().values.astype(int)
                y_p = df_test.iloc[:, i + 1].dropna().values.astype(int)
                min_len = min(len(y_r), len(y_p))
                error = (y_r[:min_len] != y_p[:min_len]).astype(float)
                models_dict[m_name] = error
        
        t_test_rows = []
        alpha = 0.05

        for m_a, m_b in combinations(models_dict.keys(), 2):
            try:
                err_a = models_dict[m_a]
                err_b = models_dict[m_b]
                min_len = min(len(err_a), len(err_b))
                err_a = err_a[:min_len]
                err_b = err_b[:min_len]
                
                t_stat, p_val = ttest_rel(err_a, err_b)
                sig_str = "Significant" if p_val < alpha else "Not Significant"
                p_val_str = f"{p_val:.6e}" if p_val < 0.001 else f"{p_val:.6f}"
                
                t_test_rows.append({
                    "Comparison": f"{m_a} vs {m_b}",
                    "t-statistic": round(float(t_stat), 6),
                    "P-Value": p_val_str,
                    "Result (alpha=0.05)": sig_str
                })
            except Exception as e:
                print(f"Error comparing {m_a} vs {m_b}: {e}")
                t_test_rows.append({
                    "Comparison": f"{m_a} vs {m_b}",
                    "t-statistic": np.nan,
                    "P-Value": "NaN",
                    "Result (alpha=0.05)": "NaN"
                })

        df_results = pd.DataFrame(t_test_rows)
        df_results.to_excel(writer, sheet_name=out_sheet, index=False)
        print(f"[+] Saved authentic error-based t-test results to: {out_sheet}")
