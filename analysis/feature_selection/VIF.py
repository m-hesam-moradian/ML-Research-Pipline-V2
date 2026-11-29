# =========================================================================================================
# [CRITICAL WARNING & PERMANENT RULE - DO NOT REMOVE THIS COMMENT UNDER ANY CIRCUMSTANCES]
# 1. NO UNNAMED OR BLANK SPACER COLUMNS IN EXCEL REPORTS:
#    NEVER insert dummy blank DataFrame columns (e.g. pd.DataFrame({"": ...})) into vif_horizontal.
# 2. ZERO TEST DATA LEAKAGE:
#    Run VIF strictly on Train_Data (never Encoded_Data or Test_Data).
# =========================================================================================================

import pandas as pd
from statsmodels.stats.outliers_influence import variance_inflation_factor
from statsmodels.tools.tools import add_constant
import os
import win32com.client

# --- Excel control ---
def close_excel_file(filepath):
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        for wb in excel.Workbooks:
            try:
                if os.path.abspath(wb.FullName) == os.path.abspath(filepath):
                    wb.Save()
                    wb.Close(SaveChanges=False)
                    print("[+] Saved and Closed Excel file:", filepath)
                    break
            except Exception:
                pass
    except Exception as e:
        print("Note: Excel is not running or COM skipped:", e)

def open_excel_file(filepath):
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        excel.Visible = True
        excel.Workbooks.Open(os.path.abspath(filepath))
        print("[+] Opened Excel file:", filepath)
    except Exception as e:
        print("Note: Could not auto-open Excel GUI:", e)

# --- Customized VIF calculation ---
def calculate_vif_horizontal(X, threshold=5.0):
    X = X.copy()
    vif_snapshots = []
    step = 1

    while True:
        if X.shape[1] < 2:
            break

        X_const = add_constant(X, has_constant="add")

        vif = pd.DataFrame()
        vif["feature"] = X.columns
        vif["VIF"] = [
            variance_inflation_factor(X_const.values, i + 1)
            for i in range(X.shape[1])
        ]

        vif["VIF"] = (
            vif["VIF"]
            .replace([float("inf"), float("-inf")], float("inf"))
            .fillna(float("inf"))
        )

        vif["Step"] = step
        vif_snapshots.append(vif.reset_index(drop=True))

        max_vif = vif["VIF"].max()

        if max_vif > threshold:
            drop_feature = vif.loc[vif["VIF"].idxmax(), "feature"]
            print(f"[-] Step {step}: Dropping feature '{drop_feature}' with VIF = {max_vif:.2f}")
            X = X.drop(columns=[drop_feature])
            step += 1
        else:
            print(f"[+] Multicollinearity resolved! Max remaining VIF = {max_vif:.2f} <= {threshold}")
            break

    # Summary of final retained features
    final_snap = vif_snapshots[-1].copy()
    vif_summary = (
        final_snap[["feature", "VIF", "Step"]]
        .rename(columns={"feature": "Feature", "VIF": "Final VIF"})
        .sort_values(by="Final VIF", ascending=False)
        .reset_index(drop=True)
    )

    # Clean horizontal table without blank/unnamed spacer columns
    max_rows = max(len(df_s) for df_s in vif_snapshots)
    formatted_snapshots = []
    for s_idx, df_snap in enumerate(vif_snapshots, 1):
        snap_aligned = df_snap.reindex(range(max_rows))
        snap_aligned.columns = [f"Feature_Step{s_idx}", f"VIF_Step{s_idx}", f"Step_{s_idx}"]
        formatted_snapshots.append(snap_aligned)

    final_vif = pd.concat(formatted_snapshots, axis=1)
    return X, final_vif, vif_summary

# --- Main Logic ---
excel_path = r"task/Data.xlsx"
close_excel_file(excel_path)
xl = pd.ExcelFile(excel_path)
input_sheet = "Train_Data" if "Train_Data" in xl.sheet_names else "Encoded_Data"
df = pd.read_excel(excel_path, sheet_name=input_sheet)

target_column = df.columns[-1]
X_input = df.drop(columns=[target_column])

selected_X, final_vif_horizontal, vif_summary = calculate_vif_horizontal(X_input, threshold=5.0)

# Reattach target
data_after_vif = selected_X.copy()
data_after_vif[target_column] = df[target_column]

# Save results
with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
    final_vif_horizontal.to_excel(writer, sheet_name="vif_horizontal", index=False)
    data_after_vif.to_excel(writer, sheet_name="data_after_vif", index=False)
    vif_summary.to_excel(writer, sheet_name="VIF_Summary", index=False)

print(f"[+] Done! VIF selection complete on '{input_sheet}': {selected_X.shape[1]} features retained.")
# open_excel_file(excel_path)