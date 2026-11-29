# =========================================================================================================
# [CRITICAL WARNING & PERMANENT RULE - DO NOT REMOVE THIS COMMENT UNDER ANY CIRCUMSTANCES]
# 1. PURE SMOTE-ENN ONLY (NO UNREQUESTED OUTLIER DROPPING / NO STANDARDSCALER):
#    Apply standard library-default SMOTEENN(random_state=42) strictly on Train partition (data_after_vif).
#    Do NOT apply LocalOutlierFactor (LOF) or StandardScaler unless explicitly requested in the task.
# =========================================================================================================

import os
import pandas as pd
import numpy as np
from imblearn.combine import SMOTEENN
import win32com.client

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

def open_excel_file(filepath):
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        excel.Visible = True
        excel.Workbooks.Open(os.path.abspath(filepath))
        print("[*] Opened Excel file:", filepath)
    except Exception:
        pass

excel_path = r"task/Data.xlsx"
close_excel_file(excel_path)

xl = pd.ExcelFile(excel_path)
input_sheet = "data_after_vif" if "data_after_vif" in xl.sheet_names else ("Train_Data" if "Train_Data" in xl.sheet_names else "Encoded_Data")
df = pd.read_excel(excel_path, sheet_name=input_sheet)
target_column = df.columns[-1]
X = df.drop(columns=[target_column])
y = df[target_column]

print(f"Reading dataset for pure SMOTE-ENN from '{input_sheet}': shape={df.shape}")
print("Original Class Distribution:\n", y.value_counts().sort_index())

# Pure SMOTE-ENN (hybrid oversampling + undersampling, default parameters, zero scaling, zero LOF)
smote_enn = SMOTEENN(random_state=42)
X_res, y_res = smote_enn.fit_resample(X, y)

df_balanced = pd.DataFrame(X_res, columns=X.columns)
df_balanced[target_column] = y_res

# Shuffle dataset thoroughly after resampling
df_balanced = df_balanced.sample(frac=1.0, random_state=42).reset_index(drop=True)

print("\nFinal Balanced Dataset Shape:", df_balanced.shape)
print("Final Class Distribution:\n", df_balanced[target_column].value_counts().sort_index())

# Map class names from Encoding_Mapping if available
class_name_map = {}
if "Encoding_Mapping" in xl.sheet_names:
    df_map = pd.read_excel(xl, sheet_name="Encoding_Mapping")
    sub_map = df_map[df_map["Column"] == target_column]
    for _, row in sub_map.iterrows():
        class_name_map[int(row["Encoded Value"])] = str(row["Original Category"])

orig_dist = y.value_counts().sort_index()
final_dist = df_balanced[target_column].value_counts().sort_index()
all_classes = sorted(set(list(orig_dist.index) + list(final_dist.index)))

report_df = pd.DataFrame({
    "Encoded Class": all_classes,
    "Class Name": [class_name_map.get(int(c), str(c)) for c in all_classes],
    "Original Count (Train_Data)": [int(orig_dist.get(c, 0)) for c in all_classes],
    "Final Balanced Count": [int(final_dist.get(c, 0)) for c in all_classes],
})
report_df["Change"] = report_df["Final Balanced Count"] - report_df["Original Count (Train_Data)"]
report_df["Change (%)"] = ((report_df["Change"] / report_df["Original Count (Train_Data)"]) * 100.0).round(2)

summary_df = pd.DataFrame({
    "Metric": [
        "Method",
        "Input Sheet",
        "Original Train Samples",
        "Final Balanced Samples",
        "Number of Classes",
        "Shuffle Applied",
        "Random State"
    ],
    "Value": [
        "Pure SMOTE-ENN (Default, No LOF, No Scaling)",
        input_sheet,
        str(len(X)),
        str(len(df_balanced)),
        str(len(all_classes)),
        "Yes",
        "42"
    ]
})

# Save to Data.xlsx — one data sheet + one report sheet
with pd.ExcelWriter(excel_path, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
    df_balanced.to_excel(writer, sheet_name="SMOTE_Data", index=False)
    report_df.to_excel(writer, sheet_name="Balancing_Report", index=False, startrow=0)
    ws_rep = writer.sheets["Balancing_Report"]
    summary_start_row = len(report_df) + 3  # 1-based Excel row leaving 1 blank row
    for c_idx, col_name in enumerate(summary_df.columns, 1):
        ws_rep.cell(row=summary_start_row, column=c_idx, value=col_name)
    for r_offset, row_vals in enumerate(summary_df.itertuples(index=False), 1):
        for c_idx, val in enumerate(row_vals, 1):
            ws_rep.cell(row=summary_start_row + r_offset, column=c_idx, value=val)

print("\n[+] Pure SMOTE-ENN dataset saved to 'SMOTE_Data'. Summary saved to 'Balancing_Report' in Data.xlsx")
# open_excel_file(excel_path)