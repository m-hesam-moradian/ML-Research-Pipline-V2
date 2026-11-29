import os
import pandas as pd
from sklearn.preprocessing import LabelEncoder
from sklearn.model_selection import train_test_split

def close_excel_file(filepath):
    try:
        import win32com.client
        excel = win32com.client.GetActiveObject("Excel.Application")
        for wb in excel.Workbooks:
            try:
                if os.path.abspath(wb.FullName) == os.path.abspath(filepath):
                    wb.Save()
                    wb.Close(SaveChanges=False)
                    print("Saved and Closed Excel file:", filepath)
                    break
            except Exception:
                pass
    except Exception as e:
        print("Note: Excel is not running or COM skipped:", e)

def open_excel_file(filepath):
    try:
        import win32com.client
        excel = win32com.client.GetActiveObject("Excel.Application")
        excel.Visible = True
        excel.Workbooks.Open(os.path.abspath(filepath))
        print("Opened Excel file:", filepath)
    except Exception as e:
        print("Note: Could not auto-open Excel GUI:", e)

# Load primary dataset
excel_path = r"task/Data.xlsx"
close_excel_file(excel_path)
xl = pd.ExcelFile(excel_path)
raw_sheet = "Data" if "Data" in xl.sheet_names else xl.sheet_names[0]
df = pd.read_excel(excel_path, sheet_name=raw_sheet)

# Encode categorical/string/boolean columns and record Encoding_Mapping
df_encoded = df.copy()
mapping_rows = []
total_samples = len(df)

for col in df_encoded.columns:
    if not pd.api.types.is_numeric_dtype(df_encoded[col]) or df_encoded[col].dtype == "bool":
        encoder = LabelEncoder()
        raw_vals = df_encoded[col].astype(str)
        df_encoded[col] = encoder.fit_transform(raw_vals)
        counts = raw_vals.value_counts()
        for enc_val, orig_cat in enumerate(encoder.classes_):
            cnt = int(counts.get(orig_cat, 0))
            mapping_rows.append({
                "Column": col,
                "Original Category": orig_cat,
                "Encoded Value": int(enc_val),
                "Sample Count": cnt,
                "Percentage (%)": round((cnt / total_samples) * 100.0, 2)
            })

mapping_df = pd.DataFrame(mapping_rows)

# Early 80/20 stratified holdout test separation (preventing downstream data leakage)
target_column = df_encoded.columns[-1]
X = df_encoded.drop(columns=[target_column])
y = df_encoded[target_column]

X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.2, random_state=42, stratify=y
)

train_df = pd.concat([X_train, y_train], axis=1).reset_index(drop=True)
test_df = pd.concat([X_test, y_test], axis=1).reset_index(drop=True)

# Save sheets to Data.xlsx
with pd.ExcelWriter(excel_path, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
    if "Data" not in writer.book.sheetnames:
        df.to_excel(writer, sheet_name="Data", index=False)
    df_encoded.to_excel(writer, sheet_name="Encoded_Data", index=False)
    mapping_df.to_excel(writer, sheet_name="Encoding_Mapping", index=False)
    train_df.to_excel(writer, sheet_name="Train_Data", index=False)
    test_df.to_excel(writer, sheet_name="Test_Data", index=False)

print(f"[+] Label Encoding & 80/20 Split complete. Train_Data={train_df.shape}, Test_Data={test_df.shape}")
# open_excel_file(excel_path)