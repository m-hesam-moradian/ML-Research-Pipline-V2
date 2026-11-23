import os
import openpyxl
from openpyxl.styles import PatternFill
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

baseline_models = ['KNNC(RFE)', 'RFC(RFE)', 'KNNC(Chi2)', 'RFC(Chi2)']

print("Applying yellow highlight to all updated cells in the metrics tables of baseline models...")

for sheet_name in baseline_models:
    ws = wb[sheet_name]
    count = 0
    # Rows 3 to 8: All, Train, Test, Class 0, Class 1, Class 2
    # Cols 11 to 19: Accuracy, Precision, Recall, F1, MCC, Kappa, Class-Wise Error, Markedness, Brier Score
    for r in range(3, 9):
        for c in range(11, 20):
            # Only highlight if the cell has a value
            if ws.cell(r, c).value is not None:
                ws.cell(r, c).fill = yellow_fill
                count += 1
                
    print(f"[+] Highlighted {count} updated metric cells in {sheet_name}")

wb.save(excel_path)
print("[*] Successfully saved Data.xlsx with all updated metric cells highlighted!")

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
