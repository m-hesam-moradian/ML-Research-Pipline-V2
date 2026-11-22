import os
import openpyxl
from openpyxl.styles import PatternFill
import pandas as pd
import numpy as np
from typing import List, Dict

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

# --- 1. Functions from BS(V2).py ---
def brier_score_multiclass(y_true: np.ndarray, prob_matrix: np.ndarray, labels: List) -> float:
    p = np.asarray(prob_matrix, dtype=float)
    n, K = p.shape
    label_to_idx = {str(l): i for i, l in enumerate(labels)}
    y_idx = np.array([label_to_idx.get(str(v), None) for v in y_true])
    y_onehot = np.zeros_like(p)
    y_onehot[np.arange(n), y_idx] = 1.0
    diffsq = (p - y_onehot) ** 2
    return float(diffsq.sum(axis=1).mean())

def brier_decomposition_binary(y_true: np.ndarray, prob_pos: np.ndarray, n_bins: int = 10, strategy: str = "quantile") -> Dict[str, float]:
    y = np.asarray(y_true).astype(float)
    p = np.asarray(prob_pos).astype(float)
    N = len(y)
    if strategy == "quantile":
        try:
            bins = pd.qcut(p, q=n_bins, duplicates="drop")
        except Exception:
            bins = pd.cut(p, bins=n_bins)
    else:
        bins = pd.cut(p, bins=n_bins)
    df = pd.DataFrame({"y": y, "p": p, "bin": bins})
    o = df["y"].mean()
    reliability = 0.0
    resolution = 0.0
    for _, g in df.groupby("bin", observed=False):
        ng = len(g)
        if ng == 0:
            continue
        p_g = g["p"].mean()
        o_g = g["y"].mean()
        reliability += (ng / N) * ((o_g - p_g) ** 2)
        resolution += (ng / N) * ((o_g - o) ** 2)
    uncertainty = o * (1.0 - o)
    brier = reliability - resolution + uncertainty
    return {"brier": float(brier), "reliability": float(reliability), "resolution": float(resolution), "uncertainty": float(uncertainty)}

def brier_decomposition_multiclass(y_true: np.ndarray, prob_matrix: np.ndarray, labels: List[int], n_bins: int = 10, strategy: str = "quantile") -> Dict[str, Dict[str, float]]:
    res = {}
    for i, lab in enumerate(labels):
        p_k = prob_matrix[:, i]
        y_k = (np.array(y_true) == lab).astype(float)
        res[lab] = brier_decomposition_binary(y_k, p_k, n_bins=n_bins, strategy=strategy)
    return res

def build_brier_report(model_name: str, y_true: np.ndarray, prob_matrix: np.ndarray, labels: List[int]) -> pd.DataFrame:
    N = len(y_true)
    bs_multi = brier_score_multiclass(y_true, prob_matrix, labels)
    decomp = brier_decomposition_multiclass(y_true, prob_matrix, labels)
    
    records = []
    records.append({"Model": model_name, "No.": 1, "Metric": "N", "Value": str(N)})
    records.append({"Model": model_name, "No.": 2, "Metric": "Labels", "Value": ",".join(map(str, labels))})
    records.append({"Model": model_name, "No.": 3, "Metric": "Brier_multiclass", "Value": str(round(bs_multi, 6))})
    
    idx = 4
    for lab in labels:
        d = decomp[lab]
        records.append({"Model": model_name, "No.": idx, "Metric": f"Brier_decomp_{lab}_brier", "Value": str(round(d['brier'], 6))}); idx += 1
        records.append({"Model": model_name, "No.": idx, "Metric": f"Brier_decomp_{lab}_reliability", "Value": str(round(d['reliability'], 6))}); idx += 1
        records.append({"Model": model_name, "No.": idx, "Metric": f"Brier_decomp_{lab}_resolution", "Value": str(round(d['resolution'], 6))}); idx += 1
        records.append({"Model": model_name, "No.": idx, "Metric": f"Brier_decomp_{lab}_uncertainty", "Value": str(round(d['uncertainty'], 6))}); idx += 1
        
    return pd.DataFrame(records)

# --- 2. Normalized Entropy Function ---
def normalized_entropy(probs):
    n_classes = probs.shape[1]
    if n_classes <= 1:
        return np.zeros(len(probs))
    probs = np.clip(probs, 1e-12, 1.0)
    entropy = -np.sum(probs * np.log(probs), axis=1)
    return entropy / np.log(n_classes)

wb = openpyxl.load_workbook(excel_path)
yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

# Process both Scenarios: RFE and Chi2
for scen in ['RFE', 'Chi2']:
    df_prob = pd.read_excel(excel_path, sheet_name=f"Probs({scen})")
    
    # Slicing TEST partition (last 2430 samples, 20%)
    split_idx = int(len(df_prob) * 0.8)
    df_prob_test = df_prob.iloc[split_idx:].reset_index(drop=True)
    
    models = [f"KNNC({scen})", f"KNNC({scen}) + SOA", f"RFC({scen})", f"RFC({scen}) + SOA"]
    labels = [0, 1, 2]
    
    # --- Brier Score on Test ---
    brier_reports = []
    entropy_summary = []
    
    for m in models:
        y_true_m = df_prob_test[f"{m}_y_real"].values.astype(int)
        y_pred_m = df_prob_test[f"{m}_y_pred"].values.astype(int)
        prob_cols = [f"{m}_prob_0", f"{m}_prob_1", f"{m}_prob_2"]
        probs_m = df_prob_test[prob_cols].values.astype(float)
        
        # Brier
        rep = build_brier_report(m, y_true_m, probs_m, labels)
        brier_reports.append(rep)
        
        # Entropy
        ent_m = normalized_entropy(probs_m)
        entropy_summary.append({
            "Model": m,
            "Mean_Entropy_Uncertainty": round(float(np.mean(ent_m)), 6),
            "Std_Entropy_Uncertainty": round(float(np.std(ent_m)), 6)
        })
        
    df_brier_final = pd.concat(brier_reports, ignore_index=True)
    df_ent_sum_final = pd.DataFrame(entropy_summary)
    
    # --- Write to Excel Brier_Decomposition sheet ---
    brier_sheet_name = f"Brier_Decomposition({scen})"
    ws_brier = wb[brier_sheet_name]
    # Clear existing
    for row in ws_brier.iter_rows():
        for cell in row:
            cell.value = None
            cell.fill = openpyxl.styles.fills.PatternFill(fill_type=None)
            
    brier_headers = ["Model", "No.", "Metric", "Value"]
    for c_i, h in enumerate(brier_headers, 1):
        ws_brier.cell(1, c_i, h)
        
    for r_i, r_data in df_brier_final.iterrows():
        row_n = r_i + 2
        for c_i, col_name in enumerate(brier_headers, 1):
            val = r_data[col_name]
            cell = ws_brier.cell(row_n, c_i, val)
            # Highlight Brier_multiclass and N in Yellow!
            if r_data["Metric"] in ["Brier_multiclass", "N"]:
                cell.fill = yellow_fill
                
    # --- Write to Excel Entropy_Summary sheet ---
    ent_sheet_name = f"Entropy_Summary({scen})"
    ws_ent = wb[ent_sheet_name]
    for row in ws_ent.iter_rows():
        for cell in row:
            cell.value = None
            cell.fill = openpyxl.styles.fills.PatternFill(fill_type=None)
            
    ent_headers = ["Model", "Mean_Entropy_Uncertainty", "Std_Entropy_Uncertainty"]
    for c_i, h in enumerate(ent_headers, 1):
        ws_ent.cell(1, c_i, h)
        
    for r_i, r_data in df_ent_sum_final.iterrows():
        row_n = r_i + 2
        for c_i, col_name in enumerate(ent_headers, 1):
            cell = ws_ent.cell(row_n, c_i, r_data[col_name])
            if col_name == "Mean_Entropy_Uncertainty":
                cell.fill = yellow_fill

# --- 3. Remove Redundant Duplicate Sheets ---
duplicate_sheets = ["Entropy_Summary", "Entropy_Uncertainty", "Morris_Sensitivity"]
for dup_s in duplicate_sheets:
    if dup_s in wb.sheetnames:
        print(f"Removing duplicate sheet: {dup_s}")
        wb.remove(wb[dup_s])

wb.save(excel_path)
print("Successfully updated Brier and Entropy on Test partition with yellow highlights and removed duplicate sheets!")
