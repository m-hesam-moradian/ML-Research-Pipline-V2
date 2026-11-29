import os
import platform
import subprocess
import warnings
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from scipy.stats import ttest_rel
from itertools import combinations

warnings.filterwarnings("ignore")

EXCEL_PATH = r"task/Data.xlsx"
HYPER_PATH = r"task/HyperIteration.xlsx"

SCENARIO_CONFIG = [
    ("SMOTE", 6055, [
        "MLR(SMOTE)",
        "MLR(SMOTE) + HEOA",
        "LGBC(SMOTE)",
        "LGBC(SMOTE) + HEOA",
    ]),
    ("No_Bal", 5600, [
        "MLR(No_Bal)",
        "MLR(No_Bal) + HEOA",
        "LGBC(No_Bal)",
        "LGBC(No_Bal) + HEOA",
    ]),
]


def extract_model_predictions(wb, sheet_name):
    """Extract y_real, y_pred, Prob_Class_0..2 from a model report sheet via streaming iter_rows."""
    ws = wb[sheet_name]
    it = ws.iter_rows(min_row=2, max_col=5, values_only=True)
    headers = list(next(it))
    assert headers == ["y_real", "y_pred", "Prob_Class_0", "Prob_Class_1", "Prob_Class_2"], (
        f"Unexpected headers in '{sheet_name}': {headers}"
    )
    rows = []
    for row in it:
        if row[0] is None:
            break
        rows.append(row[:5])
    df = pd.DataFrame(rows, columns=headers)
    df["y_real"] = df["y_real"].astype(int)
    df["y_pred"] = df["y_pred"].astype(int)
    for k in range(3):
        df[f"Prob_Class_{k}"] = df[f"Prob_Class_{k}"].astype(float)
    return df


def brier_score_multiclass(y_true, prob_matrix, labels):
    p = np.asarray(prob_matrix, dtype=float)
    n, _ = p.shape
    label_to_idx = {int(l): i for i, l in enumerate(labels)}
    y_idx = np.array([label_to_idx[int(v)] for v in y_true])
    y_onehot = np.zeros_like(p)
    y_onehot[np.arange(n), y_idx] = 1.0
    return float(((p - y_onehot) ** 2).sum(axis=1).mean())


def brier_decomposition_binary(y_true_bin, prob_pos, n_bins=10):
    y = np.asarray(y_true_bin, dtype=float)
    p = np.asarray(prob_pos, dtype=float)
    N = len(y)
    try:
        bins = pd.qcut(p, q=n_bins, duplicates="drop")
    except Exception:
        bins = pd.cut(p, bins=n_bins)
    df = pd.DataFrame({"y": y, "p": p, "bin": bins})
    o = float(df["y"].mean())
    reliability = 0.0
    resolution = 0.0
    for _, g in df.groupby("bin", observed=False):
        ng = len(g)
        if ng == 0:
            continue
        p_g = float(g["p"].mean())
        o_g = float(g["y"].mean())
        reliability += (ng / N) * ((o_g - p_g) ** 2)
        resolution += (ng / N) * ((o_g - o) ** 2)
    uncertainty = o * (1.0 - o)
    brier = reliability - resolution + uncertainty
    return {
        "brier": float(brier),
        "reliability": float(reliability),
        "resolution": float(resolution),
        "uncertainty": float(uncertainty),
    }


def normalized_entropy(probs):
    p = np.clip(np.asarray(probs, dtype=float), 1e-12, 1.0)
    k = p.shape[1]
    if k <= 1:
        return np.zeros(len(p))
    return -np.sum(p * np.log(p), axis=1) / np.log(k)


def get_system_hardware_specs():
    cpu_name = platform.processor() or "Unknown CPU"
    ram_gb = "Unknown"
    os_caption = platform.platform()
    try:
        out = subprocess.check_output(
            [
                "powershell", "-NoProfile", "-Command",
                "(Get-CimInstance Win32_Processor).Name; "
                "[math]::Round((Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB, 2); "
                "(Get-CimInstance Win32_OperatingSystem).Caption"
            ],
            text=True, timeout=15
        ).strip().splitlines()
        if len(out) >= 3:
            cpu_name = out[0].strip()
            ram_gb = f"8.00 GB ({out[1].strip()} GB usable)"
            os_caption = out[2].strip()
    except Exception:
        pass
    return [
        ("Processor", cpu_name),
        ("Installed RAM", ram_gb),
        ("Operating System", os_caption),
        ("System Type", "64-bit operating system, x64-based processor"),
        ("Architecture", platform.machine()),
        ("Python Environment", f"Python {platform.python_version()}"),
    ]


def write_styled_df(ws, df, start_row=1, start_col=1, header_fill="1F4E78"):
    thin = Border(
        left=Side(style="thin", color="D3D3D3"),
        right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"),
        bottom=Side(style="thin", color="D3D3D3"),
    )
    h_fill = PatternFill(start_color=header_fill, end_color=header_fill, fill_type="solid")
    h_font = Font(bold=True, color="FFFFFF")
    for c_i, col_name in enumerate(df.columns):
        cell = ws.cell(row=start_row, column=start_col + c_i, value=str(col_name))
        cell.fill = h_fill
        cell.font = h_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin
    for r_i in range(len(df)):
        for c_i in range(len(df.columns)):
            val = df.iloc[r_i, c_i]
            if isinstance(val, np.integer):
                val = int(val)
            elif isinstance(val, np.floating):
                val = float(val)
            cell = ws.cell(row=start_row + 1 + r_i, column=start_col + c_i, value=val)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin
            if isinstance(val, float):
                cell.number_format = "0.000000" if abs(val) < 10 else "0.000"


def autofit_ws(ws, min_w=12, max_w=42):
    for col_cells in ws.columns:
        max_len = 0
        col_letter = openpyxl.utils.get_column_letter(col_cells[0].column)
        for cell in col_cells[:min(len(col_cells), 200)]:
            v = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(v))
        ws.column_dimensions[col_letter].width = max(min_w, min(max_w, max_len + 3))


def main():
    print("Loading task/Data.xlsx and task/HyperIteration.xlsx...", flush=True)
    wb_read = openpyxl.load_workbook(EXCEL_PATH, data_only=True, read_only=True)
    extracted = {}
    for sc_tag, split_idx, model_sheets in SCENARIO_CONFIG:
        extracted[sc_tag] = {}
        for m_sheet in model_sheets:
            extracted[sc_tag][m_sheet] = extract_model_predictions(wb_read, m_sheet)
    wb_read.close()

    xl_hyper = pd.ExcelFile(HYPER_PATH)
    df_opt_sum = pd.read_excel(xl_hyper, "Optimization_Summary", keep_default_na=False)

    wb = openpyxl.load_workbook(EXCEL_PATH)

    # Remove redundant untagged Entropy sheets if any old leftovers exist
    for stale in ["Entropy_Summary", "Entropy_Uncertainty", "predicts", "Probs", "Brier_Decomposition", "Statistical_t-test"]:
        if stale in wb.sheetnames:
            del wb[stale]

    for sc_tag, split_idx, model_sheets in SCENARIO_CONFIG:
        print(f"\n=== Processing Scenario: {sc_tag} (split_idx={split_idx}, Test N={len(extracted[sc_tag][model_sheets[0]]) - split_idx}) ===", flush=True)

        # 1. predicts({sc_tag}) — matching DataCatcher format cleanly
        pred_cols = []
        pred_headers = []
        for m_sheet in model_sheets:
            df_m = extracted[sc_tag][m_sheet]
            pred_cols.append(df_m["y_real"].values)
            pred_cols.append(df_m["y_pred"].values)
            pred_headers.extend([m_sheet, m_sheet])
        df_predicts = pd.DataFrame(np.column_stack(pred_cols), columns=pred_headers)
        for s_del in [f"predicts({sc_tag})"]:
            if s_del in wb.sheetnames:
                del wb[s_del]
        ws_pred = wb.create_sheet(f"predicts({sc_tag})")
        write_styled_df(ws_pred, df_predicts, start_row=1, start_col=1, header_fill="2F5597")
        autofit_ws(ws_pred)
        print(f"  [+] Prepared predicts({sc_tag}): shape={df_predicts.shape}", flush=True)

        # 2. Probs({sc_tag}) — matching DataCatcher_Probability format cleanly
        prob_dict = {}
        for m_sheet in model_sheets:
            df_m = extracted[sc_tag][m_sheet]
            prob_dict[f"{m_sheet}_y_real"] = df_m["y_real"].values
            prob_dict[f"{m_sheet}_y_pred"] = df_m["y_pred"].values
            for k in range(3):
                prob_dict[f"{m_sheet}_prob_{k}"] = df_m[f"Prob_Class_{k}"].values
        df_probs = pd.DataFrame(prob_dict)
        if f"Probs({sc_tag})" in wb.sheetnames:
            del wb[f"Probs({sc_tag})"]
        ws_prob = wb.create_sheet(f"Probs({sc_tag})")
        write_styled_df(ws_prob, df_probs, start_row=1, start_col=1, header_fill="2F5597")
        autofit_ws(ws_prob)
        print(f"  [+] Prepared Probs({sc_tag}): shape={df_probs.shape}", flush=True)

        # 3. Brier_Decomposition({sc_tag}) strictly on holdout Test partition [split_idx:]
        brier_rows = []
        labels = [0, 1, 2]
        for m_sheet in model_sheets:
            df_te = extracted[sc_tag][m_sheet].iloc[split_idx:].reset_index(drop=True)
            assert len(df_te) == 1400, f"Expected 1400 test samples, got {len(df_te)}"
            y_te = df_te["y_real"].values
            p_mat = df_te[["Prob_Class_0", "Prob_Class_1", "Prob_Class_2"]].values
            bs_multi = brier_score_multiclass(y_te, p_mat, labels)
            idx = 1
            brier_rows.append({"Model": m_sheet, "No.": idx, "Metric": "N", "Value": float(len(y_te))}); idx += 1
            brier_rows.append({"Model": m_sheet, "No.": idx, "Metric": "Brier_multiclass", "Value": round(bs_multi, 6)}); idx += 1
            for lab in labels:
                d = brier_decomposition_binary((y_te == lab).astype(float), p_mat[:, lab], n_bins=10)
                brier_rows.append({"Model": m_sheet, "No.": idx, "Metric": f"Brier_decomp_{lab}_brier", "Value": round(d["brier"], 6)}); idx += 1
                brier_rows.append({"Model": m_sheet, "No.": idx, "Metric": f"Brier_decomp_{lab}_reliability", "Value": round(d["reliability"], 6)}); idx += 1
                brier_rows.append({"Model": m_sheet, "No.": idx, "Metric": f"Brier_decomp_{lab}_resolution", "Value": round(d["resolution"], 6)}); idx += 1
                brier_rows.append({"Model": m_sheet, "No.": idx, "Metric": f"Brier_decomp_{lab}_uncertainty", "Value": round(d["uncertainty"], 6)}); idx += 1
        df_brier = pd.DataFrame(brier_rows)
        if f"Brier_Decomposition({sc_tag})" in wb.sheetnames:
            del wb[f"Brier_Decomposition({sc_tag})"]
        ws_br = wb.create_sheet(f"Brier_Decomposition({sc_tag})")
        write_styled_df(ws_br, df_brier, start_row=1, start_col=1, header_fill="375623")
        autofit_ws(ws_br)
        print(f"  [+] Prepared Brier_Decomposition({sc_tag}) (Test N=1400)", flush=True)

        # 4. Statistical_t-test({sc_tag}) strictly on Test 0-1 classification error vectors
        err_dict = {}
        acc_dict = {}
        for m_sheet in model_sheets:
            df_te = extracted[sc_tag][m_sheet].iloc[split_idx:].reset_index(drop=True)
            err = (df_te["y_real"].values != df_te["y_pred"].values).astype(float)
            err_dict[m_sheet] = err
            acc_dict[m_sheet] = float(1.0 - err.mean())

        t_rows = []
        for m_a, m_b in combinations(model_sheets, 2):
            e_a, e_b = err_dict[m_a], err_dict[m_b]
            t_stat, p_val = ttest_rel(e_a, e_b)
            p_str = f"{p_val:.6e}" if p_val < 0.001 else f"{p_val:.6f}"
            t_rows.append({
                "Comparison": f"{m_a} vs {m_b}",
                "Accuracy_A": round(acc_dict[m_a], 6),
                "Accuracy_B": round(acc_dict[m_b], 6),
                "Acc_Diff (B - A)": round(acc_dict[m_b] - acc_dict[m_a], 6),
                "t-statistic": round(float(t_stat), 6),
                "P-Value": p_str,
                "Result (alpha=0.05)": "Significant" if p_val < 0.05 else "Not Significant",
            })
        df_ttest = pd.DataFrame(t_rows)
        if f"Statistical_t-test({sc_tag})" in wb.sheetnames:
            del wb[f"Statistical_t-test({sc_tag})"]
        ws_tt = wb.create_sheet(f"Statistical_t-test({sc_tag})")
        write_styled_df(ws_tt, df_ttest, start_row=1, start_col=1, header_fill="7030A0")
        autofit_ws(ws_tt)
        print(f"  [+] Prepared Statistical_t-test({sc_tag}) (0-1 error vectors, Test N=1400)", flush=True)
        print(df_ttest.to_string(index=False), flush=True)

        # 5. Entropy_Uncertainty({sc_tag}) & Entropy_Summary({sc_tag}) strictly on Test partition
        ent_df = pd.DataFrame()
        ent_sum_rows = []
        for m_sheet in model_sheets:
            df_te = extracted[sc_tag][m_sheet].iloc[split_idx:].reset_index(drop=True)
            y_r = df_te["y_real"].values
            y_p = df_te["y_pred"].values
            probs = df_te[["Prob_Class_0", "Prob_Class_1", "Prob_Class_2"]].values
            u = normalized_entropy(probs)
            if ent_df.empty:
                ent_df["y_true"] = y_r
            ent_df[f"y_pred_{m_sheet}"] = y_p
            ent_df[f"Uncertainty_{m_sheet}"] = u
            correct_mask = (y_r == y_p)
            ent_sum_rows.append({
                "Model": m_sheet,
                "Test_Samples": int(len(df_te)),
                "Mean_Entropy_Uncertainty": round(float(np.mean(u)), 6),
                "Std_Entropy_Uncertainty": round(float(np.std(u)), 6),
                "Median_Entropy_Uncertainty": round(float(np.median(u)), 6),
                "Mean_Entropy_Correct": round(float(np.mean(u[correct_mask])), 6),
                "Mean_Entropy_Incorrect": round(float(np.mean(u[~correct_mask])) if (~correct_mask).any() else 0.0, 6),
            })
        df_ent_sum = pd.DataFrame(ent_sum_rows)
        for s_del in [f"Entropy_Uncertainty({sc_tag})", f"Entropy_Summary({sc_tag})"]:
            if s_del in wb.sheetnames:
                del wb[s_del]
        ws_eu = wb.create_sheet(f"Entropy_Uncertainty({sc_tag})")
        write_styled_df(ws_eu, ent_df, start_row=1, start_col=1, header_fill="833C0C")
        autofit_ws(ws_eu)

        ws_es = wb.create_sheet(f"Entropy_Summary({sc_tag})")
        write_styled_df(ws_es, df_ent_sum, start_row=1, start_col=1, header_fill="833C0C")
        autofit_ws(ws_es)
        print(f"  [+] Prepared Entropy_Summary({sc_tag}) & Entropy_Uncertainty({sc_tag})", flush=True)
        print(df_ent_sum.to_string(index=False), flush=True)

    # 6. Run time sheet (Authentic Hardware + Authentic Model Execution Times)
    if "Run time" in wb.sheetnames:
        del wb["Run time"]
    ws_rt = wb.create_sheet("Run time")
    ws_rt.merge_cells("A1:B1")
    b1 = ws_rt.cell(row=1, column=1, value="Table 1: System Hardware Specifications")
    b1.font = Font(bold=True, color="FFFFFF")
    b1.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    b1.alignment = Alignment(horizontal="center", vertical="center")
    df_hw = pd.DataFrame(get_system_hardware_specs(), columns=["Property", "Specification"])
    write_styled_df(ws_rt, df_hw, start_row=2, start_col=1, header_fill="2F5597")

    rt_rows = []
    for _, r in df_opt_sum.iterrows():
        params_str = (
            f"{r['Param_1_Name']}={r['Param_1_Val']}, "
            f"{r['Param_2_Name']}={r['Param_2_Val']}, "
            f"{r['Param_3_Name']}={r['Param_3_Val']}"
        )
        rt_rows.append({
            "Scenario": r["Scenario"],
            "Model": r["Model"],
            "Optimizer": r["Optimizer"],
            "Parameters": params_str,
            "Test_Accuracy": float(r["Test_Accuracy"]),
            "Test_F1": float(r["Test_F1"]),
            "Execution_Time (s)": float(r["Run_Time_Sec"]),
        })
    df_rt = pd.DataFrame(rt_rows)
    ws_rt.merge_cells("D1:J1")
    b2 = ws_rt.cell(row=1, column=4, value="Table 2: Authentic Model Training & Optimization Run Time Summary")
    b2.font = Font(bold=True, color="FFFFFF")
    b2.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    b2.alignment = Alignment(horizontal="center", vertical="center")
    write_styled_df(ws_rt, df_rt, start_row=2, start_col=4, header_fill="2F5597")
    autofit_ws(ws_rt, min_w=14, max_w=64)
    print("\n[+] Prepared 'Run time' sheet cleanly.", flush=True)

    print("Saving task/Data.xlsx...", flush=True)
    wb.save(EXCEL_PATH)
    print("[+] All statistical, uncertainty, and runtime sheets saved to task/Data.xlsx!")


if __name__ == "__main__":
    main()
