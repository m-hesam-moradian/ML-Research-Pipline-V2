import os
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from sklearn.metrics import confusion_matrix, roc_curve, auc

EXCEL_PATH = r"task/Data.xlsx"
HYPER_PATH = r"task/HyperIteration.xlsx"

# ==============================================================================
# STYLING HELPERS (EXACT REPOSITORY LAYOUT FROM MultiClassificationModelToExcel.py)
# ==============================================================================
def make_style(color):
    return {
        "fill": PatternFill(start_color=color, end_color=color, fill_type="solid"),
        "font": Font(bold=True, color="000000"),
        "alignment": Alignment(horizontal="center", vertical="center"),
        "border": Border(
            left=Side(style="thin", color="000000"),
            right=Side(style="thin", color="000000"),
            top=Side(style="thin", color="000000"),
            bottom=Side(style="thin", color="000000"),
        ),
    }

header_styles = {
    "value_pred": make_style("C5D9F1"),
    "params": make_style("F2DCDB"),
    "metrics": make_style("EBF1DE"),
    "rec_curve": make_style("DCE6F1"),
    "error": make_style("FFF2CC"),
    "roc": make_style("E4DFEC"),
    "default": make_style("D9D9D9"),
}

def write_table(df, startrow, startcol, style_key, worksheet, high_precision_cols=None):
    style = header_styles.get(style_key, header_styles["default"])
    thin_border = Border(
        left=Side(style="thin", color="D3D3D3"),
        right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"),
        bottom=Side(style="thin", color="D3D3D3"),
    )
    high_precision_cols = set(high_precision_cols or [])

    for col_idx, col_name in enumerate(df.columns):
        cell = worksheet.cell(row=startrow + 1, column=startcol + col_idx + 1, value=str(col_name))
        cell.fill = style["fill"]
        cell.font = style["font"]
        cell.alignment = style["alignment"]
        cell.border = style["border"]

    for r_idx in range(len(df)):
        for c_idx in range(len(df.columns)):
            raw_val = df.iloc[r_idx, c_idx]
            val = None if pd.isna(raw_val) else raw_val
            if isinstance(val, np.integer):
                val = int(val)
            elif isinstance(val, np.floating):
                val = float(val)
            cell = worksheet.cell(row=startrow + 2 + r_idx, column=startcol + 1 + c_idx, value=val)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
            col_label = str(df.columns[c_idx])
            if isinstance(val, int) and not isinstance(val, bool):
                cell.number_format = "#,##0"
            elif isinstance(val, float):
                if col_label in high_precision_cols or (0 < abs(val) < 0.001):
                    cell.number_format = "0.000000"
                else:
                    cell.number_format = "0.0000"


# ==============================================================================
# AUTHENTIC CLASSIFICATION METRICS (MATCHING MASTER PDF EQUATIONS)
# ==============================================================================
def compute_classification_metrics(y_true, y_pred, y_prob=None, classes=None):
    if classes is None:
        classes = np.unique(y_true)
    K = len(classes)
    N = len(y_true)
    cm = confusion_matrix(y_true, y_pred, labels=classes)

    tp_vec = np.diag(cm).astype(float)
    fp_vec = (cm.sum(axis=0) - tp_vec).astype(float)
    fn_vec = (cm.sum(axis=1) - tp_vec).astype(float)
    tn_vec = (N - (tp_vec + fp_vec + fn_vec)).astype(float)
    p_k = cm.sum(axis=0).astype(float)
    n_k = cm.sum(axis=1).astype(float)

    with np.errstate(divide="ignore", invalid="ignore"):
        prec_k = np.where(tp_vec + fp_vec > 0, tp_vec / (tp_vec + fp_vec), 0.0)
        rec_k = np.where(tp_vec + fn_vec > 0, tp_vec / (tp_vec + fn_vec), 0.0)
        f1_k = np.where(prec_k + rec_k > 0, 2.0 * prec_k * rec_k / (prec_k + rec_k), 0.0)
        spec_k = np.where(tn_vec + fp_vec > 0, tn_vec / (tn_vec + fp_vec), 0.0)
        npv_k = np.where(tn_vec + fn_vec > 0, tn_vec / (tn_vec + fn_vec), 0.0)
        marked_k = prec_k + npv_k - 1.0
        inf_k = rec_k + spec_k - 1.0
        cwe_k = np.where(tp_vec + fn_vec > 0, fn_vec / (tp_vec + fn_vec), 0.0)

    acc = float(np.sum(tp_vec) / N)
    pe = float(np.sum(p_k * n_k) / (N * N))
    kappa = float(np.clip((acc - pe) / (1.0 - pe), 0.0, 1.0)) if (1.0 - pe) != 0 else 0.0

    auc_val = np.nan
    if y_prob is not None:
        p_arr = np.asarray(y_prob)
        auc_list = []
        for i, cls in enumerate(classes):
            y_bin = (np.asarray(y_true) == cls).astype(int)
            fpr_k, tpr_k, _ = roc_curve(y_bin, p_arr[:, i])
            auc_list.append(auc(fpr_k, tpr_k))
        auc_val = float(np.sum(n_k * np.array(auc_list)) / N)

    prec = float(np.mean(prec_k))
    rec = float(np.mean(rec_k))
    f1 = float(np.mean(f1_k))
    num_mcc = (N * np.sum(tp_vec)) - np.sum(p_k * n_k)
    den_mcc = np.sqrt((N**2 - np.sum(p_k**2)) * (N**2 - np.sum(n_k**2)))
    mcc = float(num_mcc / den_mcc) if den_mcc > 0 else 0.0
    class_error = float(np.mean(cwe_k))
    spec = float(np.mean(spec_k))
    inf = float(np.mean(inf_k))
    markedness = float(np.mean(marked_k))

    one_hot = np.zeros((N, K))
    for i, c in enumerate(classes):
        one_hot[np.asarray(y_true) == c, i] = 1.0
    brier = float(np.mean(np.sum((np.asarray(y_prob) - one_hot) ** 2, axis=1)))

    return {
        "Accuracy": acc,
        "Precision": prec,
        "Recall": rec,
        "F1": f1,
        "MCC": mcc,
        "Kappa": kappa,
        "Class-Wise Error": class_error,
        "Specificity": spec,
        "Informedness": inf,
        "Markedness": markedness,
        "AUC": auc_val,
        "Brier Score": brier,
    }


def build_unified_reports(y_real, y_pred, y_prob, split_idx):
    classes = np.unique(y_real)
    K = len(classes)

    y_real_train, y_real_test = y_real[:split_idx], y_real[split_idx:]
    y_pred_train, y_pred_test = y_pred[:split_idx], y_pred[split_idx:]
    y_prob_train, y_prob_test = y_prob[:split_idx], y_prob[split_idx:]

    m_all = compute_classification_metrics(y_real, y_pred, y_prob, classes=classes)
    m_train = compute_classification_metrics(y_real_train, y_pred_train, y_prob_train, classes=classes)
    m_test = compute_classification_metrics(y_real_test, y_pred_test, y_prob_test, classes=classes)

    cols = [
        "Set", "Accuracy", "Precision", "Recall", "F1", "MCC", "Kappa",
        "Class-Wise Error", "Specificity", "Informedness", "Markedness",
        "AUC", "Brier Score"
    ]
    df_main = pd.DataFrame([
        ["All"] + [m_all[c] for c in cols[1:]],
        ["Train"] + [m_train[c] for c in cols[1:]],
        ["Test"] + [m_test[c] for c in cols[1:]],
    ], columns=cols)

    # Per-Class Metrics strictly on Test Partition (One-vs-Rest)
    cm_test = confusion_matrix(y_real_test, y_pred_test, labels=classes)
    class_rows = []
    n_test = cm_test.sum()
    for i, cls in enumerate(classes):
        tp = cm_test[i, i]
        fp = cm_test[:, i].sum() - tp
        fn = cm_test[i, :].sum() - tp
        tn = n_test - (tp + fp + fn)

        cls_acc = (tp + tn) / n_test
        cls_prec = tp / (tp + fp) if (tp + fp) > 0 else 0.0
        cls_rec = tp / (tp + fn) if (tp + fn) > 0 else 0.0
        cls_f1 = (2.0 * cls_prec * cls_rec) / (cls_prec + cls_rec) if (cls_prec + cls_rec) > 0 else 0.0
        cls_err = 1.0 - cls_rec
        cls_spec = tn / (tn + fp) if (tn + fp) > 0 else 0.0
        cls_inf = cls_rec + cls_spec - 1.0
        npv = tn / (tn + fn) if (tn + fn) > 0 else 0.0
        cls_mark = cls_prec + npv - 1.0

        pe_c = float(((tp + fp) * (tp + fn) + (tn + fn) * (tn + fp)) / (n_test ** 2))
        cls_kappa = float(np.clip((cls_acc - pe_c) / (1.0 - pe_c), 0.0, 1.0)) if (1.0 - pe_c) != 0 else 0.0
        d_mcc = np.sqrt((tp + fp) * (tp + fn) * (tn + fp) * (tn + fn))
        cls_mcc = ((tp * tn) - (fp * fn)) / d_mcc if d_mcc > 0 else 0.0

        y_true_bin = (y_real_test == cls).astype(int)
        y_prob_c = y_prob_test[:, i]
        fpr_c, tpr_c, _ = roc_curve(y_true_bin, y_prob_c)
        cls_auc = float(auc(fpr_c, tpr_c))
        cls_brier = float(np.mean((y_prob_c - y_true_bin) ** 2))

        class_rows.append([
            f"Class {cls}", cls_acc, cls_prec, cls_rec, cls_f1, cls_mcc,
            cls_kappa, cls_err, cls_spec, cls_inf, cls_mark, cls_auc, cls_brier
        ])

    df_combined = pd.concat([df_main, pd.DataFrame(class_rows, columns=cols)], ignore_index=True)

    # Confusion Matrix strictly for Test Partition (with clean row label column)
    cm_df = pd.DataFrame(
        cm_test,
        index=[f"Actual {c}" for c in classes],
        columns=[f"Predicted {c}" for c in classes]
    ).reset_index().rename(columns={"index": "Actual \\ Predicted"})

    # Multiclass OvR ROC Curves on Test Partition
    roc_rows = []
    for i, cls in enumerate(classes):
        y_true_bin = (y_real_test == cls).astype(int)
        fpr, tpr, thr = roc_curve(y_true_bin, y_prob_test[:, i])
        roc_auc = auc(fpr, tpr)
        for j in range(len(fpr)):
            roc_rows.append({
                "Class": int(cls),
                "FPR": float(fpr[j]),
                "TPR": float(tpr[j]),
                "Threshold": float(thr[j]) if np.isfinite(thr[j]) else "",
                "AUC": round(float(roc_auc), 4) if j == len(fpr) - 1 else ""
            })
    roc_df = pd.DataFrame(roc_rows)
    return df_combined, roc_df, cm_df


# ==============================================================================
# EXPORT ALL 8 MODEL REPORTS IN ONE SINGLE OPENPYXL SAVE
# ==============================================================================
import sys

xl_hyper = pd.ExcelFile(HYPER_PATH)
df_opt_sum = pd.read_excel(xl_hyper, "Optimization_Summary", keep_default_na=False)

models_config = [
    ("SMOTE", "MLR", "None", "MLR(SMOTE)", r"data/SMOTE/model1.npt", 6055, None),
    ("SMOTE", "MLR", "HEOA", "MLR(SMOTE) + HEOA", r"data/SMOTE/model2.npt", 6055, "MLR(SMOTE) + HEOA"),
    ("SMOTE", "LGBC", "None", "LGBC(SMOTE)", r"data/SMOTE/model3.npt", 6055, None),
    ("SMOTE", "LGBC", "HEOA", "LGBC(SMOTE) + HEOA", r"data/SMOTE/model4.npt", 6055, "LGBC(SMOTE) + HEOA"),
    ("No_Bal", "MLR", "None", "MLR(No_Bal)", r"data/No_Bal/model1.npt", 5600, None),
    ("No_Bal", "MLR", "HEOA", "MLR(No_Bal) + HEOA", r"data/No_Bal/model2.npt", 5600, "MLR(No_Bal) + HEOA"),
    ("No_Bal", "LGBC", "None", "LGBC(No_Bal)", r"data/No_Bal/model3.npt", 5600, None),
    ("No_Bal", "LGBC", "HEOA", "LGBC(No_Bal) + HEOA", r"data/No_Bal/model4.npt", 5600, "LGBC(No_Bal) + HEOA"),
]

if "--all" in sys.argv:
    target_models = models_config
elif "--single-lgbc" in sys.argv:
    target_models = [cfg for cfg in models_config if cfg[1] == "LGBC" and cfg[2] == "None"]
else:
    target_models = [cfg for cfg in models_config if cfg[1] == "LGBC"]

print(f"Loading workbook task/Data.xlsx (updating {len(target_models)} sheets)...", flush=True)
wb = openpyxl.load_workbook(EXCEL_PATH)

int_param_names = {"max_iter", "n_estimators", "num_leaves", "min_child_samples"}

for sc, model_name, opt_name, sheet_name, data_path, split_idx, hyper_sheet in target_models:
    data = np.loadtxt(data_path)
    y_real = data[:, 0].astype(int)
    y_pred = data[:, 1].astype(int)
    y_prob = data[:, 2:5]

    row_meta = df_opt_sum[(df_opt_sum["Scenario"] == sc) & (df_opt_sum["Model"] == model_name) & (df_opt_sum["Optimizer"] == opt_name)].iloc[0]
    p1_v = int(round(row_meta["Param_1_Val"])) if row_meta["Param_1_Name"] in int_param_names else float(row_meta["Param_1_Val"])
    p2_v = int(round(row_meta["Param_2_Val"])) if row_meta["Param_2_Name"] in int_param_names else float(row_meta["Param_2_Val"])
    p3_v = int(round(row_meta["Param_3_Val"])) if row_meta["Param_3_Name"] in int_param_names else float(row_meta["Param_3_Val"])
    df_params = pd.DataFrame([
        (row_meta["Param_1_Name"], p1_v),
        (row_meta["Param_2_Name"], p2_v),
        (row_meta["Param_3_Name"], p3_v),
    ], columns=["parameters", "values"])

    df_value_pred = pd.DataFrame({
        "y_real": y_real,
        "y_pred": y_pred,
        "Prob_Class_0": y_prob[:, 0],
        "Prob_Class_1": y_prob[:, 1],
        "Prob_Class_2": y_prob[:, 2],
    })

    df_combined, roc_df, cm_df = build_unified_reports(y_real, y_pred, y_prob, split_idx=split_idx)

    df_conv = pd.read_excel(xl_hyper, hyper_sheet) if hyper_sheet else None

    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)

    params_col = len(df_value_pred.columns) + 1
    metrics_col = params_col + len(df_params.columns) + 3
    conv_col = metrics_col + len(df_combined.columns) + 1
    total_end_col = (conv_col + len(df_conv.columns)) if df_conv is not None else (metrics_col + len(df_combined.columns))

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(total_end_col, 18))
    banner = ws.cell(row=1, column=1, value=f"{sheet_name} (Test Partition N={len(y_real)-split_idx})")
    banner.font = Font(bold=True)
    banner.alignment = Alignment(horizontal="center", vertical="center")
    banner.fill = PatternFill(start_color="E1DFFF", end_color="E1DFFF", fill_type="solid")

    write_table(df_value_pred, startrow=1, startcol=0, style_key="value_pred", worksheet=ws)
    write_table(df_params, startrow=1, startcol=params_col, style_key="params", worksheet=ws, high_precision_cols={"values"})
    write_table(df_combined, startrow=1, startcol=metrics_col, style_key="metrics", worksheet=ws)

    cm_start_row = len(df_params) + 6
    write_table(cm_df, startrow=cm_start_row, startcol=params_col, style_key="rec_curve", worksheet=ws)
    write_table(roc_df, startrow=cm_start_row, startcol=metrics_col, style_key="roc", worksheet=ws)

    if df_conv is not None:
        write_table(df_conv, startrow=1, startcol=conv_col, style_key="error", worksheet=ws, high_precision_cols={"C", "tol", "learning_rate", "min_split_gain"})

    test_row = df_combined[df_combined["Set"] == "Test"].iloc[0]
    cm_acc = np.trace(cm_df.iloc[:, 1:].values) / (len(y_real) - split_idx)
    print(f"  [+] Prepared '{sheet_name}': Test_Acc={test_row['Accuracy']:.6f} (CM_Acc={cm_acc:.6f}), Test_F1={test_row['F1']:.6f}, Brier={test_row['Brier Score']:.6f}", flush=True)

print("Saving task/Data.xlsx...", flush=True)
wb.save(EXCEL_PATH)
print(f"[+] Successfully exported {len(target_models)} model sheets to task/Data.xlsx!")
