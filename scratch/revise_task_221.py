import os
import sys
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from itertools import combinations
from decimal import Decimal, getcontext
import math
from scipy.stats import friedmanchisquare, ttest_rel, entropy as scipy_entropy

getcontext().prec = 100


def high_precision_friedman_pvalue_str(statistic, pval_scipy, num_models):
    if pval_scipy >= 1e-300:
        if pval_scipy >= 0.001:
            return f"{pval_scipy:.6f}"
        return f"{pval_scipy:.3E}"
    x = Decimal(str(float(statistic)))
    neg_half = -(x / Decimal(2))
    exp_term = neg_half.exp()
    if num_models == 3:  # df = 2: exact sf = exp(-x/2)
        p_dec = exp_term
    else:  # df = k - 1 asymptotic gamma sf for extreme tail (x > 1350)
        df_half = Decimal(num_models - 1) / Decimal(2)
        t = x / Decimal(2)
        gamma_val = Decimal(str(math.gamma(float(df_half))))
        p_dec = (t ** (df_half - Decimal(1))) * exp_term / gamma_val * (Decimal(1) + (df_half - Decimal(1)) / t)
    s = f"{p_dec:.3E}"
    return s
from sklearn.model_selection import StratifiedKFold
from sklearn.preprocessing import StandardScaler
from sklearn.pipeline import Pipeline
from sklearn.linear_model import LogisticRegression
from sklearn.discriminant_analysis import QuadraticDiscriminantAnalysis
from sklearn.metrics import confusion_matrix, roc_curve, auc

EXCEL_PATH = r"f:\ML - V2\task\Data.xlsx"
YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
HEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
BANNER_FILL = PatternFill(start_color="E1DFFF", end_color="E1DFFF", fill_type="solid")
THIN_SIDE = Side(border_style="thin", color="BFBFBF")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

CLASS_NAMES = {0: "Moderate", 1: "Optimal", 2: "Poor"}


def close_excel_file(filepath):
    try:
        import win32com.client
        excel = win32com.client.GetActiveObject("Excel.Application")
        for wb in excel.Workbooks:
            if os.path.abspath(wb.FullName) == os.path.abspath(filepath):
                wb.Save()
                wb.Close(SaveChanges=False)
                print("Closed open Excel workbook:", filepath)
                break
    except Exception:
        pass


# ==============================================================================
# AUTHENTIC CLASSIFICATION METRICS (MultiClassificationModelToExcel.py Eqs 1-12)
# ==============================================================================
def compute_classification_metrics(y_true, y_pred, y_prob=None, classes=None):
    y_true = np.asarray(y_true)
    y_pred = np.asarray(y_pred)
    if classes is None:
        classes = np.unique(y_true)
    K = len(classes)
    N = len(y_true)
    if N == 0:
        return {}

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
    p0 = acc
    pe = float(np.sum(p_k * n_k) / (N * N))
    raw_kappa = float((p0 - pe) / (1.0 - pe)) if (1.0 - pe) != 0 else 0.0
    kappa = float(np.clip(raw_kappa, 0.0, 1.0))

    auc_val = np.nan
    if y_prob is not None:
        p_arr = np.asarray(y_prob, dtype=float)
        if K == 2:
            p_pos = p_arr[:, 1] if p_arr.ndim > 1 and p_arr.shape[1] >= 2 else p_arr.ravel()
            fpr, tpr, _ = roc_curve((y_true == classes[1]).astype(int), p_pos)
            auc_val = float(auc(fpr, tpr))
        else:
            auc_list = []
            for i, cls in enumerate(classes):
                y_bin = (y_true == cls).astype(int)
                if p_arr.ndim > 1 and i < p_arr.shape[1] and len(np.unique(y_bin)) > 1:
                    fpr_k, tpr_k, _ = roc_curve(y_bin, p_arr[:, i])
                    auc_list.append(auc(fpr_k, tpr_k))
            if len(auc_list) == K:
                auc_val = float(np.sum(n_k * np.array(auc_list)) / N)

    if K == 2:
        tp, tn, fp, fn = tp_vec[1], tn_vec[1], fp_vec[1], fn_vec[1]
        prec, rec, f1 = float(prec_k[1]), float(rec_k[1]), float(f1_k[1])
        denom_mcc = np.sqrt((tp + fp) * (tp + fn) * (tn + fp) * (tn + fn))
        mcc = float(((tp * tn) - (fp * fn)) / denom_mcc) if denom_mcc > 0 else 0.0
        class_error = float(cwe_k[1])
        spec = float(spec_k[1])
        inf = float(inf_k[1])
        markedness = float(marked_k[1])
        brier = np.nan
        if y_prob is not None:
            p_arr = np.asarray(y_prob, dtype=float)
            p_pos = p_arr[:, 1] if p_arr.ndim > 1 and p_arr.shape[1] >= 2 else p_arr.ravel()
            o_pos = (y_true == classes[1]).astype(float)
            brier = float(np.mean((p_pos - o_pos) ** 2))
    else:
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
        brier = np.nan
        if y_prob is not None:
            p_arr = np.asarray(y_prob, dtype=float)
            one_hot = np.zeros((N, K))
            for i, c in enumerate(classes):
                one_hot[y_true == c, i] = 1.0
            brier = float(np.mean(np.sum((p_arr - one_hot) ** 2, axis=1)))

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


def build_unified_reports(y_real, y_pred, y_prob=None):
    classes = np.unique(y_real)
    K = len(classes)
    split_idx = int(len(y_real) * 0.8)

    y_real_train, y_real_test = y_real[:split_idx], y_real[split_idx:]
    y_pred_train, y_pred_test = y_pred[:split_idx], y_pred[split_idx:]
    y_prob_train = y_prob[:split_idx] if y_prob is not None else None
    y_prob_test = y_prob[split_idx:] if y_prob is not None else None

    m_all = compute_classification_metrics(y_real, y_pred, y_prob, classes=classes)
    m_train = compute_classification_metrics(y_real_train, y_pred_train, y_prob_train, classes=classes)
    m_test = compute_classification_metrics(y_real_test, y_pred_test, y_prob_test, classes=classes)

    cols = [
        "Set", "Accuracy", "Precision", "Recall", "F1", "MCC", "Kappa",
        "Class-Wise Error", "Specificity", "Informedness", "Markedness",
        "AUC", "Brier Score",
    ]
    df_main = pd.DataFrame([
        ["All"] + [m_all.get(c, np.nan) for c in cols[1:]],
        ["Train"] + [m_train.get(c, np.nan) for c in cols[1:]],
        ["Test"] + [m_test.get(c, np.nan) for c in cols[1:]],
    ], columns=cols)

    cm_test = confusion_matrix(y_real_test, y_pred_test, labels=classes)
    class_rows = []
    for i, cls in enumerate(classes):
        tp = float(cm_test[i, i])
        fp = float(cm_test[:, i].sum() - tp)
        fn = float(cm_test[i, :].sum() - tp)
        tn = float(cm_test.sum() - (tp + fp + fn))
        total = float(cm_test.sum())

        cls_acc = (tp + tn) / total if total > 0 else 0.0
        cls_prec = tp / (tp + fp) if (tp + fp) > 0 else 0.0
        cls_rec = tp / (tp + fn) if (tp + fn) > 0 else 0.0
        cls_f1 = (2.0 * cls_prec * cls_rec) / (cls_prec + cls_rec) if (cls_prec + cls_rec) > 0 else 0.0
        cls_error = 1.0 - cls_rec
        cls_spec = tn / (tn + fp) if (tn + fp) > 0 else 0.0
        cls_inf = cls_rec + cls_spec - 1.0
        npv = tn / (tn + fn) if (tn + fn) > 0 else 0.0
        cls_markedness = cls_prec + npv - 1.0

        y_true_bin = (y_real_test == cls).astype(int)
        p0_c = cls_acc
        pe_c = float(((tp + fp) * (tp + fn) + (tn + fn) * (tn + fp)) / (total ** 2)) if total > 0 else 0.0
        cls_kappa = float(np.clip((p0_c - pe_c) / (1.0 - pe_c) if (1.0 - pe_c) != 0 else 0.0, 0.0, 1.0))

        d_mcc_c = np.sqrt((tp + fp) * (tp + fn) * (tn + fp) * (tn + fn))
        cls_mcc = float(((tp * tn) - (fp * fn)) / d_mcc_c) if d_mcc_c > 0 else 0.0

        cls_auc = np.nan
        cls_brier = np.nan
        if y_prob_test is not None:
            y_prob_c = y_prob_test[:, i]
            fpr_c, tpr_c, _ = roc_curve(y_true_bin, y_prob_c)
            cls_auc = float(auc(fpr_c, tpr_c))
            cls_brier = float(np.mean((y_prob_c - y_true_bin) ** 2))

        class_rows.append([
            f"Class {cls}", cls_acc, cls_prec, cls_rec, cls_f1, cls_mcc, cls_kappa,
            cls_error, cls_spec, cls_inf, cls_markedness, cls_auc, cls_brier,
        ])

    df_combined = pd.concat([df_main, pd.DataFrame(class_rows, columns=cols)], ignore_index=True)

    cm_df = pd.DataFrame(
        cm_test,
        index=[f"Actual {c}" for c in classes],
        columns=[f"Predicted {c}" for c in classes],
    )

    roc_rows = []
    if y_prob_test is not None:
        for i, cls in enumerate(classes):
            y_true_bin = (y_real_test == cls).astype(int)
            fpr, tpr, thr = roc_curve(y_true_bin, y_prob_test[:, i])
            roc_auc = auc(fpr, tpr)
            for j in range(len(fpr)):
                roc_rows.append({
                    "Class": int(cls),
                    "FPR": float(fpr[j]),
                    "TPR": float(tpr[j]),
                    "Threshold": float(thr[j]) if (j < len(thr) and np.isfinite(thr[j])) else (999.0 if j == 0 else ""),
                    "AUC": round(float(roc_auc), 4) if j == len(fpr) - 1 else "",
                })
    roc_df = pd.DataFrame(roc_rows)
    return df_combined, roc_df, cm_df, split_idx


def _vals_differ(old_val, new_val, tol=1e-9):
    if old_val is None and (new_val is None or (isinstance(new_val, float) and np.isnan(new_val))):
        return False
    if old_val is None or new_val is None:
        return True
    try:
        o = float(old_val)
        n = float(new_val)
        if np.isnan(o) and np.isnan(n):
            return False
        if np.isnan(o) or np.isnan(n):
            return True
        return abs(o - n) > tol
    except Exception:
        return str(old_val).strip() != str(new_val).strip()


def write_df_to_sheet(ws, df, highlight_mask=None, start_row=1, start_col=1, float_fmt="0.000000"):
    for j, col_name in enumerate(df.columns):
        c = start_col + j
        cell = ws.cell(row=start_row, column=c, value=col_name)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
        if highlight_mask is not None and highlight_mask.get(("header", j), False):
            cell.fill = YELLOW_FILL
        else:
            cell.fill = HEADER_FILL

    for i in range(len(df)):
        r = start_row + 1 + i
        for j, col_name in enumerate(df.columns):
            c = start_col + j
            val = df.iloc[i, j]
            if isinstance(val, (np.floating, float)):
                val = None if np.isnan(val) else float(val)
            elif isinstance(val, (np.integer, int)):
                val = int(val)
            cell = ws.cell(row=r, column=c, value=val)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = THIN_BORDER
            if isinstance(val, float):
                cell.number_format = float_fmt
            if highlight_mask is True or (isinstance(highlight_mask, dict) and highlight_mask.get((i, j), False)):
                cell.fill = YELLOW_FILL

    # Adjust widths cleanly
    for j, col_name in enumerate(df.columns):
        c = start_col + j
        col_letter = get_column_letter(c)
        max_len = max([len(str(col_name))] + [len(str(df.iloc[i, j])) for i in range(min(len(df), 200))])
        cur = ws.column_dimensions[col_letter].width or 0
        ws.column_dimensions[col_letter].width = max(cur, min(max_len + 4, 42))


def replace_sheet_with_df(wb, sheet_name, df, old_df=None, highlight_all=False, float_fmt="0.000000"):
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ws.delete_rows(1, ws.max_row + 10)
    else:
        ws = wb.create_sheet(sheet_name)

    if highlight_all or old_df is None:
        hmask = True
        # Also mark headers yellow when full sheet is newly created/rewritten
        hdict = {("header", j): True for j in range(len(df.columns))}
        for i in range(len(df)):
            for j in range(len(df.columns)):
                hdict[(i, j)] = True
        write_df_to_sheet(ws, df, highlight_mask=hdict, float_fmt=float_fmt)
    else:
        hdict = {}
        old_cols = list(old_df.columns)
        for j, col_name in enumerate(df.columns):
            if j >= len(old_cols) or str(old_cols[j]) != str(col_name):
                hdict[("header", j)] = True
        for i in range(len(df)):
            for j, col_name in enumerate(df.columns):
                if i < len(old_df) and col_name in old_df.columns:
                    old_v = old_df.iloc[i][col_name]
                    new_v = df.iloc[i, j]
                    if _vals_differ(old_v, new_v, tol=1e-6):
                        hdict[(i, j)] = True
                else:
                    hdict[(i, j)] = True
        write_df_to_sheet(ws, df, highlight_mask=hdict, float_fmt=float_fmt)


# ==============================================================================
# PART 1: CROSS-VALIDATION (Inside-Fold Scaling for MLR, Macro Avg, Full Metrics)
# ==============================================================================
def update_kfold_sheets(wb, excel_path):
    print("\n[1/6] Updating K-Fold Cross-Validation sheets...")
    classes = np.array([0, 1, 2])
    skf = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)

    scenarios = [
        ("Unbalanced", "data_after_vif"),
        ("SMOTE-ENC", "SMOTE_ENC_Data"),
    ]
    metric_cols = [
        "Fold", "Accuracy", "Precision", "Recall", "F1 Score", "MCC", "Kappa",
        "Class-Wise Error", "Specificity", "Informedness", "Markedness", "AUC", "Brier Score",
    ]
    summary_cols = [
        "Model", "Best Fold",
        "Best Accuracy", "Best Precision", "Best Recall", "Best F1", "Best MCC", "Best Kappa",
        "Best Class-Wise Error", "Best Specificity", "Best Informedness", "Best Markedness",
        "Best AUC", "Best Brier Score",
        "Mean Accuracy", "Mean Precision", "Mean Recall", "Mean F1", "Mean MCC", "Mean Kappa",
        "Mean Class-Wise Error", "Mean Specificity", "Mean Informedness", "Mean Markedness",
        "Mean AUC", "Mean Brier Score",
    ]

    for tag, src_sheet in scenarios:
        df_raw = pd.read_excel(excel_path, sheet_name=src_sheet)
        X_raw = df_raw.iloc[:, :-1].values
        y_raw = df_raw.iloc[:, -1].values.astype(int)

        factories = {
            "MLR": lambda: Pipeline([("scaler", StandardScaler()), ("clf", LogisticRegression())]),
            "QDA": lambda: QuadraticDiscriminantAnalysis(),
        }

        summary_rows = []
        for model_name, make_model in factories.items():
            fold_rows = []
            for fold_idx, (tr_idx, te_idx) in enumerate(skf.split(X_raw, y_raw), start=1):
                clf = make_model()
                clf.fit(X_raw[tr_idx], y_raw[tr_idx])
                y_pred = clf.predict(X_raw[te_idx])
                y_prob = clf.predict_proba(X_raw[te_idx])
                m = compute_classification_metrics(y_raw[te_idx], y_pred, y_prob, classes=classes)
                fold_rows.append([
                    fold_idx,
                    round(m["Accuracy"], 6),
                    round(m["Precision"], 6),
                    round(m["Recall"], 6),
                    round(m["F1"], 6),
                    round(m["MCC"], 6),
                    round(m["Kappa"], 6),
                    round(m["Class-Wise Error"], 6),
                    round(m["Specificity"], 6),
                    round(m["Informedness"], 6),
                    round(m["Markedness"], 6),
                    round(m["AUC"], 6),
                    round(m["Brier Score"], 6),
                ])
            df_metrics = pd.DataFrame(fold_rows, columns=metric_cols)
            msheet = f"{model_name}_Metrics({tag})"
            old_m = pd.read_excel(excel_path, sheet_name=msheet) if msheet in wb.sheetnames else None
            replace_sheet_with_df(wb, msheet, df_metrics, old_df=old_m, float_fmt="0.000000")

            best_idx = int(df_metrics["Accuracy"].idxmax())
            best_row = df_metrics.loc[best_idx]
            mean_row = df_metrics.mean()
            summary_rows.append([
                model_name,
                int(best_row["Fold"]),
                best_row["Accuracy"], best_row["Precision"], best_row["Recall"], best_row["F1 Score"],
                best_row["MCC"], best_row["Kappa"], best_row["Class-Wise Error"], best_row["Specificity"],
                best_row["Informedness"], best_row["Markedness"], best_row["AUC"], best_row["Brier Score"],
                round(mean_row["Accuracy"], 6), round(mean_row["Precision"], 6), round(mean_row["Recall"], 6),
                round(mean_row["F1 Score"], 6), round(mean_row["MCC"], 6), round(mean_row["Kappa"], 6),
                round(mean_row["Class-Wise Error"], 6), round(mean_row["Specificity"], 6),
                round(mean_row["Informedness"], 6), round(mean_row["Markedness"], 6),
                round(mean_row["AUC"], 6), round(mean_row["Brier Score"], 6),
            ])
            print(f"  {msheet}: Best Fold={int(best_row['Fold'])} | "
                  f"Acc={best_row['Accuracy']:.6f}, PrecM={best_row['Precision']:.6f}, "
                  f"RecM={best_row['Recall']:.6f}, F1M={best_row['F1 Score']:.6f}, "
                  f"Kappa={best_row['Kappa']:.6f}, CWE={best_row['Class-Wise Error']:.6f}, AUC={best_row['AUC']:.6f}")

        df_sum = pd.DataFrame(summary_rows, columns=summary_cols)
        ssheet = f"KFold_Summary({tag})"
        old_s = pd.read_excel(excel_path, sheet_name=ssheet) if ssheet in wb.sheetnames else None
        replace_sheet_with_df(wb, ssheet, df_sum, old_df=old_s, float_fmt="0.000000")


# ==============================================================================
# PART 2: MAIN RESULTS (All 8 Model Sheets)
# ==============================================================================
def update_main_model_sheets(wb):
    print("\n[2/6] Updating all 8 Main Model sheets...")
    model_sheets = [
        "MLR(Unbalanced)", "MLR(Unbalanced) + POA",
        "QDA(Unbalanced)", "QDA(Unbalanced) + POA",
        "MLR(SMOTE-ENC)", "MLR(SMOTE-ENC) + POA",
        "QDA(SMOTE-ENC)", "QDA(SMOTE-ENC) + POA",
    ]

    for sname in model_sheets:
        ws = wb[sname]
        y_real = np.array([ws.cell(r, 1).value for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=int)
        y_pred = np.array([ws.cell(r, 2).value for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=int)
        y_prob = np.array([[ws.cell(r, c).value for c in (3, 4, 5)] for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=float)

        df_combined, roc_df, cm_df, split_idx = build_unified_reports(y_real, y_pred, y_prob)

        # Snapshot existing metrics table J2:V8 (cols 10..22) BEFORE clearing/overwriting
        old_metrics = {}
        for r in range(2, 9):
            for c in range(10, 23):
                old_metrics[(r, c)] = ws.cell(r, c).value

        # Clear J2:V10 and G13:V{max_row} cleanly (never touch cols 1..5 or col >= 23 W!)
        for r in range(2, 11):
            for c in range(10, 23):
                ws.cell(r, c).value = None
                ws.cell(r, c).fill = PatternFill(fill_type=None)
                ws.cell(r, c).border = Border()
        for r in range(13, ws.max_row + 1):
            for c in range(7, 23):
                cell = ws.cell(r, c)
                if cell.value is not None or cell.fill.fill_type is not None:
                    cell.value = None
                    cell.fill = PatternFill(fill_type=None)
                    cell.border = Border()

        # Write 13-column Metrics table at J2:V8 (cols 10..22)
        m_headers = list(df_combined.columns)
        for j, h in enumerate(m_headers):
            c = 10 + j
            cell = ws.cell(2, c, value=h)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = THIN_BORDER
            if _vals_differ(old_metrics.get((2, c)), h):
                cell.fill = YELLOW_FILL
            else:
                cell.fill = HEADER_FILL

        for i in range(len(df_combined)):
            r = 3 + i
            for j in range(len(m_headers)):
                c = 10 + j
                val = df_combined.iloc[i, j]
                if isinstance(val, (np.floating, float)):
                    val = None if np.isnan(val) else float(val)
                cell = ws.cell(r, c, value=val)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = THIN_BORDER
                if isinstance(val, float):
                    cell.number_format = "0.0000"
                if _vals_differ(old_metrics.get((r, c)), val, tol=1e-9):
                    cell.fill = YELLOW_FILL

        # Write Test Confusion Matrix at G13:J17 (label in G13, table at rows 14..17 cols 7..10)
        n_test = len(y_real) - split_idx
        lbl_cell = ws.cell(13, 7, value=f"Test Confusion Matrix (N={n_test})")
        lbl_cell.font = Font(bold=True)
        lbl_cell.fill = YELLOW_FILL

        cm_headers = ["Actual"] + list(cm_df.columns)
        for j, h in enumerate(cm_headers):
            c = 7 + j
            cell = ws.cell(14, c, value=h)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = THIN_BORDER
            cell.fill = YELLOW_FILL

        for i, idx_lbl in enumerate(cm_df.index):
            r = 15 + i
            c0 = ws.cell(r, 7, value=idx_lbl)
            c0.font = Font(bold=True)
            c0.alignment = Alignment(horizontal="center", vertical="center")
            c0.border = THIN_BORDER
            c0.fill = YELLOW_FILL
            for j in range(len(cm_df.columns)):
                c = 8 + j
                cv = int(cm_df.iloc[i, j])
                cell = ws.cell(r, c, value=cv)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = THIN_BORDER
                cell.fill = YELLOW_FILL

        # Write Test ROC Curves at L14:P{14+len(roc_df)}
        roc_lbl = ws.cell(13, 12, value=f"Test OvR ROC Curves (N={n_test})")
        roc_lbl.font = Font(bold=True)
        roc_lbl.fill = YELLOW_FILL

        roc_cols = list(roc_df.columns)
        for j, h in enumerate(roc_cols):
            c = 12 + j
            cell = ws.cell(14, c, value=h)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = THIN_BORDER
            cell.fill = YELLOW_FILL

        for i in range(len(roc_df)):
            r = 15 + i
            for j in range(len(roc_cols)):
                c = 12 + j
                v = roc_df.iloc[i, j]
                if v == "":
                    v = None
                elif isinstance(v, (np.floating, float)):
                    v = float(v)
                elif isinstance(v, (np.integer, int)):
                    v = int(v)
                cell = ws.cell(r, c, value=v)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = THIN_BORDER
                if isinstance(v, float):
                    cell.number_format = "0.0000"
                cell.fill = YELLOW_FILL

        # Set widths for J..V cleanly
        for c in range(7, 23):
            col_l = get_column_letter(c)
            h_len = len(str(ws.cell(2, c).value or ""))
            ws.column_dimensions[col_l].width = max(ws.column_dimensions[col_l].width or 0, max(h_len + 4, 13))

        te_row = df_combined[df_combined["Set"] == "Test"].iloc[0]
        print(f"  {sname}: Test(N={n_test}) Acc={te_row['Accuracy']:.4f}, Prec={te_row['Precision']:.4f}, "
              f"Rec={te_row['Recall']:.4f}, F1={te_row['F1']:.4f}, CWE={te_row['Class-Wise Error']:.4f}, "
              f"AUC={te_row['AUC']:.4f}, BS={te_row['Brier Score']:.4f}")


# ==============================================================================
# PART 3: BRIER SCORE DECOMPOSITION STRICTLY ON TEST PARTITION
# ==============================================================================
def _murphy_brier_decomp_binary(y_true_bin, y_prob, n_bins=10):
    y_true_bin = np.asarray(y_true_bin, dtype=float)
    y_prob = np.clip(np.asarray(y_prob, dtype=float), 0.0, 1.0)
    N = len(y_true_bin)
    o_bar = np.mean(y_true_bin)
    unc = o_bar * (1.0 - o_bar)
    qs = np.linspace(0.0, 1.0, n_bins + 1)
    edges = np.unique(np.quantile(y_prob, qs))
    if len(edges) <= 2:
        p_mean = np.mean(y_prob)
        rel = (p_mean - o_bar) ** 2
        res = 0.0
    else:
        rel = 0.0
        res = 0.0
        for b in range(len(edges) - 1):
            if b == len(edges) - 2:
                mask = (y_prob >= edges[b]) & (y_prob <= edges[b + 1])
            else:
                mask = (y_prob >= edges[b]) & (y_prob < edges[b + 1])
            nb = np.sum(mask)
            if nb == 0:
                continue
            fk = np.mean(y_prob[mask])
            ok = np.mean(y_true_bin[mask])
            rel += (nb / N) * ((fk - ok) ** 2)
            res += (nb / N) * ((ok - o_bar) ** 2)
    brier = float(np.mean((y_prob - y_true_bin) ** 2))
    return brier, float(rel), float(res), float(unc)


def _adaptive_ece(y_true_bin, y_prob, n_bins=15):
    y_true_bin = np.asarray(y_true_bin, dtype=float)
    y_prob = np.clip(np.asarray(y_prob, dtype=float), 0.0, 1.0)
    N = len(y_true_bin)
    order = np.argsort(y_prob)
    y_s = y_true_bin[order]
    p_s = y_prob[order]
    bins = np.array_split(np.arange(N), min(n_bins, N))
    ece = 0.0
    for idx in bins:
        if len(idx) == 0:
            continue
        ece += (len(idx) / N) * abs(np.mean(y_s[idx]) - np.mean(p_s[idx]))
    return float(ece)


def update_brier_sheets(wb):
    print("\n[3/6] Updating Brier_Decomposition sheets (Test phase ONLY)...")
    for tag in ["Unbalanced", "SMOTE-ENC"]:
        models = [f"MLR({tag})", f"MLR({tag}) + POA", f"QDA({tag})", f"QDA({tag}) + POA"]
        rows = []
        for mname in models:
            ws = wb[mname]
            yr = np.array([ws.cell(r, 1).value for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=int)
            pr = np.array([[ws.cell(r, c).value for c in (3, 4, 5)] for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=float)
            sp = int(len(yr) * 0.8)
            yr_te = yr[sp:]
            pr_te = pr[sp:]
            N_te = len(yr_te)

            one_hot = np.eye(3)[yr_te]
            brier_mc = float(np.mean(np.sum((pr_te - one_hot) ** 2, axis=1)))

            rels, ress, uncs, eces = [], [], [], []
            k_metrics = []
            for k in [0, 1, 2]:
                yk = (yr_te == k).astype(int)
                bk, rk, sk, uk = _murphy_brier_decomp_binary(yk, pr_te[:, k])
                ek = _adaptive_ece(yk, pr_te[:, k])
                k_metrics.append((k, bk, rk, sk, uk, ek))
                rels.append(rk); ress.append(sk); uncs.append(uk); eces.append(ek)

            m_rows = [
                ("Evaluation_Phase", "Test Only"),
                ("N", int(N_te)),
                ("Labels", "0,1,2"),
                ("Brier_multiclass", brier_mc),
            ]
            for k, bk, rk, sk, uk, _ in k_metrics:
                m_rows.extend([
                    (f"Brier_decomp_{k}_brier", bk),
                    (f"Brier_decomp_{k}_reliability", rk),
                    (f"Brier_decomp_{k}_resolution", sk),
                    (f"Brier_decomp_{k}_uncertainty", uk),
                ])
            m_rows.extend([
                ("mean_reliability", float(np.mean(rels))),
                ("mean_resolution", float(np.mean(ress))),
                ("mean_uncertainty", float(np.mean(uncs))),
            ])
            for k, _, _, _, _, ek in k_metrics:
                m_rows.append((f"ECE_adaptive_bins_{k}", ek))
            m_rows.append(("Mean_ECE_adaptive", float(np.mean(eces))))

            for no_idx, (met_name, met_val) in enumerate(m_rows, start=1):
                rows.append([mname, no_idx, met_name, met_val])
            print(f"  {mname}: Test N={N_te}, Brier_multiclass={brier_mc:.6f}, Mean_ECE={np.mean(eces):.6f}")

        df_brier = pd.DataFrame(rows, columns=["Model", "No.", "Metric", "Value"])
        replace_sheet_with_df(wb, f"Brier_Decomposition({tag})", df_brier, highlight_all=True, float_fmt="0.00000000")


# ==============================================================================
# PART 4: MULTICLASS FRIEDMAN & PAIRED STATISTICAL T-TEST & ENTROPY (TEST-ONLY)
# ==============================================================================
def _align_unbalanced_to_vif(wb, excel_path):
    df_vif = pd.read_excel(excel_path, sheet_name="data_after_vif")
    df_mlr_u = pd.read_excel(excel_path, sheet_name="Data_after_KFold_MLR(Unbalanced")
    df_qda_u = pd.read_excel(excel_path, sheet_name="Data_after_KFold_QDA(Unbalanced")
    vif_map = {tuple(row): idx for idx, row in enumerate(df_vif.values)}
    inv_mlr = np.argsort([vif_map[tuple(row)] for row in df_mlr_u.values])
    inv_qda = np.argsort([vif_map[tuple(row)] for row in df_qda_u.values])
    return inv_mlr, inv_qda


def _load_model_arrays(wb, sname):
    ws = wb[sname]
    yr = np.array([ws.cell(r, 1).value for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=int)
    yp = np.array([ws.cell(r, 2).value for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=int)
    pr = np.array([[ws.cell(r, c).value for c in (3, 4, 5)] for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=float)
    return yr, yp, pr


def _mc_sample_losses(yr, yp, pr):
    err01 = (yr != yp).astype(float)
    oh = np.eye(3)[yr]
    brier_loss = np.sum((pr - oh) ** 2, axis=1)
    p_true = np.clip(pr[np.arange(len(yr)), yr], 1e-15, 1.0)
    log_loss = -np.log(p_true)
    return {
        "Multiclass Brier Loss": brier_loss,
        "Multiclass Log-Loss": log_loss,
        "Multiclass 0-1 Error": err01,
    }


def _per_class_test_profile(yr, yp, pr):
    sp = int(len(yr) * 0.8)
    yt, ypt, prt = yr[sp:], yp[sp:], pr[sp:]
    classes = [0, 1, 2]
    cm = confusion_matrix(yt, ypt, labels=classes)
    vec = []
    for i, c in enumerate(classes):
        tp = float(cm[i, i])
        fp = float(cm[:, i].sum() - tp)
        fn = float(cm[i, :].sum() - tp)
        tn = float(cm.sum() - (tp + fp + fn))
        prec = tp / (tp + fp) if (tp + fp) > 0 else 0.0
        rec = tp / (tp + fn) if (tp + fn) > 0 else 0.0
        f1 = (2 * prec * rec / (prec + rec)) if (prec + rec) > 0 else 0.0
        spec = tn / (tn + fp) if (tn + fp) > 0 else 0.0
        fpr, tpr, _ = roc_curve((yt == c).astype(int), prt[:, i])
        roc_a = float(auc(fpr, tpr))
        brier_c = float(np.mean((prt[:, i] - (yt == c).astype(float)) ** 2))
        vec.extend([prec, rec, f1, spec, roc_a, 1.0 - brier_c])
    return np.array(vec, dtype=float)


def update_friedman_ttest_entropy_sheets(wb, excel_path):
    print("\n[4/6] Updating Friedman_Stats (Multiclass), Statistical_t-test, and Entropy sheets...")
    inv_mlr_u, inv_qda_u = _align_unbalanced_to_vif(wb, excel_path)

    for tag in ["Unbalanced", "SMOTE-ENC"]:
        names = [f"MLR({tag})", f"MLR({tag}) + POA", f"QDA({tag})", f"QDA({tag}) + POA"]
        arrays = {n: _load_model_arrays(wb, n) for n in names}

        friedman_rows = []
        # 1. Sample-level Multiclass Loss comparisons (4-model omnibus + 3-way subsets)
        if tag == "SMOTE-ENC":
            sp = int(len(arrays[names[0]][0]) * 0.8)  # 4939 -> N_test = 1235 (exact same test order for all 4 models)
            losses_by_model = {n: _mc_sample_losses(arrays[n][0][sp:], arrays[n][1][sp:], arrays[n][2][sp:]) for n in names}
            scope_lbl = f"Holdout Test (N={len(arrays[names[0]][0]) - sp}, aligned)"
            n_samples = len(arrays[names[0]][0]) - sp
        else:
            # Align Unbalanced all-4000 back to data_after_vif order (Fold 1 vs Fold 5 have 0 Test overlap)
            losses_by_model = {}
            for n in names:
                idx = inv_mlr_u if "MLR" in n else inv_qda_u
                yr, yp, pr = arrays[n]
                losses_by_model[n] = _mc_sample_losses(yr[idx], yp[idx], pr[idx])
            scope_lbl = "All Samples Aligned to data_after_vif (N=4000; MLR Test=Fold1 vs QDA Test=Fold5 disjoint)"
            n_samples = 4000

        subsets = [list(names)] + [list(c) for c in combinations(names, 3)]
        for metric_name in ["Multiclass Brier Loss", "Multiclass Log-Loss", "Multiclass 0-1 Error"]:
            for grp in subsets:
                comp_name = " vs ".join(grp)
                vecs = [losses_by_model[m][metric_name] for m in grp]
                stat, pval = friedmanchisquare(*vecs)
                p_str = high_precision_friedman_pvalue_str(stat, pval, len(grp))
                sig = "Significant" if pval < 0.05 else "Not Significant"
                friedman_rows.append([comp_name, scope_lbl, metric_name, n_samples, float(stat), p_str, sig])

        # 2. Per-Class Test Metrics Profile (3 classes x 6 OvR metrics = 18 blocks) strictly on Test Partition
        profiles = {n: _per_class_test_profile(*arrays[n]) for n in names}
        test_n = len(arrays[names[0]][0]) - int(len(arrays[names[0]][0]) * 0.8)
        for grp in subsets:
            comp_name = " vs ".join(grp)
            vecs = [profiles[m] for m in grp]
            stat, pval = friedmanchisquare(*vecs)
            p_str = high_precision_friedman_pvalue_str(stat, pval, len(grp))
            sig = "Significant" if pval < 0.05 else "Not Significant"
            friedman_rows.append([
                comp_name,
                f"Holdout Test Per-Class Multiclass Block (N_test={test_n}, 3 Classes x 6 OvR Metrics = 18 blocks)",
                "Per-Class Test Profile (Precision, Recall, F1, Spec, AUC, 1-Brier)",
                18,
                float(stat),
                p_str,
                sig,
            ])

        df_fr = pd.DataFrame(
            friedman_rows,
            columns=["Comparison", "Evaluation_Scope", "Multiclass_Metric", "N_Samples", "Statistic", "P-Value", "Result (alpha=0.05)"],
        )
        replace_sheet_with_df(wb, f"Friedman_Stats({tag})", df_fr, highlight_all=True, float_fmt="0.000000")
        print(f"  Friedman_Stats({tag}): wrote {len(df_fr)} multiclass Friedman rows (4-model Brier Loss p={df_fr.iloc[0]['P-Value']}, 0-1 Error p={df_fr[df_fr['Multiclass_Metric']=='Multiclass 0-1 Error'].iloc[0]['P-Value']})")

        # Paired t-test strictly on Classification 0-1 Error
        t_rows = []
        for a, b in combinations(names, 2):
            if tag == "SMOTE-ENC":
                sp = int(len(arrays[a][0]) * 0.8)
                e_a = (arrays[a][0][sp:] != arrays[a][1][sp:]).astype(float)
                e_b = (arrays[b][0][sp:] != arrays[b][1][sp:]).astype(float)
                acc_a, acc_b = float(1.0 - np.mean(e_a)), float(1.0 - np.mean(e_b))
                scope_t = f"Holdout Test 0-1 Error (N={len(e_a)})"
                n_t = len(e_a)
            else:
                same_family = (("MLR" in a and "MLR" in b) or ("QDA" in a and "QDA" in b))
                if same_family:
                    sp = int(len(arrays[a][0]) * 0.8)
                    e_a = (arrays[a][0][sp:] != arrays[a][1][sp:]).astype(float)
                    e_b = (arrays[b][0][sp:] != arrays[b][1][sp:]).astype(float)
                    acc_a, acc_b = float(1.0 - np.mean(e_a)), float(1.0 - np.mean(e_b))
                    scope_t = f"Holdout Test 0-1 Error (N={len(e_a)})"
                    n_t = len(e_a)
                else:
                    idx_a = inv_mlr_u if "MLR" in a else inv_qda_u
                    idx_b = inv_mlr_u if "MLR" in b else inv_qda_u
                    e_a = (arrays[a][0][idx_a] != arrays[a][1][idx_a]).astype(float)
                    e_b = (arrays[b][0][idx_b] != arrays[b][1][idx_b]).astype(float)
                    acc_a, acc_b = float(1.0 - np.mean(e_a)), float(1.0 - np.mean(e_b))
                    scope_t = "Sample-Aligned 0-1 Error (N=4000; disjoint Test folds)"
                    n_t = 4000
            t_stat, p_val = ttest_rel(e_a, e_b)
            sig = "Significant" if p_val < 0.05 else "Not Significant"
            t_rows.append([
                f"{a} vs {b}", scope_t, n_t, acc_a, acc_b, acc_b - acc_a, float(t_stat), float(p_val), sig
            ])
        df_tt = pd.DataFrame(
            t_rows,
            columns=["Comparison", "Evaluation_Scope", "N", "Acc_Model_A", "Acc_Model_B", "Acc_Diff (B-A)", "t-statistic", "P-Value", "Result (alpha=0.05)"],
        )
        replace_sheet_with_df(wb, f"Statistical_t-test({tag})", df_tt, highlight_all=True, float_fmt="0.000000")

        # Entropy Uncertainty strictly on Holdout Test Partition
        ent_sum_rows = []
        ent_dict = {}
        for idx_m, mname in enumerate(names):
            yr, yp, pr = arrays[mname]
            sp = int(len(yr) * 0.8)
            pr_te = np.clip(pr[sp:], 1e-12, 1.0)
            pr_te = pr_te / np.sum(pr_te, axis=1, keepdims=True)
            ent_vals = scipy_entropy(pr_te.T, base=np.e)
            ent_sum_rows.append([mname, len(yr) - sp, float(np.mean(ent_vals)), float(np.std(ent_vals))])
            if tag == "SMOTE-ENC":
                if idx_m == 0:
                    ent_dict["y_true_Test"] = yr[sp:]
                ent_dict[f"y_pred_{mname}"] = yp[sp:]
                ent_dict[f"Uncertainty_{mname}"] = ent_vals
            else:
                ent_dict[f"y_true_{mname}"] = yr[sp:]
                ent_dict[f"y_pred_{mname}"] = yp[sp:]
                ent_dict[f"Uncertainty_{mname}"] = ent_vals

        df_ent_sum = pd.DataFrame(ent_sum_rows, columns=["Model", "N_Test", "Mean_Entropy_Uncertainty", "Std_Entropy_Uncertainty"])
        replace_sheet_with_df(wb, f"Entropy_Summary({tag})", df_ent_sum, highlight_all=True, float_fmt="0.000000")
        df_ent_detail = pd.DataFrame(ent_dict)
        replace_sheet_with_df(wb, f"Entropy_Uncertainty({tag})", df_ent_detail, highlight_all=True, float_fmt="0.000000")

    # Remove redundant duplicate untagged Entropy sheets if present
    for dup in ["Entropy_Summary", "Entropy_Uncertainty"]:
        if dup in wb.sheetnames:
            del wb[dup]
            print(f"  Removed redundant duplicate sheet: {dup}")


# ==============================================================================
# PART 5: CAM FOR EACH CATEGORY
# ==============================================================================
def CAM_function(X, y):
    X = np.asarray(X, dtype=float)
    y = np.asarray(y, dtype=float).ravel()
    m = min(len(X), len(y))
    X, y = X[:m, :], y[:m]
    y_std = np.std(y)
    if y_std == 0:
        return np.zeros(X.shape[1], dtype=float)
    y_norm = (y - np.mean(y)) / y_std
    yn2 = np.sum(y_norm ** 2)
    out = []
    for j in range(X.shape[1]):
        x_std = np.std(X[:, j])
        if x_std == 0:
            out.append(0.0)
            continue
        xj = (X[:, j] - np.mean(X[:, j])) / x_std
        cos_xj = np.cos(np.pi * xj)
        den = np.sum(cos_xj ** 2)
        if den == 0 or yn2 == 0:
            out.append(0.0)
        else:
            num = np.sum(y_norm * cos_xj)
            out.append(float((num ** 2) / (den * yn2)))
    return np.array(out, dtype=float)


def update_cam_sheets(wb, excel_path):
    print("\n[5/6] Updating CAM_Sensitivity sheets (Per Category)...")
    scenarios = [
        ("Unbalanced", "Data_after_KFold_MLR(Unbalanced", "Data_after_KFold_QDA(Unbalanced"),
        ("SMOTE-ENC", "Data_after_KFold_MLR(SMOTE-ENC)", "Data_after_KFold_QDA(SMOTE-ENC)"),
    ]
    for tag, s_mlr, s_qda in scenarios:
        df_mlr_x = pd.read_excel(excel_path, sheet_name=s_mlr)
        df_qda_x = pd.read_excel(excel_path, sheet_name=s_qda)
        features = list(df_mlr_x.columns[:-1])
        X_mlr = df_mlr_x.iloc[:, :-1].values
        X_qda = df_qda_x.iloc[:, :-1].values

        models = [f"MLR({tag})", f"MLR({tag}) + POA", f"QDA({tag})", f"QDA({tag}) + POA"]
        model_preds = {}
        for m in models:
            _, yp, _ = _load_model_arrays(wb, m)
            model_preds[m] = yp

        cat_results = {}
        all_rows = []
        for cls in [0, 1, 2]:
            cat_label = f"Class {cls} ({CLASS_NAMES[cls]})"
            cls_scores = {}
            for m in models:
                X_use = X_mlr if "MLR" in m else X_qda
                y_bin = (model_preds[m] == cls).astype(float)
                cls_scores[m] = CAM_function(X_use, y_bin)
            cat_results[cls] = cls_scores
            for f_idx, fname in enumerate(features):
                all_rows.append([cat_label, fname] + [cls_scores[m][f_idx] for m in models])

        # Macro Mean across the 3 categories
        for f_idx, fname in enumerate(features):
            mean_vals = [float(np.mean([cat_results[cls][m][f_idx] for cls in [0, 1, 2]])) for m in models]
            all_rows.append(["Macro Mean (All Categories)", fname] + mean_vals)

        df_cam = pd.DataFrame(all_rows, columns=["Category", "Feature"] + models)
        replace_sheet_with_df(wb, f"CAM_Sensitivity({tag})", df_cam, highlight_all=True, float_fmt="0.000000")
        print(f"  CAM_Sensitivity({tag}): wrote {len(df_cam)} rows (3 categories x {len(features)} features + Macro Mean)")


def main():
    close_excel_file(EXCEL_PATH)
    print(f"Loading workbook: {EXCEL_PATH}")
    wb = openpyxl.load_workbook(EXCEL_PATH)
    fig_imgs_before = len(wb["FIGURES"]._images) if "FIGURES" in wb.sheetnames else 0
    print(f"Images in FIGURES before save: {fig_imgs_before}")

    update_kfold_sheets(wb, EXCEL_PATH)
    update_main_model_sheets(wb)
    update_brier_sheets(wb)
    update_friedman_ttest_entropy_sheets(wb, EXCEL_PATH)
    update_cam_sheets(wb, EXCEL_PATH)

    print(f"\n[6/6] Saving updated workbook to: {EXCEL_PATH}")
    wb.save(EXCEL_PATH)
    print("Saved successfully.")


if __name__ == "__main__":
    main()
