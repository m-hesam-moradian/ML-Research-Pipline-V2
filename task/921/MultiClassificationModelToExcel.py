"""Project copy of ../../MultiClassificationModelToExcel.py for saved development folds.

Retain the existing Excel writer and metric equations. The input is out-of-fold
predictions, so never split this file again or label its final rows as Test.
"""
from pathlib import Path
from zipfile import ZipFile
import re
from tempfile import TemporaryDirectory
from copy import copy
import json
from openpyxl.drawing.image import Image
from openpyxl.utils import get_column_letter
import os
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from sklearn.metrics import confusion_matrix, roc_curve, auc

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

def write_table(df, startrow, startcol, style_key, worksheet, writer, sheet_name):
    """Writes a DataFrame to openpyxl worksheet with borders, formatting, and styled headers."""
    style = header_styles.get(style_key, header_styles["default"])
    thin_border = Border(
        left=Side(style="thin", color="D3D3D3"),
        right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"),
        bottom=Side(style="thin", color="D3D3D3"),
    )

    # 1. Write Header row
    for col_idx, col_name in enumerate(df.columns):
        cell = worksheet.cell(row=startrow + 1, column=startcol + col_idx + 1, value=str(col_name))
        cell.fill = style["fill"]
        cell.font = style["font"]
        cell.alignment = style["alignment"]
        cell.border = style["border"]

    # 2. Write Data rows directly into worksheet
    for r_idx in range(len(df)):
        for c_idx in range(len(df.columns)):
            raw_val = df.iloc[r_idx, c_idx]
            val = None if pd.isna(raw_val) else raw_val
            cell = worksheet.cell(row=startrow + 2 + r_idx, column=startcol + 1 + c_idx, value=val)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
            if isinstance(val, (int, np.integer)):
                cell.number_format = "#,##0"
            elif isinstance(val, (float, np.floating)):
                cell.number_format = "0.0000"

# ==============================================================================
# 4. AUTHENTIC CLASSIFICATION METRIC COMPUTATION (Strictly Aligned with Master PDF)
# ==============================================================================
def compute_classification_metrics(y_true, y_pred, y_prob=None, classes=None):
    """
    Computes exact evaluation metrics strictly matching the master PDF equations:
    1. Accuracy (Eq 1): (TP+TN)/(TP+TN+FP+FN) for Binary | (sum CM_kk)/N for Multi-Class
    2. Precision (Eq 2): TP/(TP+FP) for Binary | (1/K)*sum(Precision_k) for Multi-Class
    3. Recall (Eq 3): TP/(TP+FN) for Binary | (1/K)*sum(Recall_k) for Multi-Class
    4. F1-Score (Eq 4): 2*P*R/(P+R) for Binary | (1/K)*sum(F1_k) for Multi-Class
    5. MCC (Eq 5): 4-cell formula for Binary | Gorodkin multi-class formula for Multi-Class
    6. AUC (Eq 6): Integral TPR d(FPR) for Binary | (1/N)*sum(n_k * AUC_k) for Multi-Class
    7. Class-wise Error (Eq 7): FN/(TP+FN) = 1 - Recall for Binary | (1/K)*sum(FN_k/(TP_k+FN_k)) for Multi-Class
    8. Markedness (Eq 8): TP/(TP+FP) + TN/(TN+FN) - 1 for Binary | (1/K)*sum(PPV_k + NPV_k - 1) for Multi-Class
    9. Informedness (Eq 9): TP/(TP+FN) + TN/(TN+FP) - 1 for Binary | (1/K)*sum(Recall_k + Specificity_k - 1) for Multi-Class
    10. Specificity (Eq 10): TN/(TN+FP) for Binary | (1/K)*sum(TN_k/(TN_k+FP_k)) for Multi-Class
    11. Brier Score (Eq 11): (1/N)*sum((p_i - o_i)^2) in [0, 1] for Binary | (1/N)*sum_i sum_k ((p_ik - o_ik)^2) in [0, 2] for Multi-Class
    12. Kappa (Eq 12): (P_0 - P_e) / (1 - P_e) with P_e = (1/N^2)*sum(p_k * n_k)
    """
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

    p_k = cm.sum(axis=0).astype(float)  # predictions per class
    n_k = cm.sum(axis=1).astype(float)  # ground truth per class

    # Per-class components
    with np.errstate(divide='ignore', invalid='ignore'):
        prec_k = np.where(tp_vec + fp_vec > 0, tp_vec / (tp_vec + fp_vec), 0.0)
        rec_k = np.where(tp_vec + fn_vec > 0, tp_vec / (tp_vec + fn_vec), 0.0)
        f1_k = np.where(prec_k + rec_k > 0, 2.0 * prec_k * rec_k / (prec_k + rec_k), 0.0)
        spec_k = np.where(tn_vec + fp_vec > 0, tn_vec / (tn_vec + fp_vec), 0.0)
        npv_k = np.where(tn_vec + fn_vec > 0, tn_vec / (tn_vec + fn_vec), 0.0)
        marked_k = prec_k + npv_k - 1.0
        inf_k = rec_k + spec_k - 1.0
        cwe_k = np.where(tp_vec + fn_vec > 0, fn_vec / (tp_vec + fn_vec), 0.0)

    # 1. Accuracy (Equation 1)
    acc = float(np.sum(tp_vec) / N)

    # 12. Kappa (Equation 12)
    p0 = acc
    pe = float(np.sum(p_k * n_k) / (N * N))
    raw_kappa = float((p0 - pe) / (1.0 - pe)) if (1.0 - pe) != 0 else 0.0
    kappa = float(np.clip(raw_kappa, -1.0, 1.0))

    # 6. AUC (Equation 6)
    auc_val = np.nan
    if y_prob is not None:
        try:
            p_arr = np.asarray(y_prob)
            if K == 2:
                p_pos = p_arr[:, 1] if p_arr.ndim > 1 and p_arr.shape[1] >= 2 else (p_arr.ravel() if p_arr.ndim <= 2 else p_arr)
                fpr, tpr, _ = roc_curve((np.asarray(y_true) == classes[1]).astype(int), p_pos)
                auc_val = float(auc(fpr, tpr))
            else:
                auc_list = []
                for i, cls in enumerate(classes):
                    y_bin = (np.asarray(y_true) == cls).astype(int)
                    if p_arr.ndim > 1 and i < p_arr.shape[1]:
                        fpr_k, tpr_k, _ = roc_curve(y_bin, p_arr[:, i])
                        auc_list.append(auc(fpr_k, tpr_k))
                if len(auc_list) == K:
                    # Multiclass Equation (6): (1/N) * sum(n_k * AUC_k)
                    auc_val = float(np.sum(n_k * np.array(auc_list)) / N)
        except Exception:
            pass

    if K == 2:
        # ==============================================================
        # BINARY CLASSIFICATION SPECIFIC FORMULAS (Target class = classes[1])
        # ==============================================================
        tp = tp_vec[1]
        tn = tn_vec[1]
        fp = fp_vec[1]
        fn = fn_vec[1]

        # Precision (Eq 2), Recall (Eq 3), F1 (Eq 4)
        prec = float(prec_k[1])
        rec = float(rec_k[1])
        f1 = float(f1_k[1])

        # MCC (Eq 5): ((TP*TN) - (FP*FN)) / sqrt((TP+FP)(TP+FN)(TN+FP)(TN+FN))
        denom_mcc = np.sqrt((tp + fp) * (tp + fn) * (tn + fp) * (tn + fn))
        mcc = float(((tp * tn) - (fp * fn)) / denom_mcc) if denom_mcc > 0 else 0.0

        # Class-wise error rate (Eq 7): FN / (TP + FN) = 1 - Recall
        class_error = float(cwe_k[1])

        # Specificity (Eq 10): TN / (TN + FP)
        spec = float(spec_k[1])

        # Informedness (Eq 9): Recall + Specificity - 1
        inf = float(inf_k[1])

        # Markedness (Eq 8): TP/(TP+FP) + TN/(TN+FN) - 1
        markedness = float(marked_k[1])

        # Brier Score Binary (Eq 11): (1/N)*sum((p_i - o_i)^2) in [0, 1]
        brier = np.nan
        if y_prob is not None:
            try:
                p_arr = np.asarray(y_prob)
                p_pos = p_arr[:, 1] if p_arr.ndim > 1 and p_arr.shape[1] >= 2 else (p_arr.ravel() if p_arr.ndim <= 2 else p_arr)
                o_pos = (np.asarray(y_true) == classes[1]).astype(float)
                brier = float(np.mean((p_pos - o_pos) ** 2))
            except Exception:
                pass

    else:
        # ==============================================================
        # MULTI-CLASS CLASSIFICATION SPECIFIC FORMULAS
        # ==============================================================
        # Macro Precision (Eq 2), Recall (Eq 3), F1 (Eq 4)
        prec = float(np.mean(prec_k))
        rec = float(np.mean(rec_k))
        f1 = float(np.mean(f1_k))

        # Multiclass MCC (Eq 5, Gorodkin formula):
        # (N*sum(C_kk) - sum(p_k*n_k)) / sqrt((N^2 - sum(p_k^2))*(N^2 - sum(n_k^2)))
        num_mcc = (N * np.sum(tp_vec)) - np.sum(p_k * n_k)
        den_mcc = np.sqrt((N**2 - np.sum(p_k**2)) * (N**2 - np.sum(n_k**2)))
        mcc = float(num_mcc / den_mcc) if den_mcc > 0 else 0.0

        # Macro Class-wise Error rate (Eq 7): (1/K)*sum(FN_k / (TP_k + FN_k))
        class_error = float(np.mean(cwe_k))

        # Specificity Macro (Eq 10): (1/K)*sum(TN_k / (TN_k + FP_k))
        spec = float(np.mean(spec_k))

        # Informedness Macro (Eq 9): (1/K)*sum(Recall_k + Specificity_k - 1)
        inf = float(np.mean(inf_k))

        # Macro Markedness (Eq 8): (1/K)*sum(TP_k/(TP_k+FP_k) + TN_k/(TN_k+FN_k) - 1)
        markedness = float(np.mean(marked_k))

        # Multiclass Brier Score (Eq 11): (1/N)*sum_i sum_k ((p_ik - o_ik)^2) in [0, 2]
        brier = np.nan
        if y_prob is not None:
            try:
                p_arr = np.asarray(y_prob)
                one_hot = np.zeros((N, K))
                for i, c in enumerate(classes):
                    one_hot[np.asarray(y_true) == c, i] = 1.0
                brier = float(np.mean(np.sum((p_arr - one_hot) ** 2, axis=1)))
            except Exception:
                pass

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
        "Brier Score": brier
    }


ROOT = Path(__file__).resolve().parent
OUT = ROOT / "output"
SPLITS = ROOT / "data" / "splits"
MODELS = {"HGBC": ["learning_rate", "max_depth", "max_iter"],
          "RFC": ["n_estimators", "max_depth", "min_samples_split"]}
from verify import model_names
MODELS = {name: (MODELS[name.split("_")[0]] if name.partition("_")[2].split("_")[0] not in ("Compact","Shallow","Stumps","WideLeaves","Balanced")
                 else ["max_depth","min_weight_fraction_leaf" if name.startswith("RFC_Balanced") else "min_samples_leaf", "l2_regularization" if name.startswith("HGBC") else "n_estimators"])
          for name in model_names()}
METRICS = {"accuracy": "Accuracy", "precision": "Precision", "recall": "Recall",
           "f1": "F1 Score", "auc": "AUC", "mcc": "MCC"}


def table(sheet, data, row=0, col=0, style="default"):
    write_table(data, row, col, style, sheet, None, sheet.title)


def frame(rows):
    return pd.DataFrame(rows[1:], columns=rows[0])


def report_model(book, model, data, scores):
    sheet_name = model
    worksheet = book.create_sheet(sheet_name)
    writer = None
    values = json.loads((OUT / f"{model}_config.json").read_text())
    assert values["event"] == 0 and values["classes"] == [0, 1]
    params = {name: values["settings"][name] for name in MODELS[model]}
    df_params = pd.DataFrame([(k, "None" if v is None else v) for k,v in params.items()],
                             columns=["parameters", "values"])
    data = data.sort_values("row_id")
    df_value_pred = data[["observed", "predicted", "row_id", "fold", "p_failure"]].copy()
    df_value_pred.columns = ["y_real", "y_pred", "row_id", "Fold", "P(Failure)"]
    y_real, y_pred, prob = (data[k].to_numpy() for k in ("observed","predicted","p_failure"))
    # [CRITICAL WARNING] The exporter uses classes[1] as the event. Data!K9:L10 defines failure as 0.
    pooled = compute_classification_metrics(y_real, y_pred, prob, classes=np.array([1, 0]))
    rows = [{"Set":"Out-of-fold", "N":len(data), **pooled}]
    for part in ("Train", "Validation"):
        group = scores[scores.part == part]
        for name,fn in [("mean",group[list(METRICS)].mean()), ("SD",group[list(METRICS)].std(ddof=1))]:
            rows.append({"Set":part+" "+name, "N":int(group.n.iloc[0]),
                         **{METRICS[k].replace("F1 Score","F1"):v for k,v in fn.items()}})
    df_combined = pd.DataFrame(rows)
    title = model + " | Five-fold cross-validation | Failure = 0"
    params_col = len(df_value_pred.columns) + 1
    metrics_col = params_col + len(df_params.columns) + 1
    total_end_col = metrics_col + len(df_combined.columns)

    worksheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(total_end_col, 16))
    cell = worksheet.cell(row=1, column=1)
    cell.value = title
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.fill = PatternFill(start_color="E1DFFF", end_color="E1DFFF", fill_type="solid")

    # Table 1: Value vs Predict
    write_table(df_value_pred, startrow=1, startcol=0, style_key="value_pred", worksheet=worksheet, writer=writer, sheet_name=sheet_name)

    # Table 2: Model Hyperparameters
    write_table(df_params, startrow=1, startcol=params_col, style_key="params", worksheet=worksheet, writer=writer, sheet_name=sheet_name)

    # Table 3: Summary & Per-Class Metrics Table
    write_table(df_combined, startrow=1, startcol=metrics_col, style_key="metrics", worksheet=worksheet, writer=writer, sheet_name=sheet_name)


    # The test-only confusion matrix and ROC blocks are reserved for locked final models.
    fold_table = scores[["fold","part","n",*METRICS,"TP","FN","FP","TN"]].rename(
        columns={"fold":"Fold","part":"Set","n":"N",**METRICS})
    table(worksheet, fold_table, 9, metrics_col, "metrics")
    table(worksheet, pd.DataFrame([["0","Failure"],["1","No Failure"]],
          columns=["Class","Meaning"]), 9, params_col, "value_pred")
    paired = scores.pivot(index="fold",columns="part",values=["accuracy","f1"])
    gaps = pd.DataFrame({"Fold":paired.index})
    for metric, label in [("accuracy","accuracy"),("f1","F1")]:
        a,b = paired[metric]["Train"].values,paired[metric]["Validation"].values
        gaps["Train "+label] = a
        gaps["CV "+label] = b
        gaps[label+" gap (pp)"] = (a-b)*100
    table(worksheet,gaps,25,metrics_col,"error")
    for row in worksheet.iter_rows(min_row=27,max_row=31,min_col=11,max_col=16):
        for cell in row:
            cell.number_format="0.00" if cell.column in (13,16) else "0.00%"
    for cell in worksheet["E"][2:]:
        cell.number_format = "0.0000000000"
    worksheet.cell(3,total_end_col).number_format = "0.000000000000"
    for i, text in enumerate([
        "Out-of-fold predictions cover development rows only. Each row was predicted once by a model fitted without it.",
        "Train and validation statistics summarize five folds. N is the number of rows per fold. SD uses four degrees of freedom.",
        "Additional metrics in the first row use pooled validation predictions. The test set has not been scored."
    ], 22):
        worksheet.merge_cells(start_row=i, start_column=metrics_col+1,end_row=i,end_column=total_end_col)
        worksheet.cell(i,metrics_col+1,text)
    worksheet.freeze_panes = "C3"
    worksheet.sheet_view.zoomScale = 80
    worksheet.column_dimensions["F"].width = 3
    worksheet.column_dimensions["I"].width = 3


def kfold_summary(metrics_df_dict):
    # From analysis/K_fold/K_Fold_classification.py. Keep every fold, with no best-fold split.
    summary_list = []
    for model_name, m_df in metrics_df_dict.items():
        summary_row = {"Model":model_name, "Folds":len(m_df)}
        for col_name, prefix in [
            ("Accuracy", "Accuracy"),
            ("Precision", "Precision"),
            ("Recall", "Recall"),
            ("F1 Score", "F1"),
            ("AUC", "AUC"), ("MCC", "MCC")
        ]:
            mean_v = float(m_df[col_name].mean())
            std_v = float(m_df[col_name].std(ddof=1))
            summary_row[f"Mean {prefix}"] = mean_v
            summary_row[f"Std {prefix}"] = std_v
            lbl = "F1 Score" if prefix == "F1" else prefix
            summary_row[f"{lbl} (Mean ± SD)"] = f"{mean_v:.4f} ± {std_v:.4f}"
        summary_list.append(summary_row)

    summary_df = pd.DataFrame(summary_list)

    return summary_df


def preserve_source_precision(path, original):
    # openpyxl can shorten a floating-point literal when serializing to XML.
    # Restore only changed numeric cells and verify exact equality on readback.
    saved = load_workbook(path, read_only=True)
    changes = {}
    for r, (a,b) in enumerate(zip(original, saved["Data"].values, strict=True), 1):
        for col, (x,y) in enumerate(zip(a,b,strict=True), 1):
            if x != y:
                assert isinstance(x,(float,int)) and abs(x-y) < 1e-12
                changes[f"{get_column_letter(col)}{r}"] = repr(x)
    saved.close()
    if changes:
        replacement = path.with_suffix(".tmp")
        with ZipFile(path) as base, ZipFile(replacement,"w") as dest:
            for item in base.infolist():
                content = base.read(item)
                if item.filename == "xl/worksheets/sheet1.xml":
                    for ref,val in changes.items():
                        pattern = rb'(<c r="' + ref.encode() + rb'"[^>]*><v>)[^<]+'
                        content,count = re.subn(pattern,lambda m: m[1]+val.encode(),content)
                        assert count == 1
                dest.writestr(item,content)
        os.replace(replacement,path)


def main():
    from verify import verify
    verification = verify()
    source = ROOT / "data/source.xlsx"
    target = ROOT / "Data.xlsx"
    # Preserve any additional project sheets added since the last export.
    owned = {"Train_Data","Test_Data","CV_Folds","Encoding_Mapping","Encoded_Data",
             "KFold_Summary","Run time","Data_Quality","Verification","Flowcharts","Input_Comparison",*MODELS}
    book = load_workbook(target if target.exists() else source)
    original = load_workbook(source,read_only=True)
    raw_rows = list(original["Data"].values)
    assert book.sheetnames[0] == "Data" and list(book["Data"].values) == raw_rows, "Data sheet no longer matches the approved source"
    original.close()
    for tab in owned:
        if tab in book.sheetnames:
            del book[tab]
    raw = book["Data"]
    assert raw["K9"].value == 0 and raw["L9"].value == "Failure"
    headers = [c.value for c in raw[1][:8]]
    raw.freeze_panes = "A2"
    for i, h in enumerate(headers, 1):
        raw.column_dimensions[get_column_letter(i)].width = max(20, len(h)+5)
    raw.column_dimensions["L"].width = 18
    frames = {}
    for name, file in [("Train_Data","train_pool"), ("Test_Data","holdout_test")]:
        subset = pd.read_csv(SPLITS / (file+".csv"),float_precision="round_trip")
        frames[name] = subset
        ws = book.create_sheet(name)
        ws.append(headers+["row_id"])
        for row in subset[headers+["row_id"]].itertuples(index=False,name=None):
            ws.append(row)
        for row in ws:
            for cell in row:
                idx = min(cell.column,8) if cell.column!=9 else 1
                cell._style = copy(raw.cell(min(cell.row,2),idx)._style)
        ws.auto_filter.ref = ws.dimensions
    train = frames["Train_Data"]
    holdout = frames["Test_Data"]
    assert set(train.row_id).isdisjoint(holdout.row_id)
    assert len(train)+len(holdout)==raw.max_row-1
    data = json.loads((OUT/"tables.json").read_text())
    table(book.create_sheet("CV_Folds"), frame(data["SPLIT_AUDIT"]),style="default")
    encoding = json.loads((ROOT/"preprocessing_audit.json").read_text())["folds"]
    levels = encoding[0]["category_levels"]
    assert all(item["category_levels"] == levels for item in encoding)
    enc = book.create_sheet("Encoding_Mapping")
    mapping = pd.DataFrame(np.eye(len(levels),dtype=int),columns=levels)
    mapping.insert(0,"Maintenance_Status",levels)
    table(enc,mapping,style="value_pred")
    table(enc,frame(data["INPUT_VARIABLES"]),6)
    enc["A17"]="Fit scope"
    enc["B17"]="One encoder per training fold. Numeric values unchanged."
    # Display the exact encoded features where each development row served as validation.
    summary = book.create_sheet("KFold_Summary")
    metrics, times, predictions, comparison = {}, [], {}, []
    ablations = []
    for name in MODELS:
        scores = pd.read_csv(OUT/f"{name}_folds.csv",float_precision="round_trip")
        val = scores[scores.part=="Validation"]
        metrics[name] = val.rename(columns=METRICS)
        fit = scores[scores.part=="Train"].set_index("fold")
        held = val.set_index("fold")
        cfg = json.loads((OUT/f"{name}_config.json").read_text())["settings"]
        delta = (fit.accuracy - held.accuracy)*100
        comparison.append([name,fit.accuracy.mean(),held.accuracy.mean(),delta.mean(),
                           delta.max(),fit.f1.mean(),held.f1.mean(),100*(fit.f1-held.f1).mean(),
                           held.accuracy.std(ddof=1),cfg["max_depth"] or "None",cfg["min_samples_leaf"],
                           cfg.get("l2_regularization","—"),cfg.get("n_estimators","—"),cfg.get("min_weight_fraction_leaf","—")])
        times.append(val[["model","fold","seed","fit_s","wall_s","cpu_s","rss_after_fit_mb"]])
        preds = pd.read_csv(OUT/f"{name}_predictions.csv",float_precision="round_trip")
        valid = preds[preds.part=="Validation"].sort_values("row_id")
        assert set(valid.row_id) == set(train.row_id) and len(valid)==len(train)
        family = name.split("_")[0]
        subset = name.split("_")[-1]
        removed = {"NoStatus":"Maintenance status", "NoPID":"Fuzzy PID output", "Neither":"Both"}.get(subset)
        if removed or name in (family, family+"_Balanced"):
            ablations.append([family,"Depth 1 (45%)" if "_Balanced" in name else "Default",
                              removed or "None",fit.accuracy.mean(),val.accuracy.mean(),
                              delta.mean(),val.f1.mean(),val.auc.mean(),int(val.TN.sum()),int(val.FP.sum())])
        predictions[name] = valid
        report_model(book,name,valid,scores)
    folds = predictions["HGBC"][["row_id","fold"]]
    assert folds.reset_index(drop=True).equals(predictions["RFC"][["row_id","fold"]].reset_index(drop=True))
    encoded = train.merge(folds,on="row_id",validate="one_to_one").sort_values("row_id")
    for level in levels:
        encoded["Maintenance_Status_"+level] = (encoded.Maintenance_Status==level).astype(int)
    encoded = encoded[["row_id","fold",*encoding[0]["transformed_features"],"Failure Status"]]
    table(book.create_sheet("Encoded_Data",5),encoded,style="value_pred")
    stats = kfold_summary(metrics)
    compact = [c for c in stats if "±" in c]
    # [CRITICAL WARNING] Gaps compare matched folds. Never manufacture an All
    # metric by averaging train and validation or substitute validation for Test.
    comparison = pd.DataFrame(comparison,columns=["Model","Train accuracy","CV accuracy",
        "Gap (pp)","Max gap (pp)","Train F1","CV F1","F1 gap (pp)","CV accuracy SD",
        "max_depth","min_samples_leaf","l2_regularization","n_estimators","min_weight_fraction_leaf"])
    table(summary,comparison,style="metrics")
    last = len(comparison)+1
    for i in range(2,last+1):
        link = summary.cell(i,1)
        link.hyperlink = "#'"+link.value+"'!A1"
        link.font = Font(color="174A85",underline="single")
        for j in (2,3,6,7,9):
            summary.cell(i,j).number_format="0.00%"
        for j in (4,5,8):
            summary.cell(i,j).number_format='0.00;-0.00;0.00'
    summary["A"+str(last+2)] = "Gap = train minus validation in percentage points. Max gap is the largest signed gap in one fold."
    summary["A"+str(last+3)] = "Five fixed folds. Failure = 0. Original defaults are HGBC and RFC. Stumps use depth 1. Click any model for its fold results."
    summary["A"+str(last+4)] = "No test results. Check how the label was generated before optimization. See Data_Quality."
    table(summary,stats[["Model","Folds",*compact]],last+5,style="metrics")
    table(summary,stats.drop(columns=compact),2*last+7)
    summary["A"+str(3*last+10)] = "Balanced = depth 1 with at least 45% training mass per child. This constrains splits, not the class proportions."
    summary["A"+str(3*last+11)] = "Highlighted for the requested 80–90% range after examining CV. Lower scores do not prove better generalization."
    for row in (2,3):
        for cell in summary[row][:9]:
            cell.fill=PatternFill(fill_type="solid",fgColor="FFFF00")
    summary["A"+str(3*last+12)] = "NoStatus removes maintenance status. NoPID removes fuzzy PID output. Neither removes both. See Input_Comparison."
    summary.freeze_panes = "B2"
    sheet=book.create_sheet("Input_Comparison")
    effects=pd.DataFrame(ablations,columns=["Model","Settings","Removed","Train accuracy","CV accuracy",
                         "Gap (pp)","CV F1","CV AUC","True negatives","False positives"])
    effects["Change (pp)"]=100*(effects["CV accuracy"]-effects.groupby(["Model","Settings"])["CV accuracy"].transform("first"))
    effects=effects.sort_values(["Settings","Model"],kind="stable").reset_index(drop=True)
    table(sheet,effects,style="metrics")
    for row in sheet.iter_rows(min_row=2,max_row=17):
        for j in (4,5,7,8): row[j-1].number_format="0.00%"
        for j in (6,11): row[j-1].number_format="0.00"
    sheet["A19"]="Change = CV accuracy minus the corresponding seven-input accuracy, in percentage points. Gap = training minus CV accuracy."
    sheet["A20"]="Removing PID output sharply reduces validation accuracy. The majority-class reference is 437/800 = 54.625%."
    sheet["A21"]="RFC with the 45% minimum leaf weight and no PID output predicts failure for every validation row when status is retained."
    sheet["A22"]="Scores describe input dependence on these five folds. They do not establish the source of the target or performance on new devices."
    book.move_sheet(sheet,offset=2-book.index(sheet))
    summary.sheet_view.zoomScale = 80
    book.move_sheet(summary,offset=1-book.index(summary))
    book.active = summary
    for tab in book:
        tab.sheet_view.tabSelected = (tab == summary)
    time_sheet = book.create_sheet("Run time")
    table(time_sheet,frame(data["ENVIRONMENT"]))
    table(time_sheet,pd.concat(times,ignore_index=True).astype({"seed":int}),10,style="error")
    for row in time_sheet.iter_rows(min_row=12,max_row=time_sheet.max_row,min_col=4,max_col=7):
        for cell in row:cell.number_format="0.000000"
    quality = book.create_sheet("Data_Quality")
    table(quality,frame(data["DATA_QUALITY"]))
    table(quality,frame(data["PROVENANCE"]),12,style="error")
    quality["A21"]="Development data only. Failure (0) occurs exactly when Fuzzy_PID_Output ≥ 0.70 and Maintenance_Status is Normal or Warning."
    quality["A22"]="This rule matches all 800 development rows. Check how the original labels were generated."
    checks = book.create_sheet("Verification")
    table(checks,pd.DataFrame({"Verification report":verification.splitlines()}))
    charts = book.create_sheet("Flowcharts")
    for col,filename in [("A","main.png"),("O","flowchart.png")]:
        img = Image(ROOT / filename)
        img.width,img.height = 840,1188
        charts.add_image(img,col+"1")
    charts.sheet_view.zoomScale=65
    charts.sheet_view.showGridLines=False
    charts.print_area="A1:AC62"
    charts.page_setup.orientation="landscape"
    for ws in book:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1 if ws.max_row < 100 else 0
        if ws.max_row >= 100:
            ws.print_title_rows = "1:2" if ws.title in MODELS else "1:1"
        if ws.title in ("Data","Flowcharts"):
            continue
        if not ws.freeze_panes:
            ws.freeze_panes="A2"
        for cells in ws.iter_cols(max_row=min(ws.max_row,50)):
            c=cells[0].column
            if ws.title in MODELS and c in (6,9):
                continue
            limit=120 if ws==checks else 60 if ws==enc or ws==time_sheet else 32
            lengths=[len(str(x.value)) for x in cells if isinstance(x.value,str)
                     and not (ws.title in MODELS and x.row in (1,22,23,24))
                     and not (ws==summary and x.row in (last+2,last+3,last+4)) and not (ws==quality and x.row>=21)]
            ws.column_dimensions[get_column_letter(c)].width=min(limit,max(13,max(lengths,default=0)+5))
        if ws in (checks,time_sheet):
            for row in ws:
                for cell in row:
                    if isinstance(cell.value,str) and len(cell.value)>55:
                        cell.alignment=Alignment(wrap_text=True,vertical="center",horizontal="left")
                        ws.row_dimensions[cell.row].height=36
    summary.column_dimensions["A"].width=32
    summary.column_dimensions["N"].width=31
    for model in MODELS:
        sheet = book[model]
        sheet.column_dimensions["E"].width = 18
        sheet.column_dimensions["W"].width = 20
    for tab in ("Train_Data", "Test_Data", "Encoded_Data"):
        ws = book[tab]
        for cell in ws[1]:
            if cell.value in headers[:5]:
                ws.column_dimensions[cell.column_letter].width= max(21,len(cell.value)+4)
    # Keep the source workbook intact. Validate before publishing the assembled copy.
    with TemporaryDirectory(dir=ROOT) as folder:
        temp = Path(folder)/target.name
        book.save(temp)
        preserve_source_precision(temp, raw_rows)
        check = load_workbook(temp,read_only=True)
        assert list(check["Data"].values) == raw_rows
        for name, valid in predictions.items():
            rows = list(check[name].iter_rows(min_row=3,max_col=5,values_only=True))
            assert len(rows)==len(train)
            np.testing.assert_allclose(rows,valid[["observed","predicted","row_id","fold","p_failure"]].values,
                                       rtol=1e-13,atol=1e-15)
        assert check["Data"].max_row==1001 and check["Test_Data"].max_row==201
        check.close()
        os.replace(temp,target)
    print("Saved",target,book.sheetnames)


if __name__ == "__main__":
    main()
