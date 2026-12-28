"""Step 05 — One-Time Full-Development Refit (97,736 rows), Single-Pass Locked Holdout (24,435 rows),
Template-Exact Pastel Excel Export, and 1e-12 Reconciliation Audit for Project 1069.
"""
from __future__ import annotations

import json
import os
import platform
import time
import warnings
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from sklearn.ensemble import AdaBoostClassifier
from sklearn.exceptions import ConvergenceWarning
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import (
    accuracy_score,
    cohen_kappa_score,
    confusion_matrix,
    f1_score,
    matthews_corrcoef,
    precision_score,
    recall_score,
    roc_auc_score,
)
from sklearn.preprocessing import LabelEncoder, StandardScaler
from sklearn.tree import DecisionTreeClassifier
from statsmodels.stats.outliers_influence import variance_inflation_factor

warnings.filterwarnings("ignore", category=ConvergenceWarning)
warnings.filterwarnings("ignore", category=UserWarning)

ROOT = Path(__file__).resolve().parent
SPLITS_DIR = ROOT / "data" / "splits"
OUT_DIR = ROOT / "output"
HOLDOUT_PREDS_DIR = OUT_DIR / "holdout_preds"
DATA_XLSX = ROOT / "Data.xlsx"
STATE_JSON = ROOT / "research_state.json"
DEVIATIONS_MD = ROOT / "deviations_and_decisions.md"

EXCLUDED_COLS = ["FlowID", "SrcAddr", "DstAddr", "Protocol"]
TARGET_COL = "Qos Status"
VIF_THRESHOLD = 5.0
SEED = 42

THIN_BLACK = Border(
    left=Side(style="thin", color="000000"),
    right=Side(style="thin", color="000000"),
    top=Side(style="thin", color="000000"),
    bottom=Side(style="thin", color="000000"),
)
THIN_GRAY = Border(
    left=Side(style="thin", color="D3D3D3"),
    right=Side(style="thin", color="D3D3D3"),
    top=Side(style="thin", color="D3D3D3"),
    bottom=Side(style="thin", color="D3D3D3"),
)


def pfill(hex_code: str) -> PatternFill:
    return PatternFill("solid", start_color=hex_code, end_color=hex_code)


def put(ws, r, c, val, bg=None, bold=False, fmt=None, align="center", header=False):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = Font(name="Calibri", size=10, bold=bold, color="000000")
    cell.alignment = Alignment(horizontal=align, vertical="center")
    cell.border = THIN_BLACK if header else THIN_GRAY
    if bg:
        cell.fill = pfill(bg)
    if fmt and isinstance(val, (int, float)):
        cell.number_format = fmt
    return cell


def iterative_vif_select(X_df: pd.DataFrame, threshold: float = 5.0) -> tuple[list[str], list[dict]]:
    cols = list(X_df.columns)
    steps = []
    step_num = 1
    while len(cols) > 1:
        X_mat = X_df[cols].to_numpy(dtype=float)
        std = X_mat.std(axis=0)
        zero_var = [cols[i] for i, s in enumerate(std) if s == 0]
        if zero_var:
            d = zero_var[0]
            cols.remove(d)
            steps.append({"Step": step_num, "Dropped": d, "VIF": float("inf"), "Reason": "Zero variance"})
            step_num += 1
            continue
        Xs = (X_mat - X_mat.mean(axis=0)) / std
        corr = np.corrcoef(Xs, rowvar=False)
        try:
            inv_corr = np.linalg.inv(corr)
            vifs = np.diag(inv_corr)
            if np.any(vifs < 0) or np.any(~np.isfinite(vifs)):
                raise np.linalg.LinAlgError("Unstable inverse")
        except np.linalg.LinAlgError:
            vifs = np.array([
                variance_inflation_factor(Xs, i) if np.isfinite(variance_inflation_factor(Xs, i)) else 1e12
                for i in range(len(cols))
            ])
        max_idx = int(np.argmax(vifs))
        max_vif = float(vifs[max_idx])
        if max_vif <= threshold:
            break
        d = cols[max_idx]
        cols.remove(d)
        steps.append({"Step": step_num, "Dropped": d, "VIF": max_vif, "Reason": f"VIF > {threshold}"})
        step_num += 1
    return cols, steps


def multiclass_brier(y_true: np.ndarray, probs: np.ndarray, n_classes: int) -> float:
    y_oh = np.eye(n_classes, dtype=float)[y_true]
    return float(np.mean(np.sum((probs - y_oh) ** 2, axis=1)))


def full_metrics(y_true: np.ndarray, y_pred: np.ndarray, probs: np.ndarray, n_classes: int) -> dict[str, float]:
    acc = float(accuracy_score(y_true, y_pred))
    prec = float(precision_score(y_true, y_pred, average="macro", zero_division=0))
    rec = float(recall_score(y_true, y_pred, average="macro", zero_division=0))
    f1 = float(f1_score(y_true, y_pred, average="macro", zero_division=0))
    kappa = float(cohen_kappa_score(y_true, y_pred))
    mcc = float(matthews_corrcoef(y_true, y_pred))
    # OvR per-class accuracy & mean class-wise error
    cls_accs = [float(accuracy_score((y_true == k).astype(int), (y_pred == k).astype(int))) for k in range(n_classes)]
    cwe = float(1.0 - np.mean(cls_accs))
    auc = float(roc_auc_score(y_true, probs, multi_class="ovr", average="macro"))
    brier = multiclass_brier(y_true, probs, n_classes)
    return {
        "N": int(len(y_true)),
        "Accuracy": acc,
        "Precision": prec,
        "Recall": rec,
        "F1": f1,
        "Kappa": kappa,
        "ClassWiseError": cwe,
        "MCC": mcc,
        "AUC_OvR": auc,
        "Brier": brier,
    }


def main() -> None:
    t_total = time.perf_counter()
    HOLDOUT_PREDS_DIR.mkdir(parents=True, exist_ok=True)

    print("1. Loading locked Step 4 hyperparameters...", flush=True)
    opt_summaries = {}
    for rid in ["MLR_MAOA", "MLR_SDOA", "ADAC_MAOA", "ADAC_SDOA"]:
        opt_summaries[rid] = json.loads((OUT_DIR / f"{rid}_summary.json").read_text(encoding="utf-8"))

    model_defs = [
        ("MLR", "MLR", "Baseline", {"C": 1.0, "tol": 1e-4, "max_iter": 100}, True),
        ("MLR_MAOA", "MLR", "Hybrid (MAOA)", opt_summaries["MLR_MAOA"]["best_params"], True),
        ("MLR_SDOA", "MLR", "Hybrid (SDOA)", opt_summaries["MLR_SDOA"]["best_params"], True),
        ("ADAC", "ADAC", "Baseline", {"n_estimators": 50, "learning_rate": 1.0, "estimator__max_depth": 1}, False),
        ("ADAC_MAOA", "ADAC", "Hybrid (MAOA)", opt_summaries["ADAC_MAOA"]["best_params"], False),
        ("ADAC_SDOA", "ADAC", "Hybrid (SDOA)", opt_summaries["ADAC_SDOA"]["best_params"], False),
    ]

    print("2. Loading 100% Train_Full (97,736) & UNLOCKING Test_Locked (24,435) for SINGLE-PASS evaluation...", flush=True)
    train_full = pd.read_csv(SPLITS_DIR / "train_full.csv")
    test_locked = pd.read_csv(SPLITS_DIR / "test_locked.csv")
    feature_cols = [c for c in train_full.columns if c not in EXCLUDED_COLS and c != TARGET_COL]

    le = LabelEncoder()
    y_train = le.fit_transform(train_full[TARGET_COL].astype(str))
    y_test = le.transform(test_locked[TARGET_COL].astype(str))
    classes = list(le.classes_)
    n_classes = len(classes)

    # Fit VIF strictly on 100% Train_Full
    kept_cols, vif_steps = iterative_vif_select(train_full[feature_cols], threshold=VIF_THRESHOLD)
    print(f"   Full-Dev VIF (<=5): kept {len(kept_cols)}/{len(feature_cols)} features: {kept_cols}", flush=True)

    X_tr_raw = train_full[kept_cols].to_numpy(dtype=float)
    X_te_raw = test_locked[kept_cols].to_numpy(dtype=float)

    sc = StandardScaler()
    X_tr_sc = sc.fit_transform(X_tr_raw)
    X_te_sc = sc.transform(X_te_raw)

    y_all = np.concatenate([y_train, y_test])
    holdout_rows = []
    runtime_rows = []
    per_model_results = {}

    print("3. Refitting 6 locked models on 100% Train_Full & single-pass Test evaluation...", flush=True)
    for m_id, m_family, m_role, params, needs_scale in model_defs:
        Xtr = X_tr_sc if needs_scale else X_tr_raw
        Xte = X_te_sc if needs_scale else X_te_raw

        if m_family == "MLR":
            est = LogisticRegression(
                C=float(params["C"]),
                tol=float(params["tol"]),
                max_iter=int(params["max_iter"]),
                random_state=SEED,
            )
        else:
            est = AdaBoostClassifier(
                estimator=DecisionTreeClassifier(max_depth=int(params["estimator__max_depth"]), random_state=SEED),
                n_estimators=int(params["n_estimators"]),
                learning_rate=float(params["learning_rate"]),
                random_state=SEED,
            )

        t0 = time.perf_counter()
        est.fit(Xtr, y_train)
        fit_s = time.perf_counter() - t0

        t1 = time.perf_counter()
        te_pred = est.predict(Xte)
        te_prob = est.predict_proba(Xte)
        pred_te_s = time.perf_counter() - t1

        tr_pred = est.predict(Xtr)
        tr_prob = est.predict_proba(Xtr)

        all_pred = np.concatenate([tr_pred, te_pred])
        all_prob = np.concatenate([tr_prob, te_prob], axis=0)

        m_tr = full_metrics(y_train, tr_pred, tr_prob, n_classes)
        m_te = full_metrics(y_test, te_pred, te_prob, n_classes)
        m_all = full_metrics(y_all, all_pred, all_prob, n_classes)
        cm_te = confusion_matrix(y_test, te_pred, labels=list(range(n_classes)))

        # Save complete row-aligned holdout predictions CSV
        pred_df = pd.DataFrame({
            "FlowID": test_locked["FlowID"].to_numpy(),
            "y_true": y_test,
            "y_pred": te_pred,
        })
        for k_i in range(n_classes):
            pred_df[f"prob_{k_i}"] = te_prob[:, k_i]
        pred_df.to_csv(HOLDOUT_PREDS_DIR / f"{m_id}.csv", index=False)

        opt_wall = opt_summaries[m_id]["total_elapsed_s"] if m_id in opt_summaries else 0.0
        runtime_rows.append({
            "Model": m_id,
            "Role": m_role,
            "Step4_Opt_Wall_s": opt_wall,
            "FullDev_Fit_s": fit_s,
            "Holdout_Predict_s": pred_te_s,
            "Total_s": opt_wall + fit_s + pred_te_s,
        })

        for part, md in [("All", m_all), ("Train", m_tr), ("Test", m_te)]:
            holdout_rows.append({"Model": m_id, "Role": m_role, "Partition": part, **md})

        per_model_results[m_id] = {
            "family": m_family, "role": m_role, "params": params,
            "needs_scale": needs_scale, "metrics": {"All": m_all, "Train": m_tr, "Test": m_te},
            "cm_test": cm_te, "fit_s": fit_s, "pred_te_s": pred_te_s,
            "te_pred": te_pred, "te_prob": te_prob,
        }
        print(f"   [{m_id:10s}] Train Acc={m_tr['Accuracy']:.4f} | Test Acc={m_te['Accuracy']:.4f} | Test F1={m_te['F1']:.4f} | Test Rec={m_te['Recall']:.4f} | AUC={m_te['AUC_OvR']:.4f} | Brier={m_te['Brier']:.4f} | fit={fit_s:.2f}s", flush=True)

    # Save master summary JSON for Step 6
    step5_summary = {
        "kept_features_full_dev": kept_cols,
        "vif_steps": vif_steps,
        "classes": classes,
        "n_train": int(len(y_train)),
        "n_test": int(len(y_test)),
        "hardware": {
            "platform": platform.platform(),
            "processor": platform.processor(),
            "python": platform.python_version(),
            "cpu_count": os.cpu_count(),
        },
        "models": {
            k: {
                "family": v["family"], "role": v["role"], "params": v["params"],
                "metrics": v["metrics"], "cm_test": v["cm_test"].tolist(),
                "fit_s": v["fit_s"], "pred_te_s": v["pred_te_s"],
            }
            for k, v in per_model_results.items()
        },
    }
    (OUT_DIR / "step05_summary.json").write_text(json.dumps(step5_summary, indent=2), encoding="utf-8")

    # 4. Write pastel template-exact sheets directly via openpyxl
    print("4. Writing Step 5 pastel sheets to Data.xlsx...", flush=True)
    wb = load_workbook(DATA_XLSX)

    for sname in ["Full_Dev_VIF", "Holdout_Test", "Run time", "Verification"] + [f"Final_{m}" for m in per_model_results]:
        if sname in wb.sheetnames:
            del wb[sname]

    # Full_Dev_VIF
    ws_vif = wb.create_sheet("Full_Dev_VIF")
    put(ws_vif, 1, 1, "Full-Development VIF Feature Selection (Train_Full = 97,736 rows, threshold = 5.0)", bg="E1DFFF", bold=True, header=True)
    ws_vif.merge_cells("A1:D1")
    for c_i, h in enumerate(["Step", "Dropped Feature", "VIF", "Reason"], 1):
        put(ws_vif, 2, c_i, h, bg="EBF1DE", bold=True, header=True)
    for r_i, s in enumerate(vif_steps, 3):
        put(ws_vif, r_i, 1, s["Step"])
        put(ws_vif, r_i, 2, s["Dropped"], align="left")
        put(ws_vif, r_i, 3, s["VIF"], fmt="0.00")
        put(ws_vif, r_i, 4, s["Reason"], align="left")
    put(ws_vif, len(vif_steps) + 4, 1, "Kept Features:", bg="F2DCDB", bold=True, header=True)
    put(ws_vif, len(vif_steps) + 4, 2, ", ".join(kept_cols), bg="FFFFFF", align="left")
    ws_vif.merge_cells(start_row=len(vif_steps) + 4, start_column=2, end_row=len(vif_steps) + 4, end_column=4)

    # Holdout_Test master table
    ws_ht = wb.create_sheet("Holdout_Test")
    ws_ht.merge_cells("A1:M1")
    put(ws_ht, 1, 1, "Locked Holdout Single-Pass Evaluation & Full-Development Refit (All=122,171 | Train=97,736 | Test=24,435)", bg="E1DFFF", bold=True, header=True)
    ht_cols = ["Model", "Role", "Partition", "N", "Accuracy", "Precision", "Recall", "F1", "Kappa", "ClassWiseError", "MCC", "AUC_OvR", "Brier"]
    for c_i, h in enumerate(ht_cols, 1):
        put(ws_ht, 2, c_i, h, bg="EBF1DE", bold=True, header=True)
    for r_i, row in enumerate(holdout_rows, 3):
        bg_row = "FCE4D6" if row["Partition"] == "Test" else ("D9E1F2" if row["Partition"] == "Train" else "FFFFFF")
        for c_i, h in enumerate(ht_cols, 1):
            fmt = "0.0000" if c_i >= 5 else None
            put(ws_ht, r_i, c_i, row[h], bg=bg_row, bold=(row["Partition"] == "Test" and c_i in (1, 5, 8)), fmt=fmt)

    # Run time sheet
    ws_rt = wb.create_sheet("Run time")
    ws_rt.merge_cells("A1:F1")
    put(ws_rt, 1, 1, "Measured Runtimes & Actual Hardware Specifications (Zero Estimates)", bg="E1DFFF", bold=True, header=True)
    hw = step5_summary["hardware"]
    for idx_h, (k, v) in enumerate([("Platform", hw["platform"]), ("Processor", hw["processor"]), ("Python", hw["python"]), ("CPU Cores", hw["cpu_count"])], 2):
        put(ws_rt, idx_h, 1, k, bg="F2DCDB", bold=True, align="left")
        put(ws_rt, idx_h, 2, str(v), bg="FFFFFF", align="left")
    rt_cols = ["Model", "Role", "Step4_Opt_Wall_s", "FullDev_Fit_s", "Holdout_Predict_s", "Total_s"]
    for c_i, h in enumerate(rt_cols, 1):
        put(ws_rt, 7, c_i, h, bg="EBF1DE", bold=True, header=True)
    for r_i, row in enumerate(runtime_rows, 8):
        for c_i, h in enumerate(rt_cols, 1):
            put(ws_rt, r_i, c_i, row[h], bg="FFFFFF", fmt="0.000" if c_i >= 3 else None)

    # Individual Final_<Model> pastel sheets (side-by-side layout matching Sample_Data.xlsx)
    display_n = 2000
    for m_id, info in per_model_results.items():
        ws = wb.create_sheet(f"Final_{m_id}")
        ws.merge_cells("A1:W1")
        put(ws, 1, 1, f"{m_id} | Full-Dev Refit (97,736) & Locked Holdout Test (24,435) | All metrics on 100% of rows (display capped at {display_n} Test rows)", bg="E1DFFF", bold=True, header=True)

        # A2:E* Predictions display sample (#C5D9F1)
        for c_i, h in enumerate(["y_real", "y_pred", "FlowID", "MaxProb", "Correct"], 1):
            put(ws, 2, c_i, h, bg="C5D9F1", bold=True, header=True)
        for r_off in range(min(display_n, len(y_test))):
            yt_i = int(y_test[r_off])
            yp_i = int(info["te_pred"][r_off])
            ws.cell(row=3 + r_off, column=1, value=yt_i)
            ws.cell(row=3 + r_off, column=2, value=yp_i)
            ws.cell(row=3 + r_off, column=3, value=int(test_locked["FlowID"].iloc[r_off]))
            ws.cell(row=3 + r_off, column=4, value=float(np.max(info["te_prob"][r_off])))
            ws.cell(row=3 + r_off, column=5, value=1 if yt_i == yp_i else 0)

        # G2:H* Parameters & Class Legend (#F2DCDB)
        put(ws, 2, 7, "parameters", bg="F2DCDB", bold=True, header=True)
        put(ws, 2, 8, "values", bg="F2DCDB", bold=True, header=True)
        rp = 3
        for pk, pv in info["params"].items():
            put(ws, rp, 7, pk, bg="F2DCDB", align="left")
            put(ws, rp, 8, pv, bg="FFFFFF")
            rp += 1
        put(ws, rp, 7, "fit_time_s", bg="F2DCDB", align="left")
        put(ws, rp, 8, info["fit_s"], bg="FFFFFF", fmt="0.000")
        put(ws, rp + 1, 7, "predict_test_s", bg="F2DCDB", align="left")
        put(ws, rp + 1, 8, info["pred_te_s"], bg="FFFFFF", fmt="0.000")

        put(ws, 10, 7, "Class", bg="F2DCDB", bold=True, header=True)
        put(ws, 10, 8, "Meaning", bg="F2DCDB", bold=True, header=True)
        for ci, lbl in enumerate(classes):
            put(ws, 11 + ci, 7, ci, bg="FFFFFF")
            put(ws, 11 + ci, 8, lbl, bg="FFFFFF", align="left")

        # J2:S5 Metrics Summary (#EBF1DE)
        m_headers = ["Set", "N", "Accuracy", "Precision", "Recall", "F1", "Kappa", "ClassWiseErr", "MCC", "AUC_OvR", "Brier"]
        for off, h in enumerate(m_headers):
            put(ws, 2, 10 + off, h, bg="EBF1DE", bold=True, header=True)
        for r_off, part in enumerate(["All", "Train", "Test"], 3):
            md = info["metrics"][part]
            bg_p = "FCE4D6" if part == "Test" else ("D9E1F2" if part == "Train" else "FFFFFF")
            put(ws, r_off, 10, part, bg=bg_p, bold=True)
            put(ws, r_off, 11, md["N"], bg=bg_p)
            for c_off, k in enumerate(["Accuracy", "Precision", "Recall", "F1", "Kappa", "ClassWiseError", "MCC", "AUC_OvR", "Brier"], 12):
                put(ws, r_off, c_off, md[k], bg=bg_p, fmt="0.0000")

        # J8:P14 Test-Only Confusion Matrix (strictly N_test = 24,435)
        put(ws, 8, 10, "Test-Only Confusion Matrix (N=24,435)", bg="DCE6F1", bold=True, header=True)
        ws.merge_cells("J8:O8")
        put(ws, 9, 10, "True \\ Pred", bg="DCE6F1", bold=True, header=True)
        for j_i, cl in enumerate(classes):
            put(ws, 9, 11 + j_i, f"Pred {j_i}", bg="DCE6F1", bold=True, header=True)
        cm = info["cm_test"]
        for i_r in range(n_classes):
            put(ws, 10 + i_r, 10, f"True {i_r} ({classes[i_r].split()[0]})", bg="DCE6F1", bold=True, align="left")
            for j_c in range(n_classes):
                put(ws, 10 + i_r, 11 + j_c, int(cm[i_r, j_c]), bg="E2EFDA" if i_r == j_c else "FFFFFF")

        # J17:O22 Per-Class OvR Accuracy vs Recall
        for off, h in enumerate(["Class", "Label", "Support", "OvR Acc", "Recall", "F1"], 0):
            put(ws, 17, 10 + off, h, bg="FFF2CC", bold=True, header=True)
        for k_i, lbl in enumerate(classes):
            sup = int(np.sum(y_test == k_i))
            ovr_acc = float(accuracy_score((y_test == k_i).astype(int), (info["te_pred"] == k_i).astype(int)))
            c_rec = float(recall_score((y_test == k_i).astype(int), (info["te_pred"] == k_i).astype(int), zero_division=0))
            c_f1 = float(f1_score((y_test == k_i).astype(int), (info["te_pred"] == k_i).astype(int), zero_division=0))
            put(ws, 18 + k_i, 10, k_i, bg="FFFFFF")
            put(ws, 18 + k_i, 11, lbl, bg="FFFFFF", align="left")
            put(ws, 18 + k_i, 12, sup, bg="FFFFFF")
            put(ws, 18 + k_i, 13, ovr_acc, bg="FFFFFF", fmt="0.0000")
            put(ws, 18 + k_i, 14, c_rec, bg="FFFFFF", fmt="0.0000")
            put(ws, 18 + k_i, 15, c_f1, bg="FFFFFF", fmt="0.0000")

        for col_i in range(1, 22):
            ws.column_dimensions[get_column_letter(col_i)].width = 14 if col_i >= 10 else (20 if col_i in (7, 8) else 10)
        ws.column_dimensions["F"].width = 3
        ws.column_dimensions["I"].width = 3

    # 5. Verification sheet (1e-12 independent reconciliation against saved holdout CSVs)
    ws_ver = wb.create_sheet("Verification")
    ws_ver.merge_cells("A1:F1")
    put(ws_ver, 1, 1, "Independent 1e-12 Reconciliation Audit (Holdout CSVs vs Reported Metrics)", bg="E1DFFF", bold=True, header=True)
    for c_i, h in enumerate(["Model", "Metric", "Saved_CSV_Val", "Reported_Val", "Abs_Diff", "Status"], 1):
        put(ws_ver, 2, c_i, h, bg="EBF1DE", bold=True, header=True)
    vr = 3
    all_pass = True
    for m_id, info in per_model_results.items():
        pdf = pd.read_csv(HOLDOUT_PREDS_DIR / f"{m_id}.csv")
        yt_c = pdf["y_true"].to_numpy()
        yp_c = pdf["y_pred"].to_numpy()
        pr_c = pdf[[f"prob_{k}" for k in range(n_classes)]].to_numpy()
        recomp = full_metrics(yt_c, yp_c, pr_c, n_classes)
        cm_diag_acc = float(np.trace(info["cm_test"]) / np.sum(info["cm_test"]))
        checks = [
            ("Accuracy", recomp["Accuracy"], info["metrics"]["Test"]["Accuracy"]),
            ("CM_Diag_Acc", cm_diag_acc, info["metrics"]["Test"]["Accuracy"]),
            ("Precision", recomp["Precision"], info["metrics"]["Test"]["Precision"]),
            ("Recall", recomp["Recall"], info["metrics"]["Test"]["Recall"]),
            ("F1", recomp["F1"], info["metrics"]["Test"]["F1"]),
            ("Kappa", recomp["Kappa"], info["metrics"]["Test"]["Kappa"]),
            ("MCC", recomp["MCC"], info["metrics"]["Test"]["MCC"]),
            ("AUC_OvR", recomp["AUC_OvR"], info["metrics"]["Test"]["AUC_OvR"]),
            ("Brier", recomp["Brier"], info["metrics"]["Test"]["Brier"]),
        ]
        for met_name, v1, v2 in checks:
            diff = abs(v1 - v2)
            ok = diff <= 1e-12
            if not ok:
                all_pass = False
            put(ws_ver, vr, 1, m_id)
            put(ws_ver, vr, 2, met_name)
            put(ws_ver, vr, 3, v1, fmt="0.000000000000")
            put(ws_ver, vr, 4, v2, fmt="0.000000000000")
            put(ws_ver, vr, 5, diff, fmt="0.00E+00")
            put(ws_ver, vr, 6, "PASS" if ok else "FAIL", bg="C6EFCE" if ok else "FFC7CE", bold=True)
            vr += 1

    for ws_tmp in (ws_vif, ws_ht, ws_rt, ws_ver):
        for col in ws_tmp.columns:
            w = max(len(str(cell.value or "")) for cell in col) + 4
            ws_tmp.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 12), 48)

    wb.save(DATA_XLSX)

    # Append Step 5 log & update state
    with DEVIATIONS_MD.open("a", encoding="utf-8") as f:
        f.write(f"| Step 5 | Full-Dev Refit & Single-Pass Test | Undefined holdout | Refit locked configs on 100% `Train_Full` (`97,736` rows, VIF<=5 -> `{len(kept_cols)}` features), single-pass eval on `Test_Locked` (`24,435` rows) | Strictly prevents holdout leakage; `1e-12` audit = `{'PASS' if all_pass else 'FAIL'}` | Report full Train/Test/All metrics & Test-only CM |\n")

    st = json.loads(STATE_JSON.read_text(encoding="utf-8"))
    st["stage"] = "STEP_05_WAITING_APPROVAL"
    st["audit_1e12_pass"] = all_pass
    st["full_dev_vif_features"] = kept_cols
    STATE_JSON.write_text(json.dumps(st, indent=2), encoding="utf-8")
    print(f"5. Reconciliation 1e-12 audit: {'PASS' if all_pass else 'FAIL'} | Total elapsed: {time.perf_counter() - t_total:.2f}s", flush=True)


if __name__ == "__main__":
    main()
