"""Add standalone 5-fold CV single-model pastel sheets ('MLR' and 'ADAC') to task/1069/Data.xlsx
matching the exact layout used by export_step04_excel.py for hybrid sheets.
"""
from __future__ import annotations

import json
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
from sklearn.metrics import accuracy_score, f1_score, matthews_corrcoef, precision_score, recall_score
from sklearn.preprocessing import LabelEncoder, StandardScaler

warnings.filterwarnings("ignore", category=ConvergenceWarning)
warnings.filterwarnings("ignore", category=UserWarning)

ROOT = Path(__file__).resolve().parent
FOLDS_DIR = ROOT / "data" / "splits" / "folds"
OUT_DIR = ROOT / "output"
DATA_XLSX = ROOT / "Data.xlsx"
TARGET_COL = "Qos Status"
SEED = 42

THIN = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)


def fill_hex(h: str) -> PatternFill:
    return PatternFill("solid", start_color=h, end_color=h)


def style_cell(ws, r, c, val, bg=None, bold=False, num_fmt=None, align="center"):
    cell = ws.cell(row=r, column=c, value=val)
    cell.border = THIN
    cell.alignment = Alignment(horizontal=align, vertical="center")
    cell.font = Font(name="Calibri", size=10, bold=bold)
    if bg:
        cell.fill = fill_hex(bg)
    if num_fmt and isinstance(val, (int, float)):
        cell.number_format = num_fmt
    return cell


def load_kept_features_per_fold() -> dict[int, list[str]]:
    wb = load_workbook(DATA_XLSX, read_only=True)
    ws = wb["Fold_Preprocessing_Log"]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    header = rows[0]
    fold_i = header.index("Fold")
    kept_i = header.index("Kept Feature List")
    mapping = {}
    for r in rows[1:]:
        fnum = int(str(r[fold_i]).replace("Fold", "").strip())
        mapping[fnum] = [x.strip() for x in str(r[kept_i]).split(",")]
    return mapping


def run_and_export() -> None:
    kept_map = load_kept_features_per_fold()
    wb = load_workbook(DATA_XLSX)

    specs = [
        ("MLR", {"C": 1.0, "tol": 1e-4, "max_iter": 100}, True, lambda: LogisticRegression()),
        ("ADAC", {"n_estimators": 50, "learning_rate": 1.0, "estimator__max_depth": 1}, False, lambda: AdaBoostClassifier()),
    ]

    for m_name, params, needs_scale, ctor in specs:
        le = None
        oof_rows = []
        fm_rows = []
        t_tot = 0.0
        for i in range(1, 6):
            fdir = FOLDS_DIR / f"fold_{i:02d}"
            tr = pd.read_csv(fdir / "train.csv")
            va = pd.read_csv(fdir / "validation.csv")
            if le is None:
                le = LabelEncoder()
                le.fit(pd.concat([tr[TARGET_COL], va[TARGET_COL]]).astype(str))
            cols = kept_map[i]
            X_tr = tr[cols].to_numpy(dtype=float)
            X_va = va[cols].to_numpy(dtype=float)
            if needs_scale:
                sc = StandardScaler()
                X_tr = sc.fit_transform(X_tr)
                X_va = sc.transform(X_va)
            y_tr = le.transform(tr[TARGET_COL].astype(str))
            y_va = le.transform(va[TARGET_COL].astype(str))

            np.random.seed(SEED + i)
            est = ctor()
            t0 = time.perf_counter()
            est.fit(X_tr, y_tr)
            fit_s = time.perf_counter() - t0
            t_tot += fit_s
            tr_p = est.predict(X_tr)
            va_p = est.predict(X_va)

            fm_rows.append({
                "fold": f"Fold {i}",
                "train_acc": float(accuracy_score(y_tr, tr_p)),
                "val_acc": float(accuracy_score(y_va, va_p)),
                "train_prec": float(precision_score(y_tr, tr_p, average="macro", zero_division=0)),
                "val_prec": float(precision_score(y_va, va_p, average="macro", zero_division=0)),
                "train_rec": float(recall_score(y_tr, tr_p, average="macro", zero_division=0)),
                "val_rec": float(recall_score(y_va, va_p, average="macro", zero_division=0)),
                "train_f1": float(f1_score(y_tr, tr_p, average="macro", zero_division=0)),
                "val_f1": float(f1_score(y_va, va_p, average="macro", zero_division=0)),
                "val_mcc": float(matthews_corrcoef(y_va, va_p)),
                "fit_time_s": fit_s,
            })
            fids = va["FlowID"].to_numpy()
            for idx_r in range(len(y_va)):
                oof_rows.append({"Fold": i, "FlowID": int(fids[idx_r]), "y_true": int(y_va[idx_r]), "y_pred": int(va_p[idx_r])})

        oof = pd.DataFrame(oof_rows)
        fm = pd.DataFrame(fm_rows)
        classes = list(le.classes_)

        oof.to_csv(OUT_DIR / f"{m_name}_single_cv_oof.csv", index=False)

        if m_name in wb.sheetnames:
            del wb[m_name]
        # Place right before MLR_MAOA so single models appear before their hybrids
        pos = wb.sheetnames.index("MLR_MAOA") if "MLR_MAOA" in wb.sheetnames else len(wb.sheetnames)
        ws = wb.create_sheet(m_name, pos)

        ws.merge_cells("A1:W1")
        b = ws["A1"]
        b.value = f"{m_name} (Single Default Baseline) | 5-Fold CV (10% Tuning Pool, Fold-Local VIF<=5)"
        b.fill = fill_hex("E1DFFF")
        b.font = Font(name="Calibri", size=12, bold=True, color="1F1F3D")
        b.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 24

        for idx, h in enumerate(["Index", "Fold", "FlowID", "y_true", "y_pred"], 1):
            style_cell(ws, 2, idx, h, bg="C5D9F1", bold=True)
        for r_i, row in enumerate(oof.itertuples(index=False), 3):
            ws.cell(row=r_i, column=1, value=r_i - 2)
            ws.cell(row=r_i, column=2, value=int(row.Fold))
            ws.cell(row=r_i, column=3, value=int(row.FlowID))
            ws.cell(row=r_i, column=4, value=int(row.y_true))
            ws.cell(row=r_i, column=5, value=int(row.y_pred))

        style_cell(ws, 2, 7, "Parameter / Item", bg="F2DCDB", bold=True)
        style_cell(ws, 2, 8, "Value", bg="F2DCDB", bold=True)
        r_p = 3
        for k, v in params.items():
            style_cell(ws, r_p, 7, k, bg="F2DCDB", align="left")
            style_cell(ws, r_p, 8, v, bg="FFFFFF")
            r_p += 1
        style_cell(ws, r_p, 7, "Total CV Fit (s)", bg="F2DCDB", align="left")
        style_cell(ws, r_p, 8, t_tot, bg="FFFFFF", num_fmt="0.000")
        r_p += 2
        style_cell(ws, r_p, 7, "Class Code", bg="F2DCDB", bold=True)
        style_cell(ws, r_p, 8, "Class Label", bg="F2DCDB", bold=True)
        for c_i, lbl in enumerate(classes):
            r_p += 1
            style_cell(ws, r_p, 7, c_i, bg="FFFFFF")
            style_cell(ws, r_p, 8, lbl, bg="FFFFFF", align="left")

        sum_headers = ["Partition", "Accuracy", "Macro Prec", "Macro Rec", "Macro F1", "MCC", "N / Folds", "Runtime (s)"]
        for off, h in enumerate(sum_headers):
            style_cell(ws, 2, 10 + off, h, bg="EBF1DE", bold=True)

        yt = oof["y_true"].to_numpy()
        yp = oof["y_pred"].to_numpy()
        rows_sum = [
            ("Out-of-fold", accuracy_score(yt, yp), precision_score(yt, yp, average="macro", zero_division=0),
             recall_score(yt, yp, average="macro", zero_division=0), f1_score(yt, yp, average="macro", zero_division=0),
             matthews_corrcoef(yt, yp), len(yt), t_tot),
            ("Train Mean", float(fm["train_acc"].mean()), float(fm["train_prec"].mean()),
             float(fm["train_rec"].mean()), float(fm["train_f1"].mean()), None, "5 folds", float(fm["fit_time_s"].mean())),
            ("Train SD", float(fm["train_acc"].std(ddof=1)), float(fm["train_prec"].std(ddof=1)),
             float(fm["train_rec"].std(ddof=1)), float(fm["train_f1"].std(ddof=1)), None, "5 folds", None),
            ("Val Mean", float(fm["val_acc"].mean()), float(fm["val_prec"].mean()),
             float(fm["val_rec"].mean()), float(fm["val_f1"].mean()), float(fm["val_mcc"].mean()), "5 folds", None),
            ("Val SD", float(fm["val_acc"].std(ddof=1)), float(fm["val_prec"].std(ddof=1)),
             float(fm["val_rec"].std(ddof=1)), float(fm["val_f1"].std(ddof=1)), float(fm["val_mcc"].std(ddof=1)), "5 folds", None),
        ]
        for r_off, rvals in enumerate(rows_sum, 3):
            for c_off, v in enumerate(rvals):
                fmt = "0.0000" if c_off in (1, 2, 3, 4, 5) else ("0.000" if c_off == 7 else None)
                style_cell(ws, r_off, 10 + c_off, v, bg="FFFFFF", bold=(c_off == 0), num_fmt=fmt)

        pf_headers = ["Fold", "Train Acc", "Val Acc", "Train Rec", "Val Rec", "Train F1", "Val F1", "Val MCC"]
        for off, h in enumerate(pf_headers):
            style_cell(ws, 10, 10 + off, h, bg="D9E1F2", bold=True)
        for r_off, r in enumerate(fm.itertuples(index=False), 11):
            vals = [r.fold, r.train_acc, r.val_acc, r.train_rec, r.val_rec, r.train_f1, r.val_f1, r.val_mcc]
            for c_off, v in enumerate(vals):
                style_cell(ws, r_off, 10 + c_off, v, bg="FFFFFF", num_fmt="0.0000" if c_off > 0 else None)

        ws.cell(row=22, column=10, value="Notes: Standalone pure-default 5-fold CV baseline sheet (added before hybrid optimizers).").font = Font(italic=True, size=9)
        ws.cell(row=23, column=10, value="Test_Locked (24,435 rows) was NOT opened or used in this CV sheet.").font = Font(italic=True, size=9)

        for off, h in enumerate(["Fold", "Acc Gap (pp)", "Rec Gap (pp)", "F1 Gap (pp)"], 0):
            style_cell(ws, 26, 10 + off, h, bg="FCE4D6", bold=True)
        for r_off, r in enumerate(fm.itertuples(index=False), 27):
            style_cell(ws, r_off, 10, r.fold, bg="FFFFFF")
            style_cell(ws, r_off, 11, (r.train_acc - r.val_acc) * 100.0, bg="FFFFFF", num_fmt="0.00")
            style_cell(ws, r_off, 12, (r.train_rec - r.val_rec) * 100.0, bg="FFFFFF", num_fmt="0.00")
            style_cell(ws, r_off, 13, (r.train_f1 - r.val_f1) * 100.0, bg="FFFFFF", num_fmt="0.00")

        widths = {1: 8, 2: 7, 3: 10, 4: 8, 5: 8, 6: 3, 7: 22, 8: 18, 9: 3}
        for col_i in range(10, 18):
            widths[col_i] = 14
        for col_i, w in widths.items():
            ws.column_dimensions[get_column_letter(col_i)].width = w

        print(f"Created standalone CV sheet '{m_name}' | OOF Acc={accuracy_score(yt, yp):.4f} | OOF F1={f1_score(yt, yp, average='macro'):.4f} | t={t_tot:.2f}s", flush=True)

    wb.save(DATA_XLSX)
    print(f"Saved updated {DATA_XLSX}", flush=True)


if __name__ == "__main__":
    run_and_export()
