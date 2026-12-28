"""Incremental Step 04 pastel Excel exporter for Project 1069 hybrid optimizer runs.

Follows the exact layout & pastel palette of MultiClassificationModelToExcel.py:
  A1:W1 banner (#E1DFFF)
  A2:E* out-of-fold predictions (#C5D9F1)
  G2:H* parameters & class meaning (#F2DCDB)
  J2:W7 summary metrics (#EBF1DE)
  J10:V16 per-fold Train/Val breakdown
  J26:P30 Train-vs-CV gap (pp)
  J34:Q234 200-generation convergence curve (#FFF2CC)
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from sklearn.metrics import accuracy_score, f1_score, matthews_corrcoef, precision_score, recall_score

ROOT = Path(__file__).resolve().parent
DATA_XLSX = ROOT / "Data.xlsx"
OUT_DIR = ROOT / "output"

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


def export_run(run_id: str) -> None:
    sum_path = OUT_DIR / f"{run_id}_summary.json"
    hist_path = OUT_DIR / f"{run_id}_history.csv"
    oof_path = OUT_DIR / f"{run_id}_oof.csv"
    if not (sum_path.exists() and hist_path.exists() and oof_path.exists()):
        raise FileNotFoundError(f"Missing outputs for {run_id}")

    s = json.loads(sum_path.read_text(encoding="utf-8"))
    hist = pd.read_csv(hist_path)
    oof = pd.read_csv(oof_path)
    fm = pd.DataFrame(s["fold_metrics"])

    wb = load_workbook(DATA_XLSX)
    sheet_name = run_id
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)

    # A1:W1 Banner (#E1DFFF)
    ws.merge_cells("A1:W1")
    b = ws["A1"]
    b.value = f"{s['model']} + {s['optimizer']} | 5-Fold CV Hybrid Optimization (N={s['pop_size']}, T={s['generations']}, Objective=Mean CV Accuracy)"
    b.fill = fill_hex("E1DFFF")
    b.font = Font(name="Calibri", size=12, bold=True, color="1F1F3D")
    b.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    # A2:E* Out-of-fold predictions (#C5D9F1)
    for idx, h in enumerate(["Index", "Fold", "FlowID", "y_true", "y_pred"], 1):
        style_cell(ws, 2, idx, h, bg="C5D9F1", bold=True)
    for r_i, row in enumerate(oof.itertuples(index=False), 3):
        ws.cell(row=r_i, column=1, value=r_i - 2)
        ws.cell(row=r_i, column=2, value=int(row.Fold))
        ws.cell(row=r_i, column=3, value=int(row.FlowID))
        ws.cell(row=r_i, column=4, value=int(row.y_true))
        ws.cell(row=r_i, column=5, value=int(row.y_pred))

    # G2:H* Parameters & class meaning (#F2DCDB)
    style_cell(ws, 2, 7, "Parameter / Item", bg="F2DCDB", bold=True)
    style_cell(ws, 2, 8, "Value", bg="F2DCDB", bold=True)
    r_p = 3
    for k, v in s["best_params"].items():
        style_cell(ws, r_p, 7, k, bg="F2DCDB", align="left")
        style_cell(ws, r_p, 8, v, bg="FFFFFF")
        r_p += 1
    style_cell(ws, r_p, 7, "Elapsed (s)", bg="F2DCDB", align="left")
    style_cell(ws, r_p, 8, s["total_elapsed_s"], bg="FFFFFF", num_fmt="0.00")
    r_p += 1
    style_cell(ws, r_p, 7, "Unique Evals", bg="F2DCDB", align="left")
    style_cell(ws, r_p, 8, s["unique_evals"], bg="FFFFFF")
    r_p += 2
    style_cell(ws, r_p, 7, "Class Code", bg="F2DCDB", bold=True)
    style_cell(ws, r_p, 8, "Class Label", bg="F2DCDB", bold=True)
    for c_i, lbl in enumerate(s["classes"]):
        r_p += 1
        style_cell(ws, r_p, 7, c_i, bg="FFFFFF")
        style_cell(ws, r_p, 8, lbl, bg="FFFFFF", align="left")

    # J2:W7 Summary Metrics (#EBF1DE)
    sum_headers = ["Partition", "Accuracy", "Macro Prec", "Macro Rec", "Macro F1", "MCC", "N / Folds", "Runtime (s)"]
    for off, h in enumerate(sum_headers):
        style_cell(ws, 2, 10 + off, h, bg="EBF1DE", bold=True)

    yt = oof["y_true"].to_numpy()
    yp = oof["y_pred"].to_numpy()
    rows_sum = [
        ("Out-of-fold", accuracy_score(yt, yp), precision_score(yt, yp, average="macro", zero_division=0),
         recall_score(yt, yp, average="macro", zero_division=0), f1_score(yt, yp, average="macro", zero_division=0),
         matthews_corrcoef(yt, yp), len(yt), s["total_elapsed_s"]),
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

    # J10:Q16 Per-fold breakdown
    pf_headers = ["Fold", "Train Acc", "Val Acc", "Train Rec", "Val Rec", "Train F1", "Val F1", "Val MCC"]
    for off, h in enumerate(pf_headers):
        style_cell(ws, 10, 10 + off, h, bg="D9E1F2", bold=True)
    for r_off, r in enumerate(fm.itertuples(index=False), 11):
        vals = [r.fold, r.train_acc, r.val_acc, r.train_rec, r.val_rec, r.train_f1, r.val_f1, r.val_mcc]
        for c_off, v in enumerate(vals):
            style_cell(ws, r_off, 10 + c_off, v, bg="FFFFFF", num_fmt="0.0000" if c_off > 0 else None)

    # J22:J24 Notes
    ws.cell(row=22, column=10, value="Notes: Authentic 200-generation run; Pop[0] seeded with exact default hyperparameters.").font = Font(italic=True, size=9)
    ws.cell(row=23, column=10, value=f"Unique best_val_acc values: {s['unique_best_acc_count']} | Unique iter_val_acc values: {s['unique_iter_acc_count']}").font = Font(italic=True, size=9)
    ws.cell(row=24, column=10, value="Test_Locked (24,435 rows) was NOT opened or used during optimization.").font = Font(italic=True, size=9)

    # J26:M31 Train-vs-CV Gap (pp)
    for off, h in enumerate(["Fold", "Acc Gap (pp)", "Rec Gap (pp)", "F1 Gap (pp)"], 0):
        style_cell(ws, 26, 10 + off, h, bg="FCE4D6", bold=True)
    for r_off, r in enumerate(fm.itertuples(index=False), 27):
        style_cell(ws, r_off, 10, r.fold, bg="FFFFFF")
        style_cell(ws, r_off, 11, (r.train_acc - r.val_acc) * 100.0, bg="FFFFFF", num_fmt="0.00")
        style_cell(ws, r_off, 12, (r.train_rec - r.val_rec) * 100.0, bg="FFFFFF", num_fmt="0.00")
        style_cell(ws, r_off, 13, (r.train_f1 - r.val_f1) * 100.0, bg="FFFFFF", num_fmt="0.00")

    # J34:Q234 200-generation convergence curve (#FFF2CC)
    p_names = list(s["best_params"].keys())
    conv_headers = ["Generation", "Best Val Acc", "Iter Val Acc", "Mean Val Acc"] + p_names + ["Elapsed (s)"]
    for off, h in enumerate(conv_headers):
        style_cell(ws, 34, 10 + off, h, bg="FFF2CC", bold=True)
    for r_off, r in enumerate(hist.itertuples(index=False), 35):
        rd = r._asdict()
        vals = [int(rd["generation"]), float(rd["best_val_acc"]), float(rd["iter_val_acc"]), float(rd["mean_val_acc"])]
        for pn in p_names:
            vals.append(rd[pn])
        vals.append(float(rd["elapsed_s"]))
        for c_off, v in enumerate(vals):
            fmt = "0.0000" if c_off in (1, 2, 3) else ("0.00" if c_off == len(vals) - 1 else None)
            style_cell(ws, r_off, 10 + c_off, v, bg="FFFFFF", num_fmt=fmt)

    widths = {1: 8, 2: 7, 3: 10, 4: 8, 5: 8, 6: 3, 7: 22, 8: 18, 9: 3}
    for col_i in range(10, 18):
        widths[col_i] = 14
    for col_i, w in widths.items():
        ws.column_dimensions[get_column_letter(col_i)].width = w

    wb.save(DATA_XLSX)
    print(f"Exported sheet '{sheet_name}' into {DATA_XLSX}", flush=True)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--run", required=True)
    args = ap.parse_args()
    export_run(args.run)


if __name__ == "__main__":
    main()
