"""Step 01 Diagnostic Benchmark runner for projects 912, 1091, and 1092.

Reuses the standard 20-model panel from f:/ML - V2/benchmark.py plus CATC
(CatBoostClassifier) so every project's original main models are included.
Saves clean Data.xlsx (preserving raw Data sheet + Columns + Benchmark with
3-color highlighting, legend, leakage/signal checks, and Original->Proposed mapping).
"""
from __future__ import annotations

import json
import os
import shutil
import time
import warnings
from pathlib import Path
from tempfile import TemporaryDirectory

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from sklearn.compose import ColumnTransformer
from sklearn.discriminant_analysis import LinearDiscriminantAnalysis, QuadraticDiscriminantAnalysis
from sklearn.dummy import DummyClassifier
from sklearn.ensemble import (
    AdaBoostClassifier,
    BaggingClassifier,
    ExtraTreesClassifier,
    GradientBoostingClassifier,
    HistGradientBoostingClassifier,
    RandomForestClassifier,
)
from sklearn.exceptions import ConvergenceWarning
from sklearn.linear_model import LogisticRegression, RidgeClassifier, SGDClassifier
from sklearn.metrics import (
    accuracy_score,
    f1_score,
    matthews_corrcoef,
    precision_score,
    recall_score,
    roc_auc_score,
)
from sklearn.model_selection import train_test_split
from sklearn.naive_bayes import BernoulliNB, GaussianNB
from sklearn.neighbors import KNeighborsClassifier
from sklearn.neural_network import MLPClassifier
from sklearn.preprocessing import LabelEncoder, OneHotEncoder
from sklearn.svm import LinearSVC, SVC
from sklearn.tree import DecisionTreeClassifier

from xgboost import XGBClassifier
from catboost import CatBoostClassifier

SEED = 42
BASE_TASK = Path(r"F:\ML - V2\task")

PROJECTS = [
    {
        "id": "912",
        "source_file": BASE_TASK / "Next Week" / "912 behnam" / "912 data" / "Sample_A_Dataset" / "Sample_A_NHANES.xlsx",
        "source_sheet": "Data",
        "target_col": "Hearing_Loss",
        "pos_label": 1,
        "exclude_cols": {
            "SEQN": "Participant ID (non-predictive identifier)",
            "Cycle": "Survey cycle metadata tag",
            "Age_group": "Derived reporting group (20-69 vs 70+), redundant with Age",
            "PTA_better_ear": "DIRECT TARGET LEAKAGE: defines Hearing_Loss = 1 iff PTA_better_ear > 25 dB HL",
        },
        "original_models": {
            "ADAC": "AdaBoost Classification (ADAC) from EI-912.docx",
            "BC": "Bagging Classification (BaggingC) from EI-912.docx",
        },
        "required_count": 2,
        "split_rationale": "Stratified 80/20 random split (seed=42) on binary Hearing_Loss (IID NHANES survey participants; screening only).",
    },
    {
        "id": "1091",
        "source_file": BASE_TASK / "Next Week" / "1091 yahyavi" / "BMM-EI. No.174-Data.xlsx",
        "source_sheet": "Data",
        "target_col": "Traffic Type",
        "pos_label": None,
        "exclude_cols": {},
        "original_models": {
            "LR": "Multinomial Logistic Regression (MLR) from BMM-EI. No.174-Task Definition.docx",
            "RFC": "Random Forest Classification (RFC) from BMM-EI. No.174-Task Definition.docx",
        },
        "required_count": 2,
        "split_rationale": "Stratified 80/20 random split (seed=42) on 4-class Traffic Type (screening only).",
    },
    {
        "id": "1092",
        "source_file": BASE_TASK / "Next Week" / "1092 yahyavi" / "BMM-EI. No.176-Data.xlsx",
        "source_sheet": "Data",
        "target_col": "Security Level",
        "pos_label": None,
        "exclude_cols": {},
        "original_models": {
            "CATC": "Categorical Gradient Boosting Classification (CATC) from BMM-EI. No.176-Task Definition.docx",
            "BC": "Bagging Classifier (BC) from BMM-EI. No.176-Task Definition.docx",
        },
        "required_count": 2,
        "split_rationale": "Stratified 80/20 random split (seed=42) on 4-class Security Level (screening only).",
    },
]

def build_models():
    return [
        ("HGBC", lambda: HistGradientBoostingClassifier()),
        ("RFC", lambda: RandomForestClassifier()),
        ("XGBC", lambda: XGBClassifier()),
        ("CATC", lambda: CatBoostClassifier(verbose=0, allow_writing_files=False)),
        ("GBC", lambda: GradientBoostingClassifier()),
        ("ETC", lambda: ExtraTreesClassifier()),
        ("ADAC", lambda: AdaBoostClassifier()),
        ("BC", lambda: BaggingClassifier()),
        ("DTC", lambda: DecisionTreeClassifier()),
        ("KNNC", lambda: KNeighborsClassifier()),
        ("LDA", lambda: LinearDiscriminantAnalysis()),
        ("QDA", lambda: QuadraticDiscriminantAnalysis()),
        ("LR", lambda: LogisticRegression()),
        ("RIDGE", lambda: RidgeClassifier()),
        ("GNB", lambda: GaussianNB()),
        ("BNB", lambda: BernoulliNB()),
        ("SVC", lambda: SVC()),
        ("LSVC", lambda: LinearSVC()),
        ("MLP", lambda: MLPClassifier()),
        ("SGD", lambda: SGDClassifier()),
        ("DUMMY", lambda: DummyClassifier()),
    ]


def prepare_columns(df: pd.DataFrame, feature_cols: list[str]):
    X_df = df[feature_cols].copy()
    num_cols: list[str] = []
    cat_cols: list[str] = []
    for col in feature_cols:
        s = X_df[col]
        if pd.api.types.is_datetime64_any_dtype(s):
            X_df[col] = s.astype("int64") / 1e9
            num_cols.append(col)
        elif pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s):
            X_df[col] = pd.to_numeric(s, errors="coerce")
            num_cols.append(col)
        else:
            X_df[col] = s.astype(str)
            cat_cols.append(col)
    return X_df, num_cols, cat_cols


def score_vector(est, X: np.ndarray, pos_idx: int):
    if hasattr(est, "predict_proba"):
        probs = est.predict_proba(X)
        return probs[:, pos_idx]
    if hasattr(est, "decision_function"):
        dec = est.decision_function(X)
        if dec.ndim == 1:
            return dec if pos_idx == 1 else -dec
    return None


def compute_metrics(y_true, y_pred, scores, pos_label_val, is_binary):
    avg = "binary" if is_binary else "macro"
    kw = {"pos_label": pos_label_val} if is_binary else {}
    auc_val = np.nan
    if scores is not None and is_binary:
        try:
            auc_val = float(roc_auc_score((y_true == pos_label_val).astype(int), scores))
        except Exception:
            auc_val = np.nan
    return {
        "accuracy": float(accuracy_score(y_true, y_pred)),
        "precision": float(precision_score(y_true, y_pred, average=avg, zero_division=0, **kw)),
        "recall": float(recall_score(y_true, y_pred, average=avg, zero_division=0, **kw)),
        "f1": float(f1_score(y_true, y_pred, average=avg, zero_division=0, **kw)),
        "auc": auc_val,
        "mcc": float(matthews_corrcoef(y_true, y_pred)),
    }


def check_duplicate_and_constant_cols(df: pd.DataFrame, feature_cols: list[str]):
    const_cols = [c for c in feature_cols if df[c].nunique(dropna=False) <= 1]
    dup_pairs = []
    seen = {}
    for c in feature_cols:
        sig = tuple(df[c].astype(str).tolist())
        if sig in seen:
            dup_pairs.append((seen[sig], c))
        else:
            seen[sig] = c
    return const_cols, dup_pairs


def save_workbook(
    out_path: Path,
    results: pd.DataFrame,
    selected_models: set[str],
    original_models: set[str],
    mapping_df: pd.DataFrame,
    diagnostics: list[tuple[str, str]],
    split_info: pd.DataFrame,
    columns_df: pd.DataFrame,
):
    wb = load_workbook(out_path)

    # Columns sheet (add/update as Benchmark_Columns if original Columns exists, else Columns)
    col_sheet_name = "Columns_Audit" if "Columns" in wb.sheetnames else "Columns"
    if col_sheet_name in wb.sheetnames:
        del wb[col_sheet_name]
    ws_col = wb.create_sheet(col_sheet_name)

    header_fill = PatternFill(start_color="1F3B57", end_color="1F3B57", fill_type="solid")
    sub_fill = PatternFill(start_color="245471", end_color="245471", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Border(
        left=Side(style="thin", color="D3D3D3"),
        right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"),
        bottom=Side(style="thin", color="D3D3D3"),
    )

    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    green_font = Font(bold=True, color="000000")
    yellow_font = Font(bold=True, color="000000")
    red_font = Font(bold=True, color="9C0006")

    # Write Columns sheet
    for c_idx, name in enumerate(columns_df.columns, 1):
        cell = ws_col.cell(row=1, column=c_idx, value=str(name))
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin
    for r_idx, row_vals in enumerate(columns_df.itertuples(index=False, name=None), 2):
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws_col.cell(row=r_idx, column=c_idx, value=None if pd.isna(val) else val)
            cell.border = thin
            cell.alignment = Alignment(horizontal="left", vertical="center")
    for col in ws_col.columns:
        width = max(len(str(c.value or "")) for c in col) + 4
        ws_col.column_dimensions[get_column_letter(col[0].column)].width = min(max(width, 14), 56)

    # Benchmark sheet
    if "Benchmark" in wb.sheetnames:
        del wb["Benchmark"]
    ws = wb.create_sheet("Benchmark")

    # Row 1: Color legend
    legend_items = [
        (1, 3, "GREEN = Selected for Active Project (overrides Yellow)", green_fill, green_font),
        (4, 6, "YELLOW = Original/Previous Model NOT Selected", yellow_fill, yellow_font),
        (7, 10, "RED = Disqualified (Test <0.70 or >0.98, Train=1.0, Gap>10pp, or Error)", red_fill, red_font),
    ]
    for c1, c2, text, fill, font in legend_items:
        ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
        cell = ws.cell(row=1, column=c1, value=text)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin
    ws.row_dimensions[1].height = 22

    # Row 2: Benchmark table headers
    start_row = 2
    for c_idx, col_name in enumerate(results.columns, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=str(col_name))
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin

    for r_offset, row_vals in enumerate(results.itertuples(index=False, name=None), 1):
        r_idx = start_row + r_offset
        model_name = str(row_vals[0])
        eligible_val = str(row_vals[results.columns.get_loc("Eligible")])

        # 3-color rule: Green overrides Yellow; Red for disqualified (unless selected)
        row_fill = None
        row_font = None
        if model_name in selected_models:
            row_fill, row_font = green_fill, green_font
        elif model_name in original_models:
            row_fill, row_font = yellow_fill, yellow_font
        elif eligible_val == "NO":
            row_fill, row_font = red_fill, red_font

        for c_idx, raw_val in enumerate(row_vals, 1):
            val = None if pd.isna(raw_val) else raw_val
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = thin
            col_name = str(results.columns[c_idx - 1])
            cell.alignment = Alignment(
                horizontal="left" if col_name in ("Source", "Reason / Status") else "center",
                vertical="center",
            )
            if row_fill is not None:
                cell.fill = row_fill
                cell.font = row_font
            if isinstance(val, float):
                if "Gap" in col_name:
                    cell.number_format = "0.00"
                elif "Time" in col_name:
                    cell.number_format = "0.000"
                else:
                    cell.number_format = "0.0000"

    next_row = start_row + len(results) + 2

    def write_subtable(df_block: pd.DataFrame, row0: int):
        for c_idx, col_name in enumerate(df_block.columns, 1):
            cell = ws.cell(row=row0, column=c_idx, value=str(col_name))
            cell.fill = sub_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin
        for r_off, rvals in enumerate(df_block.itertuples(index=False, name=None), 1):
            rr = row0 + r_off
            for c_idx, val in enumerate(rvals, 1):
                cell = ws.cell(row=rr, column=c_idx, value=None if pd.isna(val) else val)
                cell.border = thin
                cell.alignment = Alignment(horizontal="left", vertical="center")
        return row0 + len(df_block) + 2

    next_row = write_subtable(mapping_df, next_row)
    next_row = write_subtable(pd.DataFrame(diagnostics, columns=["Diagnostic Check", "Finding"]), next_row)
    write_subtable(split_info, next_row)

    ws.freeze_panes = "B3"
    for col in ws.columns:
        max_len = 0
        for c in col:
            if c.row == 1:
                continue
            max_len = max(max_len, len(str(c.value or "")))
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(max_len + 3, 12), 46)

    with TemporaryDirectory(dir=out_path.parent) as tmp:
        temp_path = Path(tmp) / out_path.name
        wb.save(temp_path)
        os.replace(temp_path, out_path)


def run_project(cfg: dict, script_path: Path):
    pid = cfg["id"]
    print(f"\n{'='*80}\nRUNNING BENCHMARK FOR PROJECT {pid}\n{'='*80}")
    proj_dir = BASE_TASK / pid
    data_dir = proj_dir / "data"
    scripts_dir = proj_dir / "scripts"
    data_dir.mkdir(parents=True, exist_ok=True)
    scripts_dir.mkdir(parents=True, exist_ok=True)

    # Copy script to project's scripts/ folder
    shutil.copy2(script_path, scripts_dir / script_path.name)

    # Copy raw source file cleanly
    src_copy = data_dir / "source.xlsx"
    out_xlsx = proj_dir / "Data.xlsx"
    shutil.copy2(cfg["source_file"], src_copy)
    shutil.copy2(cfg["source_file"], out_xlsx)

    df_raw = pd.read_excel(out_xlsx, sheet_name=cfg["source_sheet"], engine="openpyxl")
    df_raw = df_raw.loc[:, ~df_raw.columns.astype(str).str.startswith("Unnamed:")]
    raw_rows, raw_cols = df_raw.shape
    raw_dups = int(df_raw.duplicated().sum())
    raw_nulls = int(df_raw.isna().sum().sum())

    # Exclude IDs/metadata/leakage columns BEFORE dropping nulls & modeling
    exclude_map: dict[str, str] = cfg["exclude_cols"]
    target_col = cfg["target_col"]
    feature_cols = [c for c in df_raw.columns if c != target_col and c not in exclude_map]

    df_model = df_raw[feature_cols + [target_col]].copy()
    df_model = df_model.dropna().reset_index(drop=True)
    dropped_rows = raw_rows - len(df_model)

    X_df, num_cols, cat_cols = prepare_columns(df_model, feature_cols)
    const_cols, dup_pairs = check_duplicate_and_constant_cols(df_model, feature_cols)

    # Columns audit sheet
    col_rows = []
    for c in df_raw.columns:
        if c == target_col:
            role, reason = "TARGET", "Target variable"
        elif c in exclude_map:
            role, reason = "EXCLUDED", exclude_map[c]
        elif c in num_cols:
            role, reason = "NUMERIC_INPUT", "Included in diagnostic benchmark"
        else:
            role, reason = "CATEGORICAL_INPUT", "Included (OneHotEncoded inside split)"
        col_rows.append({
            "Column": c,
            "Role": role,
            "Dtype": str(df_raw[c].dtype),
            "Missing_Count": int(df_raw[c].isna().sum()),
            "N_Unique": int(df_raw[c].nunique(dropna=True)),
            "Notes": reason,
        })
    columns_df = pd.DataFrame(col_rows)

    # Encode target
    y_raw = df_model[target_col]
    class_mapping = None
    if pd.api.types.is_numeric_dtype(y_raw) and not pd.api.types.is_bool_dtype(y_raw):
        y = y_raw.to_numpy()
        classes = sorted(np.unique(y).tolist())
    else:
        le = LabelEncoder()
        y = le.fit_transform(y_raw.astype(str))
        classes = list(range(len(le.classes_)))
        class_mapping = {str(lbl): int(idx) for idx, lbl in enumerate(le.classes_)}

    is_binary = len(classes) == 2
    ev = cfg["pos_label"] if (is_binary and cfg["pos_label"] is not None) else (classes[-1] if is_binary else "macro")
    f1_conv = f"binary (pos_label={ev})" if is_binary else f"macro ({len(classes)} classes)"

    X_train_df, X_test_df, y_train, y_test = train_test_split(
        X_df, y, test_size=0.2, random_state=SEED, stratify=y, shuffle=True
    )

    transformers = []
    if num_cols:
        transformers.append(("num", "passthrough", num_cols))
    if cat_cols:
        transformers.append(("cat", OneHotEncoder(handle_unknown="ignore", sparse_output=False, max_categories=50), cat_cols))
    pre = ColumnTransformer(transformers, remainder="drop", verbose_feature_names_out=False)
    X_train = np.asarray(pre.fit_transform(X_train_df), dtype=float)
    X_test = np.asarray(pre.transform(X_test_df), dtype=float)

    original_models: dict[str, str] = cfg["original_models"]
    rows = []
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", ConvergenceWarning)
        warnings.simplefilter("ignore", UserWarning)
        for name, ctor in build_models():
            np.random.seed(SEED)
            est = ctor()
            src_label = f"Original ({name})" if name in original_models else "Panel"
            try:
                t0 = time.perf_counter()
                est.fit(X_train, y_train)
                fit_s = time.perf_counter() - t0
                tr_pred = est.predict(X_train)
                te_pred = est.predict(X_test)
                est_classes = list(est.classes_)
                pos_idx = est_classes.index(ev) if (is_binary and ev in est_classes) else 0
                tr_scores = score_vector(est, X_train, pos_idx)
                te_scores = score_vector(est, X_test, pos_idx)
                m_tr = compute_metrics(y_train, tr_pred, tr_scores, ev, is_binary)
                m_te = compute_metrics(y_test, te_pred, te_scores, ev, is_binary)
                f1_gap = (m_tr["f1"] - m_te["f1"]) * 100.0
                acc_gap = (m_tr["accuracy"] - m_te["accuracy"]) * 100.0

                reasons = []
                if m_tr["f1"] == 1.0 or m_tr["accuracy"] == 1.0:
                    reasons.append("Train=1.0 (overfitting/leakage flag)")
                if m_te["f1"] < 0.70:
                    reasons.append(f"Test F1 < 0.70 ({m_te['f1']:.4f})")
                elif m_te["f1"] > 0.98:
                    reasons.append(f"Test F1 > 0.98 ({m_te['f1']:.4f})")
                if f1_gap > 10.0:
                    reasons.append(f"Gap > 10 pp ({f1_gap:.2f} pp)")

                eligible = "YES" if len(reasons) == 0 else "NO"
                status = "OK — Eligible (0.70–0.98, no flags)" if eligible == "YES" else "; ".join(reasons)

                rows.append({
                    "Model": name,
                    "Source": src_label,
                    "Train F1": m_tr["f1"],
                    "Test F1": m_te["f1"],
                    "F1 Gap (pp)": f1_gap,
                    "Train Acc": m_tr["accuracy"],
                    "Test Acc": m_te["accuracy"],
                    "Acc Gap (pp)": acc_gap,
                    "Test Precision": m_te["precision"],
                    "Test Recall": m_te["recall"],
                    "Test AUC": m_te["auc"],
                    "Test MCC": m_te["mcc"],
                    "Fit Time (s)": fit_s,
                    "Eligible": eligible,
                    "Reason / Status": status,
                })
            except Exception as exc:
                msg = f"Failed: {type(exc).__name__}: {str(exc)[:100]}"
                if name == "QDA" and "collinear" in str(exc).lower() or isinstance(exc, np.linalg.LinAlgError):
                    try:
                        est_reg = QuadraticDiscriminantAnalysis(reg_param=0.01)
                        t0 = time.perf_counter()
                        est_reg.fit(X_train, y_train)
                        fit_s = time.perf_counter() - t0
                        tr_pred = est_reg.predict(X_train)
                        te_pred = est_reg.predict(X_test)
                        est_classes = list(est_reg.classes_)
                        pos_idx = est_classes.index(ev) if (is_binary and ev in est_classes) else 0
                        m_tr = compute_metrics(y_train, tr_pred, score_vector(est_reg, X_train, pos_idx), ev, is_binary)
                        m_te = compute_metrics(y_test, te_pred, score_vector(est_reg, X_test, pos_idx), ev, is_binary)
                        f1_gap = (m_tr["f1"] - m_te["f1"]) * 100.0
                        rows.append({
                            "Model": name, "Source": src_label,
                            "Train F1": m_tr["f1"], "Test F1": m_te["f1"], "F1 Gap (pp)": f1_gap,
                            "Train Acc": m_tr["accuracy"], "Test Acc": m_te["accuracy"], "Acc Gap (pp)": (m_tr["accuracy"] - m_te["accuracy"]) * 100.0,
                            "Test Precision": m_te["precision"], "Test Recall": m_te["recall"], "Test AUC": m_te["auc"], "Test MCC": m_te["mcc"],
                            "Fit Time (s)": fit_s,
                            "Eligible": "YES" if (0.70 <= m_te["f1"] <= 0.98 and m_tr["f1"] < 1.0 and f1_gap <= 10.0) else "NO",
                            "Reason / Status": f"Retry reg_param=0.01 after {type(exc).__name__}",
                        })
                        continue
                    except Exception:
                        pass
                rows.append({
                    "Model": name, "Source": src_label,
                    "Train F1": np.nan, "Test F1": np.nan, "F1 Gap (pp)": np.nan,
                    "Train Acc": np.nan, "Test Acc": np.nan, "Acc Gap (pp)": np.nan,
                    "Test Precision": np.nan, "Test Recall": np.nan, "Test AUC": np.nan, "Test MCC": np.nan,
                    "Fit Time (s)": np.nan, "Eligible": "NO", "Reason / Status": msg,
                })

    res = pd.DataFrame(rows).sort_values("Test F1", ascending=False).reset_index(drop=True)

    # Original-first selection logic
    req = cfg["required_count"]
    selected = []
    mapping_rows = []
    for orig in original_models:
        r = res[res["Model"] == orig].iloc[0]
        if r["Eligible"] == "YES":
            selected.append(orig)
            mapping_rows.append({
                "Slot": len(mapping_rows) + 1,
                "Original Model": orig,
                "Decision": "RETAINED",
                "Proposed Model": orig,
                "Test F1": f"{r['Test F1']:.4f}",
                "Train F1": f"{r['Train F1']:.4f}",
                "Gap (pp)": f"{r['F1 Gap (pp)']:.2f}",
                "Reason": "Original model eligible (0.70–0.98, no overfitting/leakage flag).",
            })
        else:
            mapping_rows.append({
                "Slot": len(mapping_rows) + 1,
                "Original Model": orig,
                "Decision": "NEEDS_REPLACEMENT",
                "Proposed Model": "TBD",
                "Test F1": f"{r['Test F1']:.4f}" if pd.notna(r["Test F1"]) else "N/A",
                "Train F1": f"{r['Train F1']:.4f}" if pd.notna(r["Train F1"]) else "N/A",
                "Gap (pp)": f"{r['F1 Gap (pp)']:.2f}" if pd.notna(r["F1 Gap (pp)"]) else "N/A",
                "Reason": str(r["Reason / Status"]),
            })

    # Fill open slots from best eligible panel alternatives (excluding DUMMY and already selected)
    pool = res[(res["Eligible"] == "YES") & (~res["Model"].isin(selected)) & (res["Model"] != "DUMMY")].sort_values("Test F1", ascending=False)
    pool_iter = iter(pool["Model"].tolist())
    for mr in mapping_rows:
        if mr["Decision"] == "NEEDS_REPLACEMENT":
            repl = next(pool_iter, None)
            if repl is not None:
                selected.append(repl)
                rr = res[res["Model"] == repl].iloc[0]
                mr["Decision"] = "REPLACED"
                mr["Proposed Model"] = repl
                mr["Reason"] = f"Replaced ({mr['Reason']}) with {repl} (Test F1={rr['Test F1']:.4f}, Train F1={rr['Train F1']:.4f}, Gap={rr['F1 Gap (pp)']:.2f} pp)."
            else:
                mr["Decision"] = "SHORTFALL"
                mr["Proposed Model"] = "NONE"
                mr["Reason"] = f"Shortfall: {mr['Reason']}; no eligible replacement available in panel."

    mapping_df = pd.DataFrame(mapping_rows)
    qualifying_count = int(((res["Eligible"] == "YES") & (res["Model"] != "DUMMY")).sum())
    verdict = "PROCEED" if len(selected) >= req else "CHANGE DATASET"

    # Leakage & Signal diagnostics
    dt3 = DecisionTreeClassifier(max_depth=3, random_state=SEED)
    dt3.fit(X_train, y_train)
    dt3_te_f1 = float(f1_score(y_test, dt3.predict(X_test), average="binary" if is_binary else "macro", zero_division=0, **({"pos_label": ev} if is_binary else {})))
    dt3_tr_f1 = float(f1_score(y_train, dt3.predict(X_train), average="binary" if is_binary else "macro", zero_division=0, **({"pos_label": ev} if is_binary else {})))

    counts = y_raw.value_counts(normalize=True)
    maj_pct = float(counts.max() * 100)
    maj_cls = str(counts.idxmax())
    top_row = res.iloc[0]
    top_model = str(top_row["Model"])
    top_te = float(top_row["Test F1"]) if pd.notna(top_row["Test F1"]) else np.nan

    dummy_row = res[res["Model"] == "DUMMY"].iloc[0]
    dummy_te_f1 = float(dummy_row["Test F1"]) if pd.notna(dummy_row["Test F1"]) else np.nan

    diagnostics = [
        ("Project verdict", f"{verdict} ({qualifying_count} eligible non-dummy models; required = {req})"),
        ("F1 convention", f1_conv),
        ("Dataset shape (raw)", f"{raw_rows:,} rows x {raw_cols} columns"),
        ("Raw duplicates / nulls", f"Duplicates = {raw_dups:,} | Null cells = {raw_nulls:,} | Dropped incomplete rows = {dropped_rows:,}"),
        ("Excluded columns", ", ".join(exclude_map.keys()) if exclude_map else "None"),
        ("Majority-class baseline", f"{maj_pct:.2f}% (class '{maj_cls}'); Dummy Test F1 = {dummy_te_f1:.4f}"),
        ("Shallow DT (max_depth=3) check", f"Train F1 = {dt3_tr_f1:.4f} | Test F1 = {dt3_te_f1:.4f}" + (" [LEAKAGE WARNING]" if dt3_te_f1 >= 0.99 else "")),
        ("Constant predictors", ", ".join(const_cols) if const_cols else "None"),
        ("Exact duplicate predictor pairs", ", ".join([f"{a}=={b}" for a, b in dup_pairs]) if dup_pairs else "None"),
        ("Top panel model", f"{top_model} — Test F1 = {top_te:.4f}, Train F1 = {top_row['Train F1']:.4f}, Gap = {top_row['F1 Gap (pp)']:.2f} pp"),
    ]
    if pd.notna(top_te) and top_te <= dummy_te_f1 + 0.05:
        diagnostics.append(("LOW SIGNAL WARNING", f"Best Test F1 ({top_te:.4f}) is within +0.05 of Dummy baseline ({dummy_te_f1:.4f})."))
    elif pd.notna(top_te) and top_te >= 0.995:
        diagnostics.append(("LEAKAGE WARNING", f"{top_model} reached Test F1 = {top_te:.4f}. Inspect predictors for leakage."))

    # Check high-correlation numeric pairs (|r| > 0.90)
    if len(num_cols) >= 2:
        corr = df_model[num_cols].corr().abs()
        hc_pairs = []
        for i in range(len(num_cols)):
            for j in range(i + 1, len(num_cols)):
                val = corr.iloc[i, j]
                if pd.notna(val) and val > 0.90:
                    hc_pairs.append(f"{num_cols[i]}~{num_cols[j]} ({val:.3f})")
        diagnostics.append(("High numeric collinearity (|r|>0.90)", ", ".join(hc_pairs[:12]) + (f" (+{len(hc_pairs)-12} more)" if len(hc_pairs) > 12 else "") if hc_pairs else "None"))

    split_info = pd.DataFrame([
        ("Source workbook", str(cfg["source_file"])),
        ("Output workbook", str(out_xlsx)),
        ("Screening split", cfg["split_rationale"]),
        ("Raw rows", raw_rows),
        ("Usable rows (after dropna on kept cols)", len(df_model)),
        ("Train rows (80%)", len(X_train_df)),
        ("Test rows (20%)", len(X_test_df)),
        ("Numeric predictors", len(num_cols)),
        ("Categorical predictors", len(cat_cols)),
        ("Encoded feature count", X_train.shape[1]),
        ("Target column", target_col),
        ("Class encoding", json.dumps(class_mapping) if class_mapping else "Numeric target preserved"),
        ("Random seed", SEED),
    ], columns=["Parameter", "Value"])

    save_workbook(
        out_xlsx,
        res,
        set(selected),
        set(original_models.keys()),
        mapping_df,
        diagnostics,
        split_info,
        columns_df,
    )

    state = {
        "project_number": pid,
        "problem_type": "Binary Classification" if is_binary else f"MultiClass Classification ({len(classes)} classes)",
        "target_column": target_col,
        "f1_convention": f1_conv,
        "required_model_count": req,
        "original_models": list(original_models.keys()),
        "qualifying_non_dummy_count": qualifying_count,
        "selected_models": selected,
        "dataset_verdict": verdict,
        "stage": "WAITING_APPROVAL" if verdict == "PROCEED" else "BLOCKED",
        "holdout_locked": False,
        "screening_split": cfg["split_rationale"],
        "excluded_columns": list(exclude_map.keys()),
        "data_xlsx": str(out_xlsx),
    }
    (proj_dir / "research_state.json").write_text(json.dumps(state, indent=2), encoding="utf-8")

    print(f"VERDICT: {verdict} | Qualifying non-dummy: {qualifying_count} | Required: {req}")
    print(f"F1 convention: {f1_conv} | DT3 Train/Test F1: {dt3_tr_f1:.4f} / {dt3_te_f1:.4f}")
    print(f"Exact duplicate predictor pairs: {dup_pairs}")
    print("\n--- ORIGINAL -> PROPOSED ---")
    print(mapping_df.to_string(index=False))
    print("\n--- TOP / ORIGINAL BENCHMARK ROWS ---")
    cols_show = ["Model", "Source", "Train F1", "Test F1", "F1 Gap (pp)", "Test Acc", "Test AUC", "Test MCC", "Eligible", "Reason / Status"]
    print(res[cols_show].to_string(index=False))
    print(f"\nSaved -> {out_xlsx}")
    return {"id": pid, "verdict": verdict, "qualifying": qualifying_count, "selected": selected, "xlsx": str(out_xlsx)}


if __name__ == "__main__":
    script_path = Path(__file__).resolve()
    summary = []
    for cfg in PROJECTS:
        summary.append(run_project(cfg, script_path))
    print("\n" + "="*80)
    print("ALL 3 BENCHMARKS COMPLETE")
    print(json.dumps(summary, indent=2))
