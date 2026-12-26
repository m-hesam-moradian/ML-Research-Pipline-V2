"""Raw-data 20-model diagnostic benchmark (auto-detects Classification vs. Regression).

Edit `excel_path` and `sheet_name` below, then click the Run button in VS Code.
Outputs the 'Benchmark' sheet directly into that same Excel workbook.
"""
from __future__ import annotations

import os
import time
import warnings
from functools import partial
from pathlib import Path
from tempfile import TemporaryDirectory

# --- Load Excel file (edit these settings, then click Run) ---
excel_path = "task\Data.xlsx"
sheet_name = "Data"
bench_sheet = "Benchmark"
target_column = None   # None = use the last column
task_type = "auto"     # "auto", "classification", or "regression"
pos_label = None       # Classification only: None = auto-detect
seed = 42

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from sklearn.compose import ColumnTransformer
from sklearn.discriminant_analysis import LinearDiscriminantAnalysis, QuadraticDiscriminantAnalysis
from sklearn.dummy import DummyClassifier, DummyRegressor
from sklearn.ensemble import (
    AdaBoostClassifier,
    AdaBoostRegressor,
    BaggingClassifier,
    BaggingRegressor,
    ExtraTreesClassifier,
    ExtraTreesRegressor,
    GradientBoostingClassifier,
    GradientBoostingRegressor,
    HistGradientBoostingClassifier,
    HistGradientBoostingRegressor,
    RandomForestClassifier,
    RandomForestRegressor,
)
from sklearn.exceptions import ConvergenceWarning
from sklearn.linear_model import (
    BayesianRidge,
    ElasticNet,
    HuberRegressor,
    Lasso,
    LogisticRegression,
    LinearRegression,
    Ridge,
    RidgeClassifier,
    SGDClassifier,
    SGDRegressor,
    QuantileRegressor,
)
from sklearn.metrics import (
    accuracy_score,
    f1_score,
    matthews_corrcoef,
    mean_absolute_error,
    precision_score,
    r2_score,
    recall_score,
    roc_auc_score,
    root_mean_squared_error,
)
from sklearn.model_selection import train_test_split
from sklearn.naive_bayes import BernoulliNB, GaussianNB
from sklearn.neighbors import KNeighborsClassifier, KNeighborsRegressor
from sklearn.neural_network import MLPClassifier, MLPRegressor
from sklearn.preprocessing import LabelEncoder, OneHotEncoder
from sklearn.svm import LinearSVC, LinearSVR, SVC, SVR
from sklearn.tree import DecisionTreeClassifier, DecisionTreeRegressor

CLASSIFICATION_MODELS = [
    ("HGBC", HistGradientBoostingClassifier),
    ("RFC", RandomForestClassifier),
    ("GBC", GradientBoostingClassifier),
    ("SGB", partial(GradientBoostingClassifier, subsample=0.8)),
    ("ETC", ExtraTreesClassifier),
    ("ADAC", AdaBoostClassifier),
    ("BC", BaggingClassifier),
    ("DTC", DecisionTreeClassifier),
    ("KNNC", KNeighborsClassifier),
    ("LDA", LinearDiscriminantAnalysis),
    ("QDA", QuadraticDiscriminantAnalysis),
    ("LR", LogisticRegression),
    ("RIDGE", RidgeClassifier),
    ("GNB", GaussianNB),
    ("BNB", BernoulliNB),
    ("SVC", SVC),
    ("LSVC", LinearSVC),
    ("MLP", MLPClassifier),
    ("SGD", SGDClassifier),
    ("DUMMY", DummyClassifier),
]

REGRESSION_MODELS = [
    ("HGBR", HistGradientBoostingRegressor),
    ("RFR", RandomForestRegressor),
    ("GBR", GradientBoostingRegressor),
    ("SGB", partial(GradientBoostingRegressor, subsample=0.8)),
    ("ETR", ExtraTreesRegressor),
    ("ADAR", AdaBoostRegressor),
    ("BR", BaggingRegressor),
    ("DTR", DecisionTreeRegressor),
    ("KNNR", KNeighborsRegressor),
    ("LR", LinearRegression),
    ("RIDGE", Ridge),
    ("LASSO", Lasso),
    ("ENET", ElasticNet),
    ("BAYES", BayesianRidge),
    ("HUBER", HuberRegressor),
    ("QR", partial(QuantileRegressor, quantile=0.5, alpha=0.5)),
    ("SVR", SVR),
    ("LSVR", LinearSVR),
    ("MLP", MLPRegressor),
    ("SGD", SGDRegressor),
    ("DUMMY", DummyRegressor),
]

try:
    from xgboost import XGBClassifier, XGBRegressor
    CLASSIFICATION_MODELS.insert(2, ("XGBC", XGBClassifier))
    REGRESSION_MODELS.insert(2, ("XGBR", XGBRegressor))
except ImportError:
    pass

try:
    from catboost import CatBoostClassifier, CatBoostRegressor
    CLASSIFICATION_MODELS.insert(2, ("CATC", partial(CatBoostClassifier, verbose=False, random_seed=seed)))
    REGRESSION_MODELS.insert(2, ("CATR", partial(CatBoostRegressor, verbose=False, random_seed=seed)))
except ImportError:
    class _CatBoostUnavailable:
        def __init__(self, *args, **kwargs):
            pass

        def fit(self, X, y):
            raise ImportError("CatBoost is not installed; install it with `pip install catboost`.")

    CLASSIFICATION_MODELS.insert(2, ("CATC", _CatBoostUnavailable))
    REGRESSION_MODELS.insert(2, ("CATR", _CatBoostUnavailable))


def resolve_excel_path(configured: str) -> Path:
    p = Path(configured)
    if p.exists():
        return p
    here = Path(__file__).resolve().parent
    for candidate in (
        here.parent / "task" / "921" / "Data.xlsx",
        here / "Data.xlsx",
        Path("Data.xlsx"),
    ):
        if candidate.exists():
            return candidate
    raise FileNotFoundError(f"Could not find Excel file at: {configured}")


def prepare_columns(df: pd.DataFrame, feature_cols: list[str]) -> tuple[pd.DataFrame, list[str], list[str]]:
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


def detect_task(y_raw: pd.Series, configured: str) -> str:
    mode = (configured or "auto").strip().lower()
    if mode in ("classification", "regression"):
        return mode
    if not pd.api.types.is_numeric_dtype(y_raw) or pd.api.types.is_bool_dtype(y_raw):
        return "classification"
    arr = y_raw.to_numpy(dtype=float)
    n_unique = len(np.unique(arr))
    is_int_like = bool(np.all(np.isclose(arr, np.round(arr))))
    if is_int_like and (n_unique <= 10 or (n_unique <= 20 and n_unique < 0.05 * len(arr))):
        return "classification"
    return "regression"


def score_vector(est, X: np.ndarray, pos_idx: int) -> np.ndarray | None:
    if hasattr(est, "predict_proba"):
        probs = est.predict_proba(X)
        return probs[:, pos_idx]
    if hasattr(est, "decision_function"):
        dec = est.decision_function(X)
        if dec.ndim == 1:
            return dec if pos_idx == 1 else -dec
    return None


def compute_classification_metrics(y_true: np.ndarray, y_pred: np.ndarray, scores: np.ndarray | None, pos_label_val: int, is_binary: bool) -> dict:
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


def compute_regression_metrics(y_true: np.ndarray, y_pred: np.ndarray) -> dict:
    r2 = float(r2_score(y_true, y_pred))
    rmse = float(root_mean_squared_error(y_true, y_pred))
    mae = float(mean_absolute_error(y_true, y_pred))
    nz = y_true != 0
    mape = float(np.mean(np.abs((y_true[nz] - y_pred[nz]) / y_true[nz])) * 100.0) if np.any(nz) else np.nan
    return {"r2": r2, "rmse": rmse, "mae": mae, "mape": mape}


def diagnose_classification(df_raw: pd.DataFrame, target_col: str, results: pd.DataFrame) -> list[tuple[str, str]]:
    notes: list[tuple[str, str]] = [
        ("Detected task", "Classification"),
        ("Dataset shape", f"{df_raw.shape[0]:,} rows x {df_raw.shape[1]} columns (after dropping missing rows)"),
        ("Duplicate rows", f"{int(df_raw.duplicated().sum()):,}"),
    ]
    counts = df_raw[target_col].value_counts(normalize=True)
    maj_pct = float(counts.max() * 100)
    notes.append(("Majority-class baseline", f"{maj_pct:.2f}% (class '{counts.idxmax()}')"))

    valid = results.dropna(subset=["Test F1"])
    if not valid.empty:
        top_idx = valid["Test F1"].idxmax()
        top_test_f1 = float(valid.loc[top_idx, "Test F1"])
        top_model = str(valid.loc[top_idx, "Model"])
        max_gap = float(valid["F1 Gap (pp)"].max())
        overfit_models = valid[valid["F1 Gap (pp)"] > 10.0]["Model"].tolist()

        if top_test_f1 >= 0.995:
            notes.append(("LEAKAGE WARNING", f"{top_model} reached Test F1 = {top_test_f1:.4f}. Inspect predictors for target leakage or deterministic label rules."))
        elif top_test_f1 <= (maj_pct / 100.0) + 0.05:
            notes.append(("LOW SIGNAL WARNING", f"Best Test F1 is {top_test_f1:.4f} ({top_model}), barely above majority baseline ({maj_pct:.2f}%)."))
        else:
            notes.append(("Signal check", f"Best Test F1 is {top_test_f1:.4f} ({top_model}), well above majority baseline without trivial 100% leakage."))

        if overfit_models:
            notes.append(("Overfitting check", f"Models with >10 pp Train-Test F1 gap (max {max_gap:.2f} pp): {', '.join(overfit_models)}."))
        else:
            notes.append(("Overfitting check", f"No model exceeded a 10 pp Train-Test F1 gap (max {max_gap:.2f} pp)."))
    return notes


def diagnose_regression(df_raw: pd.DataFrame, target_col: str, results: pd.DataFrame) -> list[tuple[str, str]]:
    y_vals = df_raw[target_col].to_numpy(dtype=float)
    notes: list[tuple[str, str]] = [
        ("Detected task", "Regression"),
        ("Dataset shape", f"{df_raw.shape[0]:,} rows x {df_raw.shape[1]} columns (after dropping missing rows)"),
        ("Duplicate rows", f"{int(df_raw.duplicated().sum()):,}"),
        ("Target summary", f"Mean = {np.mean(y_vals):.4f}, SD = {np.std(y_vals, ddof=1):.4f}, Range = [{np.min(y_vals):.4f}, {np.max(y_vals):.4f}]"),
    ]
    valid = results.dropna(subset=["Test R2"])
    if not valid.empty:
        top_idx = valid["Test R2"].idxmax()
        top_r2 = float(valid.loc[top_idx, "Test R2"])
        top_model = str(valid.loc[top_idx, "Model"])
        max_gap = float(valid["R2 Gap (pp)"].max())
        overfit_models = valid[valid["R2 Gap (pp)"] > 15.0]["Model"].tolist()

        if top_r2 >= 0.999:
            notes.append(("LEAKAGE WARNING", f"{top_model} reached Test R2 = {top_r2:.4f}. Inspect predictors for target leakage or deterministic formulas."))
        elif top_r2 <= 0.05:
            notes.append(("LOW SIGNAL WARNING", f"Best Test R2 is {top_r2:.4f} ({top_model}), indicating weak linear/nonlinear signal."))
        else:
            notes.append(("Signal check", f"Best Test R2 is {top_r2:.4f} ({top_model}), without trivial R2 = 1.0 leakage."))

        if overfit_models:
            notes.append(("Overfitting check", f"Models with >15 pp Train-Test R2 gap (max {max_gap:.2f} pp): {', '.join(overfit_models)}."))
        else:
            notes.append(("Overfitting check", f"No model exceeded a 15 pp Train-Test R2 gap (max {max_gap:.2f} pp)."))
    return notes


def _write_block(ws, df: pd.DataFrame, start_row: int, header_fill: PatternFill, header_font: Font, thin: Border, numeric_fmt: bool = False) -> int:
    for c_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=str(col_name))
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin

    for r_offset, row_vals in enumerate(df.itertuples(index=False, name=None), 1):
        r_idx = start_row + r_offset
        for c_idx, raw_val in enumerate(row_vals, 1):
            val = None if pd.isna(raw_val) else raw_val
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = thin
            cell.alignment = Alignment(horizontal="center" if numeric_fmt else "left", vertical="center")
            if numeric_fmt and isinstance(val, float):
                col_name = str(df.columns[c_idx - 1])
                if "Gap" in col_name or "MAPE" in col_name or "Ratio" in col_name:
                    cell.number_format = "0.00"
                elif "Time" in col_name:
                    cell.number_format = "0.000"
                else:
                    cell.number_format = "0.0000"
    return start_row + len(df) + 1


def save_to_workbook(out_path: Path, results: pd.DataFrame, diagnostics: list[tuple[str, str]], split_info: pd.DataFrame, out_sheet: str = "Benchmark") -> None:
    wb = load_workbook(out_path)
    if out_sheet in wb.sheetnames:
        del wb[out_sheet]

    ws = wb.create_sheet(out_sheet)
    header_fill = PatternFill(start_color="1F3B57", end_color="1F3B57", fill_type="solid")
    sub_fill = PatternFill(start_color="245471", end_color="245471", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Border(
        left=Side(style="thin", color="D3D3D3"),
        right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"),
        bottom=Side(style="thin", color="D3D3D3"),
    )

    next_row = _write_block(ws, results, start_row=1, header_fill=header_fill, header_font=header_font, thin=thin, numeric_fmt=True)
    diag_df = pd.DataFrame(diagnostics, columns=["Diagnostic Check", "Finding"])
    next_row = _write_block(ws, diag_df, start_row=next_row + 1, header_fill=sub_fill, header_font=header_font, thin=thin, numeric_fmt=False)
    _write_block(ws, split_info, start_row=next_row + 1, header_fill=sub_fill, header_font=header_font, thin=thin, numeric_fmt=False)

    ws.freeze_panes = "B2"
    for col in ws.columns:
        width = max(len(str(c.value or "")) for c in col) + 4
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(width, 13), 42)

    with TemporaryDirectory(dir=out_path.parent) as tmp:
        temp_path = Path(tmp) / out_path.name
        wb.save(temp_path)
        os.replace(temp_path, out_path)


def main() -> None:
    input_path = resolve_excel_path(excel_path)
    df = pd.read_excel(input_path, sheet_name=sheet_name, engine="openpyxl")
    df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed:")]
    raw_rows = len(df)
    df = df.dropna().reset_index(drop=True)
    dropped_rows = raw_rows - len(df)

    target_col = target_column if target_column else df.columns[-1]
    feature_cols = [c for c in df.columns if c != target_col]
    X_df, num_cols, cat_cols = prepare_columns(df, feature_cols)

    y_raw = df[target_col]
    detected = detect_task(y_raw, task_type)

    if detected == "classification":
        if pd.api.types.is_numeric_dtype(y_raw) and not pd.api.types.is_bool_dtype(y_raw):
            y = y_raw.to_numpy()
            classes = sorted(np.unique(y).tolist())
        else:
            le = LabelEncoder()
            y = le.fit_transform(y_raw.astype(str))
            classes = list(range(len(le.classes_)))
        is_binary = len(classes) == 2
        if pos_label is not None and pos_label in classes:
            ev = pos_label
        elif 0 in classes and str(target_col).lower().startswith("failure"):
            ev = 0
        else:
            ev = classes[-1]
        _, class_counts = np.unique(y, return_counts=True)
        strat = y if class_counts.min() >= 2 else None
    else:
        y = y_raw.to_numpy(dtype=float)
        ev = "N/A"
        is_binary = False
        strat = None

    X_train_df, X_test_df, y_train, y_test = train_test_split(
        X_df, y, test_size=0.2, random_state=seed, stratify=strat, shuffle=True
    )

    transformers = []
    if num_cols:
        transformers.append(("num", "passthrough", num_cols))
    if cat_cols:
        transformers.append(("cat", OneHotEncoder(handle_unknown="ignore", sparse_output=False, max_categories=50), cat_cols))
    pre = ColumnTransformer(transformers, remainder="drop", verbose_feature_names_out=False)
    X_train = np.asarray(pre.fit_transform(X_train_df), dtype=float)
    X_test = np.asarray(pre.transform(X_test_df), dtype=float)

    model_list = CLASSIFICATION_MODELS if detected == "classification" else REGRESSION_MODELS
    rows = []
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", ConvergenceWarning)
        warnings.simplefilter("ignore", UserWarning)
        for name, ctor in model_list:
            np.random.seed(seed)
            try:
                est = ctor()
                t0 = time.perf_counter()
                est.fit(X_train, y_train)
                fit_s = time.perf_counter() - t0

                tr_pred = est.predict(X_train)
                te_pred = est.predict(X_test)

                if detected == "classification":
                    est_classes = list(est.classes_)
                    pos_idx = est_classes.index(ev) if ev in est_classes else 0
                    tr_scores = score_vector(est, X_train, pos_idx)
                    te_scores = score_vector(est, X_test, pos_idx)
                    m_tr = compute_classification_metrics(y_train, tr_pred, tr_scores, ev, is_binary)
                    m_te = compute_classification_metrics(y_test, te_pred, te_scores, ev, is_binary)
                    rows.append({
                        "Model": name,
                        "Train Acc": m_tr["accuracy"],
                        "Test Acc": m_te["accuracy"],
                        "Acc Gap (pp)": (m_tr["accuracy"] - m_te["accuracy"]) * 100.0,
                        "Train F1": m_tr["f1"],
                        "Test F1": m_te["f1"],
                        "F1 Gap (pp)": (m_tr["f1"] - m_te["f1"]) * 100.0,
                        "Test Precision": m_te["precision"],
                        "Test Recall": m_te["recall"],
                        "Test AUC": m_te["auc"],
                        "Test MCC": m_te["mcc"],
                        "Fit Time (s)": fit_s,
                        "Status": "OK",
                    })
                else:
                    m_tr = compute_regression_metrics(y_train, tr_pred)
                    m_te = compute_regression_metrics(y_test, te_pred)
                    rows.append({
                        "Model": name,
                        "Train R2": m_tr["r2"],
                        "Test R2": m_te["r2"],
                        "R2 Gap (pp)": (m_tr["r2"] - m_te["r2"]) * 100.0,
                        "Train RMSE": m_tr["rmse"],
                        "Test RMSE": m_te["rmse"],
                        "RMSE Ratio": m_te["rmse"] / m_tr["rmse"] if m_tr["rmse"] > 0 else np.nan,
                        "Test MAE": m_te["mae"],
                        "Test MAPE (%)": m_te["mape"],
                        "Fit Time (s)": fit_s,
                        "Status": "OK",
                    })
            except Exception as exc:
                if detected == "classification":
                    rows.append({
                        "Model": name, "Train Acc": np.nan, "Test Acc": np.nan, "Acc Gap (pp)": np.nan,
                        "Train F1": np.nan, "Test F1": np.nan, "F1 Gap (pp)": np.nan,
                        "Test Precision": np.nan, "Test Recall": np.nan, "Test AUC": np.nan, "Test MCC": np.nan,
                        "Fit Time (s)": np.nan, "Status": f"Skipped: {exc}",
                    })
                else:
                    rows.append({
                        "Model": name, "Train R2": np.nan, "Test R2": np.nan, "R2 Gap (pp)": np.nan,
                        "Train RMSE": np.nan, "Test RMSE": np.nan, "RMSE Ratio": np.nan,
                        "Test MAE": np.nan, "Test MAPE (%)": np.nan,
                        "Fit Time (s)": np.nan, "Status": f"Skipped: {exc}",
                    })

    sort_col = "Test F1" if detected == "classification" else "Test R2"
    res = pd.DataFrame(rows).sort_values(sort_col, ascending=False).reset_index(drop=True)
    diagnostics = (
        diagnose_classification(df, target_col, res)
        if detected == "classification"
        else diagnose_regression(df, target_col, res)
    )
    split_info = pd.DataFrame([
        ("Input file", str(input_path)),
        ("Source sheet", sheet_name),
        ("Task type", detected.capitalize()),
        ("Raw rows", raw_rows),
        ("Dropped missing rows", dropped_rows),
        ("Train rows (80%)", len(X_train_df)),
        ("Test rows (20%)", len(X_test_df)),
        ("Numeric features", ", ".join(num_cols) or "None"),
        ("Encoded categorical features", ", ".join(cat_cols) or "None"),
        ("Encoded feature count", X_train.shape[1]),
        ("Target column", target_col),
        ("Event / positive label", str(ev)),
        ("Random seed", seed),
    ], columns=["Parameter", "Value"])

    save_to_workbook(input_path, res, diagnostics, split_info, out_sheet=bench_sheet)
    print(f"Task detected: {detected.upper()}")
    print(res.to_string(index=False))
    print(f"\nSaved '{bench_sheet}' sheet into {input_path}")


if __name__ == "__main__":
    main()
