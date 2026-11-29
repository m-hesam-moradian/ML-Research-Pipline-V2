# =========================================================================================================
# [CRITICAL WARNING & PERMANENT RULE - DO NOT REMOVE THIS COMMENT UNDER ANY CIRCUMSTANCES]
# 1. PURE NATURAL DEFAULTS & ZERO SCALING:
#    Models MUST be instantiated with empty constructor arguments: LogisticRegression(), LGBMClassifier().
#    NEVER apply StandardScaler, MinMaxScaler, or any feature scaling.
# 2. SCENARIO COVERAGE:
#    Evaluate 5-Fold Stratified CV on Scenario 1 (SMOTE_Data) and Scenario 2 (data_after_vif),
#    reporting Precision, F1-Score, Accuracy, Recall, MCC, Kappa, and Class-Wise Error.
# =========================================================================================================

import os
import warnings
import pandas as pd
import numpy as np
import win32com.client
from sklearn.model_selection import StratifiedKFold
from sklearn.metrics import accuracy_score, precision_score, recall_score, f1_score, matthews_corrcoef, cohen_kappa_score
from sklearn.linear_model import LogisticRegression
from lightgbm import LGBMClassifier

warnings.filterwarnings("ignore")

# ================== Execution Controls ==================
SAVE_TO_EXCEL = True
SCENARIOS = [
    ("SMOTE", "SMOTE_Data"),
    ("No_Bal", "data_after_vif")
]

# ================== Excel Helpers ==================
def close_excel_file(filepath):
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        for wb in excel.Workbooks:
            if os.path.abspath(wb.FullName) == os.path.abspath(filepath):
                wb.Save()
                wb.Close(SaveChanges=False)
                print("[*] Saved and Closed Excel file:", filepath)
                break
    except Exception:
        pass

def open_excel_file(filepath):
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        excel.Visible = True
        excel.Workbooks.Open(os.path.abspath(filepath))
        print("[*] Opened Excel file:", filepath)
    except Exception as e:
        print("Note: Could not auto-open Excel GUI:", e)

def main():
    filepath = r"task/Data.xlsx"
    close_excel_file(filepath)

    model_factories = {
        "MLR": lambda: LogisticRegression(),
        "LGBC": lambda: LGBMClassifier()
    }

    for tag, sheet_name in SCENARIOS:
        print(f"\n{'='*70}")
        print(f"Scenario ({tag}): Reading dataset for 5-Fold CV from '{sheet_name}'")
        print(f"{'='*70}")
        df = pd.read_excel(filepath, sheet_name=sheet_name)
        target_column = df.columns[-1]
        X_raw = df.drop(columns=[target_column]).values
        y = df[target_column].values

        n_splits = 5
        skf = StratifiedKFold(n_splits=n_splits, shuffle=True, random_state=42)
        splits = list(skf.split(X_raw, y))

        metrics_df_dict = {}
        df_reordered_dict = {}
        K = len(np.unique(y))
        avg_mode = "binary" if K == 2 else "macro"

        for model_name, factory in model_factories.items():
            print(f"\nEvaluating 5-Fold Cross Validation for: {model_name} ({tag})...")
            fold_records = []

            for fold_idx, (train_idx, test_idx) in enumerate(splits, 1):
                X_tr, X_te = X_raw[train_idx], X_raw[test_idx]
                y_tr, y_te = y[train_idx], y[test_idx]

                m = factory()
                m.fit(X_tr, y_tr)
                pred = m.predict(X_te)

                acc = float(accuracy_score(y_te, pred))
                prec = float(precision_score(y_te, pred, average=avg_mode, zero_division=0))
                rec = float(recall_score(y_te, pred, average=avg_mode, zero_division=0))
                f1 = float(f1_score(y_te, pred, average=avg_mode, zero_division=0))
                mcc = float(matthews_corrcoef(y_te, pred))
                kappa = float(cohen_kappa_score(y_te, pred))
                cwe = float(1.0 - rec)

                fold_records.append({
                    "Fold": fold_idx,
                    "Accuracy": round(acc, 6),
                    "Precision": round(prec, 6),
                    "Recall": round(rec, 6),
                    "F1 Score": round(f1, 6),
                    "MCC": round(mcc, 6),
                    "Kappa": round(kappa, 6),
                    "Class-Wise Error": round(cwe, 6)
                })

            df_m = pd.DataFrame(fold_records)
            metrics_df_dict[model_name] = df_m

            # Identify Best Fold
            best_fold_idx = int(df_m.loc[df_m["Accuracy"].idxmax(), "Fold"]) - 1
            best_test_idx = splits[best_fold_idx][1]
            rem_idx = df.index.difference(best_test_idx)

            # Place Best Fold test set in the last 20% of rows
            df_reordered = pd.concat([df.loc[rem_idx], df.loc[best_test_idx]], axis=0).reset_index(drop=True)
            df_reordered_dict[model_name] = df_reordered
            print(f"[+] {model_name} ({tag}): Best Fold = Fold {best_fold_idx + 1} (Accuracy = {df_m.loc[best_fold_idx, 'Accuracy']:.6f}, Precision = {df_m.loc[best_fold_idx, 'Precision']:.6f}, F1 = {df_m.loc[best_fold_idx, 'F1 Score']:.6f})")

        # Overall Summary Table
        summary_list = []
        for model_name, m_df in metrics_df_dict.items():
            best_row = m_df.loc[m_df["Accuracy"].idxmax()]
            summary_row = {
                "Model": model_name,
                "Best Fold": int(best_row["Fold"]),
                "Best Accuracy": round(float(best_row["Accuracy"]), 6),
                "Best Precision": round(float(best_row["Precision"]), 6),
                "Best Recall": round(float(best_row["Recall"]), 6),
                "Best F1": round(float(best_row["F1 Score"]), 6),
                "Best MCC": round(float(best_row["MCC"]), 6),
            }
            for col_name, prefix in [
                ("Accuracy", "Accuracy"),
                ("Precision", "Precision"),
                ("Recall", "Recall"),
                ("F1 Score", "F1"),
                ("MCC", "MCC")
            ]:
                mean_v = float(m_df[col_name].mean())
                std_v = float(m_df[col_name].std(ddof=1))
                summary_row[f"Mean {prefix}"] = round(mean_v, 6)
                summary_row[f"Std {prefix}"] = round(std_v, 6)
                lbl = "F1 Score" if prefix == "F1" else prefix
                summary_row[f"{lbl} (Mean ± SD)"] = f"{mean_v:.4f} ± {std_v:.4f}"
            summary_list.append(summary_row)

        summary_df = pd.DataFrame(summary_list)

        print(f"\n================== K-FOLD RESULTS SUMMARY ({tag}) ==================")
        print(summary_df.to_string(index=False))
        print("=" * 70)

        if SAVE_TO_EXCEL:
            close_excel_file(filepath)
            with pd.ExcelWriter(filepath, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                for model_name in model_factories.keys():
                    metrics_df_dict[model_name].to_excel(writer, sheet_name=f"{model_name}_Metrics({tag})", index=False)
                    df_reordered_dict[model_name].to_excel(writer, sheet_name=f"Data_after_KFold_{model_name}({tag})", index=False)
                summary_df.to_excel(writer, sheet_name=f"KFold_Summary({tag})", index=False)
            print(f"[+] Saved 5-Fold CV sheets for tag ({tag}) to {filepath}")

    # open_excel_file(filepath)

if __name__ == "__main__":
    main()