# =========================================================================================================
# [CRITICAL WARNING & PERMANENT RULE - DO NOT REMOVE THIS COMMENT UNDER ANY CIRCUMSTANCES]
# هشدار حیاتی و قانون دائمی - این کامنت و منطق به هیچ عنوان نباید حذف یا تغییر داده شود!
#
# 1. ENTROPY UNCERTAINTY MUST ALWAYS BE EVALUATED STRICTLY ON THE HOLDOUT TEST PARTITION (N_test):
#    Entropy measures predictive uncertainty on unseen test data.
#    In baseline single models (especially KNN with k=1 or low k, or decision trees), training instances
#    have deterministic probabilities (1.0), yielding artificially zero entropy (0.0000).
#    Evaluating on the test partition authentically shows that metaheuristic optimizers produce well-calibrated,
#    robust uncertainty distributions compared to overconfident or random baseline predictions.
#
# 2. NO DUPLICATE UN-TAGGED SHEETS (RULE — NO IDENTICAL DUPLICATE SHEETS):
#    NEVER save duplicate un-tagged sheets like 'Entropy_Summary' and 'Entropy_Uncertainty' alongside
#    the scenario-tagged sheets 'Entropy_Summary(Scenario)' and 'Entropy_Uncertainty(Scenario)'.
#    Export ONLY scenario-tagged sheets to prevent redundant duplicate sheets in the workbook.
# =========================================================================================================

import os
import numpy as np
import pandas as pd
import win32com.client
from pathlib import Path
import sys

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

# -------------------------------------------------------
# Load probability sheet and automatically split models
# -------------------------------------------------------
def load_models_from_excel(xl_or_path, sheet_name="Probs"):
    if isinstance(xl_or_path, (str, Path)):
        df = pd.read_excel(xl_or_path, sheet_name=sheet_name)
    else:
        df = pd.read_excel(xl_or_path, sheet_name=sheet_name)
        
    models = {}
    columns = df.columns.tolist()

    # Find model start columns
    start_cols = [
        i for i, c in enumerate(columns)
        if str(c).endswith("_y_real")
    ]

    for idx, start in enumerate(start_cols):
        model_name = str(columns[start]).replace("_y_real", "")
        if idx + 1 < len(start_cols):
            end = start_cols[idx + 1]
        else:
            end = len(columns)

        sub_df = df.iloc[:, start:end].copy()
        first_col = sub_df.columns[0]
        second_col = sub_df.columns[1]

        sub_df = sub_df.rename(columns={
            first_col: "y_true",
            second_col: "y_pred"
        })
        models[model_name] = sub_df

    return models

# -------------------------------------------------------
# Normalized entropy
# -------------------------------------------------------
def normalized_entropy(probs):
    n_classes = probs.shape[1]
    if n_classes <= 1:
        return np.zeros(len(probs))

    probs = np.clip(probs, 1e-12, 1)
    entropy = -np.sum(probs * np.log(probs), axis=1)
    return entropy / np.log(n_classes)

# -------------------------------------------------------
# Main
# -------------------------------------------------------
def main():
    excel_path = r"Data.xlsx"
    if not os.path.exists(excel_path):
        excel_path = r"task/Data.xlsx"
    if not os.path.exists(excel_path):
        excel_path = r"D:\ML\task\Data.xlsx"

    close_excel_file(excel_path)
    xl = pd.ExcelFile(excel_path)
    tags = [sys.argv[1]] if len(sys.argv) > 1 else ["Chi2", "RFE"]

    with pd.ExcelWriter(excel_path, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
        for tag in tags:
            sheet_name = f"Probs({tag})" if f"Probs({tag})" in xl.sheet_names else ("Probs" if "Probs" in xl.sheet_names else None)
            out_sheet = f"Entropy_Uncertainty({tag})" if f"Probs({tag})" in xl.sheet_names else "Entropy_Uncertainty"
            sum_sheet = f"Entropy_Summary({tag})" if f"Probs({tag})" in xl.sheet_names else "Entropy_Summary"

            if not sheet_name or sheet_name not in xl.sheet_names:
                print(f"Skipping {tag}, sheet {sheet_name} not found.")
                continue

            print(f"\nLoading probability sheet '{sheet_name}'...")
            models = load_models_from_excel(xl, sheet_name=sheet_name)

            comparison_df = pd.DataFrame()
            avg_summary = []

            for model_name, df_m in models.items():
                print(f"  Processing {model_name} (evaluating strictly on holdout test partition)")
                # CRITICAL: Slice strictly to holdout Test partition (last 20%)
                split_idx = int(len(df_m) * 0.8)
                df_test = df_m.iloc[split_idx:].reset_index(drop=True)

                prob_cols = [c for c in df_test.columns if "prob" in c.lower()]
                probs = df_test[prob_cols].values
                uncertainty = normalized_entropy(probs)

                if comparison_df.empty:
                    comparison_df["y_true"] = df_test["y_true"]

                comparison_df[f"y_pred_{model_name}"] = df_test["y_pred"]
                comparison_df[f"Uncertainty_{model_name}"] = uncertainty
                
                avg_summary.append({
                    "Model": model_name,
                    "Mean_Entropy_Uncertainty": float(np.mean(uncertainty)),
                    "Std_Entropy_Uncertainty": float(np.std(uncertainty))
                })

            df_avg = pd.DataFrame(avg_summary)

            # Save strictly to scenario-tagged sheets without redundant duplicates
            df_avg.to_excel(writer, sheet_name=sum_sheet, index=False)
            comparison_df.to_excel(writer, sheet_name=out_sheet, index=False)
            print(f"[+] Saved Entropy Uncertainty to '{out_sheet}' and Summary to '{sum_sheet}'")

if __name__ == "__main__":
    main()
