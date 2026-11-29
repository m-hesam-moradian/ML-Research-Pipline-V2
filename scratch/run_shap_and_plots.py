import os
import warnings
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import shap
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import roc_curve, auc, confusion_matrix
from lightgbm import LGBMClassifier

warnings.filterwarnings("ignore")

# Strict Publication Plot Standards: Times New Roman + Editable SVG + Zero Titles
plt.rcParams["font.family"] = "serif"
plt.rcParams["font.serif"] = ["Times New Roman", "DejaVu Serif", "serif"]
plt.rcParams["mathtext.fontset"] = "stix"
plt.rcParams["svg.fonttype"] = "none"
plt.rcParams["axes.unicode_minus"] = False

EXCEL_PATH = r"task/Data.xlsx"
HYPER_PATH = r"task/HyperIteration.xlsx"
PLOTS_DIR = r"task/plots"
os.makedirs(PLOTS_DIR, exist_ok=True)

CLASS_NAMES = {
    0: "High_Shift (0)",
    1: "Low_Shift (1)",
    2: "Moderate_Shift (2)",
}
CLASS_SHORT = ["High_Shift", "Low_Shift", "Moderate_Shift"]
CLASS_COLORS = ["#1B4F72", "#117A65", "#B03A2E"]


def enforce_tnr_no_titles(fig):
    """Strip any figure/axes titles and enforce Times New Roman on every text artist."""
    if getattr(fig, "_suptitle", None) is not None:
        fig._suptitle.set_text("")
    for ax in fig.axes:
        ax.set_title("")
        for txt in ax.findobj(matplotlib.text.Text):
            txt.set_fontfamily("Times New Roman")
    for txt in fig.findobj(matplotlib.text.Text):
        txt.set_fontfamily("Times New Roman")


def save_dual_figure(fig, basename):
    enforce_tnr_no_titles(fig)
    png_path = os.path.join(PLOTS_DIR, f"{basename}.png")
    svg_path = os.path.join(PLOTS_DIR, f"{basename}.svg")
    fig.savefig(png_path, dpi=300, bbox_inches="tight")
    fig.savefig(svg_path, bbox_inches="tight")
    plt.close(fig)
    print(f"  [+] Saved dual plot: {png_path} & {svg_path}", flush=True)


def write_styled_df(ws, df, start_row=1, start_col=1, header_fill="1F4E78"):
    thin = Border(
        left=Side(style="thin", color="D3D3D3"),
        right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"),
        bottom=Side(style="thin", color="D3D3D3"),
    )
    h_fill = PatternFill(start_color=header_fill, end_color=header_fill, fill_type="solid")
    h_font = Font(bold=True, color="FFFFFF")
    for c_i, col_name in enumerate(df.columns):
        cell = ws.cell(row=start_row, column=start_col + c_i, value=str(col_name))
        cell.fill = h_fill
        cell.font = h_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin
    for r_i in range(len(df)):
        for c_i in range(len(df.columns)):
            val = df.iloc[r_i, c_i]
            if isinstance(val, np.integer):
                val = int(val)
            elif isinstance(val, np.floating):
                val = float(val)
            cell = ws.cell(row=start_row + 1 + r_i, column=start_col + c_i, value=val)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin
            if isinstance(val, float):
                cell.number_format = "0.000000"


def autofit_ws(ws, min_w=12, max_w=42):
    for col_cells in ws.columns:
        max_len = 0
        col_letter = openpyxl.utils.get_column_letter(col_cells[0].column)
        for cell in col_cells[:min(len(col_cells), 200)]:
            v = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(v))
        ws.column_dimensions[col_letter].width = max(min_w, min(max_w, max_len + 3))


def plot_convergence_curves(xl_hyper):
    print("\n[*] Plotting HEOA 200-iteration convergence curves...", flush=True)
    for sc_tag in ["SMOTE", "No_Bal"]:
        df_mlr = pd.read_excel(xl_hyper, f"MLR({sc_tag}) + HEOA")
        df_lgbc = pd.read_excel(xl_hyper, f"LGBC({sc_tag}) + HEOA")
        fig, ax = plt.subplots(figsize=(6.8, 4.4))
        ax.plot(df_mlr["Iteration"], df_mlr["Convergence_Fitness"], color="#1F4E78", linewidth=2.0, label="MLR + HEOA")
        ax.plot(df_lgbc["Iteration"], df_lgbc["Convergence_Fitness"], color="#B03A2E", linewidth=2.0, linestyle="--", label="LGBC + HEOA")
        ax.set_xlabel("Iteration", fontsize=11, fontweight="bold")
        ax.set_ylabel("Convergence Fitness (F1-Score)", fontsize=11, fontweight="bold")
        ax.set_xlim(1, 200)
        ax.grid(True, linestyle=":", alpha=0.5)
        ax.legend(frameon=True, fontsize=10, loc="lower right")
        ax.tick_params(labelsize=10)
        save_dual_figure(fig, f"Convergence_HEOA_{sc_tag}")


def plot_roc_and_cm_and_entropy(xl):
    print("\n[*] Plotting ROC curves, Confusion Matrices, and Entropy distributions...", flush=True)
    scenarios = [
        ("SMOTE", 6055, ["MLR(SMOTE)", "MLR(SMOTE) + HEOA", "LGBC(SMOTE)", "LGBC(SMOTE) + HEOA"]),
        ("No_Bal", 5600, ["MLR(No_Bal)", "MLR(No_Bal) + HEOA", "LGBC(No_Bal)", "LGBC(No_Bal) + HEOA"]),
    ]
    palette = ["#5D6D7E", "#1F4E78", "#B7950B", "#B03A2E"]
    linestyles = [":", "-", "-.", "--"]

    for sc_tag, split_idx, model_sheets in scenarios:
        df_probs = pd.read_excel(xl, f"Probs({sc_tag})").iloc[split_idx:].reset_index(drop=True)
        # 1. Weighted OvR / Macro ROC Comparison across the 4 models
        fig, ax = plt.subplots(figsize=(6.6, 5.0))
        grid_fpr = np.linspace(0.0, 1.0, 400)
        for idx, m_sheet in enumerate(model_sheets):
            y_r = df_probs[f"{m_sheet}_y_real"].values.astype(int)
            p_mat = df_probs[[f"{m_sheet}_prob_0", f"{m_sheet}_prob_1", f"{m_sheet}_prob_2"]].values
            n_k = np.bincount(y_r, minlength=3).astype(float)
            mean_tpr = np.zeros_like(grid_fpr)
            auc_list = []
            for k in range(3):
                fpr_k, tpr_k, _ = roc_curve((y_r == k).astype(int), p_mat[:, k])
                auc_list.append(auc(fpr_k, tpr_k))
                mean_tpr += (n_k[k] / len(y_r)) * np.interp(grid_fpr, fpr_k, tpr_k)
            mean_tpr[0] = 0.0
            mean_tpr[-1] = 1.0
            w_auc = float(np.sum(n_k * np.array(auc_list)) / len(y_r))
            lbl = m_sheet.replace(f"({sc_tag})", "") + f" (AUC = {w_auc:.4f})"
            ax.plot(grid_fpr, mean_tpr, color=palette[idx], linestyle=linestyles[idx], linewidth=2.0, label=lbl)
        ax.plot([0, 1], [0, 1], color="#808B96", linestyle=":", linewidth=1.0)
        ax.set_xlabel("False Positive Rate", fontsize=11, fontweight="bold")
        ax.set_ylabel("True Positive Rate", fontsize=11, fontweight="bold")
        ax.set_xlim(-0.01, 1.01)
        ax.set_ylim(-0.01, 1.02)
        ax.grid(True, linestyle=":", alpha=0.5)
        ax.legend(frameon=True, fontsize=9.5, loc="lower right")
        ax.tick_params(labelsize=10)
        save_dual_figure(fig, f"ROC_Comparison_{sc_tag}")

        # 2. Confusion Matrix 2x2 grid (Test N=1400, zero titles)
        fig, axes = plt.subplots(2, 2, figsize=(9.2, 7.6))
        for idx, m_sheet in enumerate(model_sheets):
            ax = axes[idx // 2, idx % 2]
            y_r = df_probs[f"{m_sheet}_y_real"].values.astype(int)
            y_p = df_probs[f"{m_sheet}_y_pred"].values.astype(int)
            cm = confusion_matrix(y_r, y_p, labels=[0, 1, 2])
            im = ax.imshow(cm, cmap="Blues", aspect="auto")
            thresh = cm.max() * 0.55
            for r_i in range(3):
                for c_i in range(3):
                    ax.text(
                        c_i, r_i, f"{cm[r_i, c_i]}",
                        ha="center", va="center",
                        color="white" if cm[r_i, c_i] > thresh else "black",
                        fontsize=10.5, fontweight="bold"
                    )
            ax.set_xticks([0, 1, 2])
            ax.set_yticks([0, 1, 2])
            ax.set_xticklabels(CLASS_SHORT, fontsize=8.5)
            ax.set_yticklabels(CLASS_SHORT, fontsize=8.5)
            short_m = m_sheet.replace(f"({sc_tag})", "")
            ax.set_xlabel(f"Predicted ({short_m})", fontsize=9.5, fontweight="bold")
            ax.set_ylabel("Actual Class", fontsize=9.5, fontweight="bold")
        plt.tight_layout(w_pad=2.2, h_pad=2.0)
        save_dual_figure(fig, f"ConfusionMatrices_{sc_tag}")

        # 3. Entropy Uncertainty Distribution (Test N=1400)
        df_ent = pd.read_excel(xl, f"Entropy_Uncertainty({sc_tag})")
        fig, ax = plt.subplots(figsize=(7.0, 4.5))
        data_boxes = [df_ent[f"Uncertainty_{m}"].values for m in model_sheets]
        labels_short = [m.replace(f"({sc_tag})", "") for m in model_sheets]
        bp = ax.boxplot(
            data_boxes, patch_artist=True, showfliers=False,
            medianprops={"color": "#111111", "linewidth": 1.8},
            whiskerprops={"linewidth": 1.2}, capprops={"linewidth": 1.2}
        )
        for patch, c in zip(bp["boxes"], ["#D5D8DC", "#5499C7", "#F7DC6F", "#CD6155"]):
            patch.set_facecolor(c)
            patch.set_alpha(0.85)
        ax.set_xticklabels(labels_short, fontsize=9.5, fontweight="bold")
        ax.set_ylabel("Normalized Shannon Entropy", fontsize=11, fontweight="bold")
        ax.grid(True, axis="y", linestyle=":", alpha=0.5)
        ax.tick_params(labelsize=10)
        save_dual_figure(fig, f"Entropy_Distribution_{sc_tag}")


def plot_shap_stacked_bar(df_class_means, feat_order, basename):
    """Plot clean Top-15 stacked mean |SHAP| bar plot across classes with Times New Roman & zero titles."""
    top_feats = feat_order[:15][::-1]
    sub = df_class_means.set_index("Feature").loc[top_feats]
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    y_pos = np.arange(len(top_feats))
    left = np.zeros(len(top_feats))
    for k in range(3):
        vals = sub[f"MeanAbs_C{k}"].values
        ax.barh(y_pos, vals, left=left, color=CLASS_COLORS[k], height=0.68, label=CLASS_NAMES[k], edgecolor="white", linewidth=0.4)
        left = left + vals
    ax.set_yticks(y_pos)
    ax.set_yticklabels(top_feats, fontsize=9.5)
    ax.set_xlabel("Mean(|SHAP Value|) Across Classes", fontsize=11, fontweight="bold")
    ax.grid(True, axis="x", linestyle=":", alpha=0.45)
    ax.legend(frameon=True, fontsize=9.5, loc="lower right")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout()
    save_dual_figure(fig, basename)


def plot_shap_beeswarm_class0(shap_c0, X_te_df, basename):
    """Plot official SHAP Beeswarm for High_Shift (Class 0) with Times New Roman, zero title, editable SVG."""
    plt.figure(figsize=(7.6, 5.2))
    shap.summary_plot(shap_c0, X_te_df, max_display=15, show=False, plot_size=(7.6, 5.2))
    fig = plt.gcf()
    ax = plt.gca()
    ax.set_xlabel("SHAP Value (Impact on High_Shift Class 0)", fontsize=10.5, fontweight="bold")
    plt.tight_layout()
    save_dual_figure(fig, basename)


def run_shap_analysis():
    print("\n[*] Computing Multi-Class SHAP Sensitivity strictly on Test_Data (N=1400)...", flush=True)
    xl = pd.ExcelFile(EXCEL_PATH)
    xl_hyper = pd.ExcelFile(HYPER_PATH)
    df_opt_sum = pd.read_excel(xl_hyper, "Optimization_Summary", keep_default_na=False)

    df_smote = pd.read_excel(xl, "SMOTE_Data")
    df_nobal = pd.read_excel(xl, "data_after_vif")
    cols = list(df_nobal.columns)
    df_test = pd.read_excel(xl, "Test_Data")[cols]
    target_col = cols[-1]
    feat_cols = cols[:-1]

    X_te_df = df_test[feat_cols].copy()
    X_te = X_te_df.values
    y_te = df_test[target_col].values.astype(int)
    classes = [0, 1, 2]

    shap_runs = [
        ("SMOTE", "MLR", "MLR(SMOTE) + HEOA", df_smote, "data/SMOTE/model2.npt", False),
        ("SMOTE", "LGBC", "LGBC(SMOTE) + HEOA", df_smote, "data/SMOTE/model4.npt", True),
        ("No_Bal", "MLR", "MLR(No_Bal) + HEOA", df_nobal, "data/No_Bal/model2.npt", False),
        ("No_Bal", "LGBC", "LGBC(No_Bal) + HEOA", df_nobal, "data/No_Bal/model4.npt", True),
    ]

    summary_rows = []
    detail_rows = []

    for sc_tag, mod_type, model_label, df_tr, npt_path, is_tree in shap_runs:
        X_tr_df = df_tr[feat_cols].copy()
        X_tr = X_tr_df.values
        y_tr = df_tr[target_col].values.astype(int)

        row_meta = df_opt_sum[
            (df_opt_sum["Scenario"] == sc_tag) &
            (df_opt_sum["Model"] == mod_type) &
            (df_opt_sum["Optimizer"] == "HEOA")
        ].iloc[0]

        if not is_tree:
            model = LogisticRegression(
                C=float(row_meta["Param_1_Val"]),
                tol=float(row_meta["Param_2_Val"]),
                max_iter=int(round(float(row_meta["Param_3_Val"]))),
            )
            model.fit(X_tr, y_tr)
            # Verify live fit matches model2.npt on Test partition
            saved_npt = np.loadtxt(npt_path)
            assert np.array_equal(model.predict(X_te), saved_npt[len(X_tr):, 1].astype(int)), f"MLR live mismatch on {sc_tag}"
            masker = shap.maskers.Independent(data=X_tr_df.sample(n=min(len(X_tr_df), 300), random_state=42))
            explainer = shap.LinearExplainer(model, masker=masker)
            shap_mat = explainer(X_te_df).values
            if shap_mat.ndim == 2:
                shap_mat = shap_mat[:, :, np.newaxis]
        else:
            model = LGBMClassifier(
                learning_rate=float(row_meta["Param_1_Val"]),
                min_child_samples=int(round(float(row_meta["Param_2_Val"]))),
                min_split_gain=float(row_meta["Param_3_Val"]),
                verbose=-1, n_jobs=4
            )
            model.fit(X_tr, y_tr)
            saved_npt = np.loadtxt(npt_path)
            assert np.array_equal(model.predict(X_te), saved_npt[len(X_tr):, 1].astype(int)), f"LGBC live mismatch on {sc_tag}"
            explainer = shap.TreeExplainer(model)
            sv_raw = explainer.shap_values(X_te_df, check_additivity=False)
            if isinstance(sv_raw, list):
                shap_mat = np.stack(sv_raw, axis=-1)
            else:
                shap_mat = np.asarray(sv_raw)

        assert shap_mat.shape == (len(X_te_df), len(feat_cols), 3), f"Unexpected SHAP shape: {shap_mat.shape}"

        class_means_rows = []
        for f_idx, feat in enumerate(feat_cols):
            c_means = [float(np.mean(np.abs(shap_mat[:, f_idx, k]))) for k in range(3)]
            overall_mean = float(np.mean(np.abs(shap_mat[:, f_idx, :])))
            class_means_rows.append({
                "Scenario": sc_tag,
                "Model": model_label,
                "Feature": feat,
                "Mean_Abs_SHAP_Overall": overall_mean,
                "MeanAbs_C0": c_means[0],
                "MeanAbs_C1": c_means[1],
                "MeanAbs_C2": c_means[2],
            })
            f_vals = X_te_df[feat].values
            f_std = np.std(f_vals)
            for k in classes:
                sc_vec = shap_mat[:, f_idx, k]
                s_std = np.std(sc_vec)
                corr = float(np.corrcoef(f_vals, sc_vec)[0, 1]) if (f_std > 0 and s_std > 0) else 0.0
                detail_rows.append({
                    "Scenario": sc_tag,
                    "Model": model_label,
                    "Class": CLASS_NAMES[k],
                    "Feature": feat,
                    "Mean_Abs_SHAP": float(np.mean(np.abs(sc_vec))),
                    "Max_SHAP": float(np.max(sc_vec)),
                    "Min_SHAP": float(np.min(sc_vec)),
                    "Impact_Range": float(np.max(sc_vec) - np.min(sc_vec)),
                    "Feature_Correlation": corr,
                })

        df_m_sum = pd.DataFrame(class_means_rows).sort_values("Mean_Abs_SHAP_Overall", ascending=False).reset_index(drop=True)
        summary_rows.append(df_m_sum)
        print(f"\n  --- Top 8 SHAP Features: {model_label} (Test N={len(X_te_df)}) ---")
        print(df_m_sum.head(8)[["Feature", "Mean_Abs_SHAP_Overall", "MeanAbs_C0", "MeanAbs_C1", "MeanAbs_C2"]].to_string(index=False), flush=True)

        tag_slug = f"{mod_type}_HEOA_{sc_tag}"
        plot_shap_stacked_bar(df_m_sum, df_m_sum["Feature"].tolist(), f"SHAP_Importance_{tag_slug}")
        plot_shap_beeswarm_class0(shap_mat[:, :, 0], X_te_df, f"SHAP_Beeswarm_HighShift_{tag_slug}")

    df_shap_summary = pd.concat(summary_rows, ignore_index=True).rename(columns={
        "MeanAbs_C0": "Mean_Abs_SHAP_High_Shift_0",
        "MeanAbs_C1": "Mean_Abs_SHAP_Low_Shift_1",
        "MeanAbs_C2": "Mean_Abs_SHAP_Moderate_Shift_2",
    })
    df_shap_details = pd.DataFrame(detail_rows)

    wb = openpyxl.load_workbook(EXCEL_PATH)
    for s_name, df_s, color in [
        ("SHAP_Summary", df_shap_summary, "1F4E78"),
        ("SHAP_Class_Details", df_shap_details, "2F5597"),
    ]:
        if s_name in wb.sheetnames:
            del wb[s_name]
        ws = wb.create_sheet(s_name)
        write_styled_df(ws, df_s, start_row=1, start_col=1, header_fill=color)
        autofit_ws(ws)

    print("\nSaving SHAP sheets to task/Data.xlsx...", flush=True)
    wb.save(EXCEL_PATH)
    print("[+] Saved SHAP_Summary & SHAP_Class_Details to task/Data.xlsx!", flush=True)

    plot_convergence_curves(xl_hyper)
    plot_roc_and_cm_and_entropy(xl)
    print("\n[+] All SHAP tables and publication figures completed cleanly!")


if __name__ == "__main__":
    run_shap_analysis()
