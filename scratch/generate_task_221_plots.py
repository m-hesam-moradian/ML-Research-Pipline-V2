# ==============================================================================
# [CRITICAL WARNING & PERMANENT RULE - DO NOT REMOVE THIS COMMENT]
# Publication Figure Standards (Individual Standalone Figures):
# 1. Font: STRICTLY 'Times New Roman' across all axes, ticks, labels, text, legends.
# 2. Dual Output: Save EVERY individual figure as BOTH 300 DPI PNG and editable SVG
#    (plt.rcParams['svg.fonttype'] = 'none') into task/plots/<Category>/.
# 3. ZERO TITLES: Never call ax.set_title(...) or fig.suptitle(...), and never use
#    multi-panel combined grids when individual figures are required.
# 4. Multiclass (K=3): Discrete pastel region colormap + high-contrast markers.
# 5. Strictly READ-ONLY on task/Data.xlsx (never modify the workbook).
# ==============================================================================

import os
import shutil
import warnings
warnings.filterwarnings("ignore")

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import ListedColormap
from matplotlib.patches import Ellipse
import matplotlib.transforms as transforms
import numpy as np
import openpyxl
import pandas as pd
from sklearn.decomposition import PCA
from sklearn.discriminant_analysis import QuadraticDiscriminantAnalysis
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import auc, confusion_matrix, roc_curve
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import StandardScaler

# Strict Publication RcParams
plt.rcParams["font.family"] = "serif"
plt.rcParams["font.serif"] = ["Times New Roman", "DejaVu Serif", "serif"]
plt.rcParams["mathtext.fontset"] = "stix"
plt.rcParams["svg.fonttype"] = "none"
plt.rcParams["axes.labelsize"] = 11.5
plt.rcParams["xtick.labelsize"] = 10
plt.rcParams["ytick.labelsize"] = 10
plt.rcParams["legend.fontsize"] = 9.5

BASE_DIR = r"f:\ML - V2"
EXCEL_PATH = os.path.join(BASE_DIR, "task", "Data.xlsx")
PLOTS_DIR = os.path.join(BASE_DIR, "task", "plots")

CLASS_NAMES = {0: "Moderate (0)", 1: "Optimal (1)", 2: "Poor (2)"}
PASTEL_BG = ListedColormap(["#D6E4F0", "#FCF0CF", "#FADBD8"])
SCATTER_COLORS = ["#1F4E79", "#D35400", "#900C3F"]
MARKERS = ["o", "s", "^"]
MODEL_COLORS = ["#1F4E79", "#2E86AB", "#900C3F", "#E67E22"]


def safe_name(name):
    return (
        name.replace("(", "_")
        .replace(")", "")
        .replace(" + ", "_")
        .replace(" ", "_")
        .replace("__", "_")
        .strip("_")
    )


def save_dual(fig, subdir, stem):
    out_dir = os.path.join(PLOTS_DIR, subdir)
    os.makedirs(out_dir, exist_ok=True)
    png_path = os.path.join(out_dir, f"{stem}.png")
    svg_path = os.path.join(out_dir, f"{stem}.svg")
    fig.savefig(png_path, dpi=300, bbox_inches="tight")
    fig.savefig(svg_path, bbox_inches="tight")
    plt.close(fig)


def load_model_arrays(wb, sname):
    ws = wb[sname]
    yr = np.array([ws.cell(r, 1).value for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=int)
    yp = np.array([ws.cell(r, 2).value for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=int)
    pr = np.array([[ws.cell(r, c).value for c in (3, 4, 5)] for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value is not None], dtype=float)
    params = {
        str(ws.cell(r, 7).value): float(ws.cell(r, 8).value)
        for r in range(3, 6)
        if ws.cell(r, 7).value is not None and ws.cell(r, 8).value is not None
    }
    return yr, yp, pr, params


def plot_confidence_ellipse(x, y, ax, n_std=1.96, facecolor="none", **kwargs):
    if len(x) < 3 or np.std(x) == 0 or np.std(y) == 0:
        return None
    cov = np.cov(x, y)
    pearson = cov[0, 1] / np.sqrt(cov[0, 0] * cov[1, 1])
    ell_radius_x = np.sqrt(1 + pearson)
    ell_radius_y = np.sqrt(1 - pearson)
    ellipse = Ellipse((0, 0), width=ell_radius_x * 2, height=ell_radius_y * 2, facecolor=facecolor, **kwargs)
    scale_x = np.sqrt(cov[0, 0]) * n_std
    scale_y = np.sqrt(cov[1, 1]) * n_std
    transf = transforms.Affine2D().rotate_deg(45).scale(scale_x, scale_y).translate(np.mean(x), np.mean(y))
    ellipse.set_transform(transf + ax.transData)
    return ax.add_patch(ellipse)


def top_cam_features(df_cam, model_cols, n_top=2):
    macro = df_cam[df_cam["Category"] == "Macro Mean (All Categories)"].copy()
    macro["AvgCAM"] = macro[model_cols].mean(axis=1)
    return macro.sort_values("AvgCAM", ascending=False).head(n_top)["Feature"].tolist()


# ==============================================================================
# 1. INDIVIDUAL MULTICLASS DECISION BOUNDARIES (Top-2 CAM & 2D PCA)
# ==============================================================================
def make_individual_decision_boundaries(wb, tag, df_mlr, df_qda, df_cam):
    models = [f"MLR({tag})", f"MLR({tag}) + POA", f"QDA({tag})", f"QDA({tag}) + POA"]
    f1, f2 = top_cam_features(df_cam, models, n_top=2)
    rng = np.random.default_rng(42)

    for mname in models:
        df_src = df_mlr if "MLR" in mname else df_qda
        yr, _, _, params = load_model_arrays(wb, mname)
        sp = int(len(yr) * 0.8)

        # A) Top-2 CAM Features Decision Boundary
        X2 = df_src[[f1, f2]].values
        X2_tr, X2_te = X2[:sp], X2[sp:]
        y_tr, y_te = yr[:sp], yr[sp:]

        if "MLR" in mname:
            clf = Pipeline([
                ("scaler", StandardScaler()),
                ("clf", LogisticRegression(C=params.get("C", 1.0), tol=params.get("tol", 1e-4))),
            ])
        else:
            clf = QuadraticDiscriminantAnalysis(reg_param=params.get("reg_param", 0.0), tol=params.get("tol", 1e-4))
        clf.fit(X2_tr, y_tr)

        x_pad = (X2[:, 0].max() - X2[:, 0].min()) * 0.06
        y_pad = (X2[:, 1].max() - X2[:, 1].min()) * 0.06
        xx, yy = np.meshgrid(
            np.linspace(X2[:, 0].min() - x_pad, X2[:, 0].max() + x_pad, 350),
            np.linspace(X2[:, 1].min() - y_pad, X2[:, 1].max() + y_pad, 350),
        )
        Z = clf.predict(np.c_[xx.ravel(), yy.ravel()]).reshape(xx.shape)

        fig, ax = plt.subplots(figsize=(6.8, 5.4))
        ax.contourf(xx, yy, Z, levels=[-0.5, 0.5, 1.5, 2.5], cmap=PASTEL_BG, alpha=0.72)
        ax.contour(xx, yy, Z, levels=[0.5, 1.5], colors="#555555", linewidths=0.85, linestyles="--")

        sub_idx = rng.choice(len(X2_te), size=min(550, len(X2_te)), replace=False)
        for c in [0, 1, 2]:
            mask = (y_te[sub_idx] == c)
            ax.scatter(
                X2_te[sub_idx][mask, 0], X2_te[sub_idx][mask, 1],
                c=SCATTER_COLORS[c], marker=MARKERS[c], edgecolors="k", linewidths=0.45,
                s=30, alpha=0.78, label=CLASS_NAMES[c],
            )
        ax.set_xlabel(f1.replace("_", " "))
        ax.set_ylabel(f2.replace("_", " "))
        ax.grid(True, linestyle=":", alpha=0.45)
        ax.legend(loc="lower right", framealpha=0.92, edgecolor="#CCCCCC")
        fig.tight_layout()
        save_dual(fig, "Decision_Boundaries_TopCAM", f"Decision_Boundary_TopCAM_{safe_name(mname)}")

        # B) 2D PCA Multiclass Decision Boundary
        X_all = df_src.iloc[:, :-1].values
        X_tr, X_te = X_all[:sp], X_all[sp:]
        scaler = StandardScaler()
        pca = PCA(n_components=2, random_state=42)
        X_tr_pca = pca.fit_transform(scaler.fit_transform(X_tr))
        X_te_pca = pca.transform(scaler.transform(X_te))
        v1, v2 = pca.explained_variance_ratio_[0] * 100, pca.explained_variance_ratio_[1] * 100

        if "MLR" in mname:
            clf_p = LogisticRegression(C=params.get("C", 1.0), tol=params.get("tol", 1e-4))
        else:
            clf_p = QuadraticDiscriminantAnalysis(reg_param=params.get("reg_param", 0.0), tol=params.get("tol", 1e-4))
        clf_p.fit(X_tr_pca, y_tr)

        xxp, yyp = np.meshgrid(
            np.linspace(X_te_pca[:, 0].min() - 0.5, X_te_pca[:, 0].max() + 0.5, 350),
            np.linspace(X_te_pca[:, 1].min() - 0.5, X_te_pca[:, 1].max() + 0.5, 350),
        )
        Zp = clf_p.predict(np.c_[xxp.ravel(), yyp.ravel()]).reshape(xxp.shape)

        fig_p, ax_p = plt.subplots(figsize=(6.8, 5.4))
        ax_p.contourf(xxp, yyp, Zp, levels=[-0.5, 0.5, 1.5, 2.5], cmap=PASTEL_BG, alpha=0.72)
        ax_p.contour(xxp, yyp, Zp, levels=[0.5, 1.5], colors="#555555", linewidths=0.85, linestyles="--")

        sub_p = rng.choice(len(X_te_pca), size=min(550, len(X_te_pca)), replace=False)
        for c in [0, 1, 2]:
            mask = (y_te[sub_p] == c)
            ax_p.scatter(
                X_te_pca[sub_p][mask, 0], X_te_pca[sub_p][mask, 1],
                c=SCATTER_COLORS[c], marker=MARKERS[c], edgecolors="k", linewidths=0.45,
                s=30, alpha=0.78, label=CLASS_NAMES[c],
            )
        ax_p.set_xlabel(f"Principal Component 1 ({v1:.1f}%)")
        ax_p.set_ylabel(f"Principal Component 2 ({v2:.1f}%)")
        ax_p.grid(True, linestyle=":", alpha=0.45)
        ax_p.legend(loc="lower right", framealpha=0.92, edgecolor="#CCCCCC")
        fig_p.tight_layout()
        save_dual(fig_p, "Decision_Boundaries_PCA", f"Decision_Boundary_PCA_{safe_name(mname)}")


# ==============================================================================
# 2. INDIVIDUAL PREDICTED SCATTER + 95% CONFIDENCE ELLIPSES
# ==============================================================================
def make_individual_scatter_ellipses(wb, tag, df_mlr, df_qda, df_cam):
    models = [f"MLR({tag})", f"MLR({tag}) + POA", f"QDA({tag})", f"QDA({tag}) + POA"]
    f1, f2 = top_cam_features(df_cam, models, n_top=2)
    rng = np.random.default_rng(123)

    for mname in models:
        df_src = df_mlr if "MLR" in mname else df_qda
        _, yp, _, _ = load_model_arrays(wb, mname)
        sp = int(len(yp) * 0.8)
        X2_te = df_src[[f1, f2]].values[sp:]
        yp_te = yp[sp:]
        sub = rng.choice(len(X2_te), size=min(600, len(X2_te)), replace=False)

        fig, ax = plt.subplots(figsize=(6.8, 5.4))
        for c in [0, 1, 2]:
            mask_full = (yp_te == c)
            mask_sub = (yp_te[sub] == c)
            if np.any(mask_sub):
                ax.scatter(
                    X2_te[sub][mask_sub, 0], X2_te[sub][mask_sub, 1],
                    c=SCATTER_COLORS[c], marker=MARKERS[c], edgecolors="k", linewidths=0.4,
                    s=26, alpha=0.70, label=CLASS_NAMES[c],
                )
            if np.sum(mask_full) > 5:
                plot_confidence_ellipse(
                    X2_te[mask_full, 0], X2_te[mask_full, 1], ax,
                    n_std=1.96, edgecolor=SCATTER_COLORS[c], linewidth=1.7, linestyle="-",
                )
        ax.set_xlabel(f1.replace("_", " "))
        ax.set_ylabel(f2.replace("_", " "))
        ax.grid(True, linestyle=":", alpha=0.45)
        ax.legend(loc="lower right", framealpha=0.92, edgecolor="#CCCCCC")
        fig.tight_layout()
        save_dual(fig, "Scatter_Ellipses", f"Scatter_Ellipses_{safe_name(mname)}")


# ==============================================================================
# 3. INDIVIDUAL CAM SENSITIVITY PER CATEGORY + INDIVIDUAL WATERFALL PER MODEL
# ==============================================================================
def make_individual_cam_figures(tag, df_cam):
    models = [f"MLR({tag})", f"MLR({tag}) + POA", f"QDA({tag})", f"QDA({tag}) + POA"]
    categories = [
        ("Class 0 (Moderate)", "Class_0_Moderate"),
        ("Class 1 (Optimal)", "Class_1_Optimal"),
        ("Class 2 (Poor)", "Class_2_Poor"),
        ("Macro Mean (All Categories)", "Macro_Mean"),
    ]
    bar_h = 0.19

    # Individual CAM sensitivity bar chart for EACH category
    for cat_key, cat_slug in categories:
        fig, ax = plt.subplots(figsize=(7.6, 5.8))
        sub = df_cam[df_cam["Category"] == cat_key].copy()
        sub["MeanAcrossModels"] = sub[models].mean(axis=1)
        top10 = sub.sort_values("MeanAcrossModels", ascending=True).tail(10)
        y_pos = np.arange(len(top10))

        for m_i, mname in enumerate(models):
            offset = (m_i - 1.5) * bar_h
            ax.barh(
                y_pos + offset, top10[mname].values, height=bar_h,
                color=MODEL_COLORS[m_i], edgecolor="k", linewidth=0.35, label=mname,
            )
        ax.set_yticks(y_pos)
        ax.set_yticklabels([f.replace("_", " ") for f in top10["Feature"].tolist()])
        ax.set_xlabel("CAM Sensitivity Score")
        ax.set_xlim(0, max(top10[models].values.max() * 1.12, 1e-6))
        ax.grid(True, axis="x", linestyle=":", alpha=0.5)
        ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, framealpha=0.95, edgecolor="#CCCCCC")
        fig.tight_layout()
        save_dual(fig, "CAM_Per_Category", f"CAM_{cat_slug}_{safe_name(tag)}")

    # Individual Waterfall plot for EACH model (Top 15 features, Macro Mean)
    macro = df_cam[df_cam["Category"] == "Macro Mean (All Categories)"].copy()
    macro["Avg"] = macro[models].mean(axis=1)
    macro_sorted = macro.sort_values("Avg", ascending=False).head(15).reset_index(drop=True)

    for idx, mname in enumerate(models):
        fig, ax = plt.subplots(figsize=(7.6, 5.4))
        vals = macro_sorted[mname].values
        feats_lbl = [f.replace("_", " ") for f in macro_sorted["Feature"].tolist()]
        x_idx = np.arange(len(vals))
        cum_vals = np.cumsum(vals)
        bottoms = np.concatenate(([0.0], cum_vals[:-1]))

        ax.bar(x_idx, vals, bottom=bottoms, color=MODEL_COLORS[idx], alpha=0.84, edgecolor="k", linewidth=0.45, label="Feature CAM")
        ax.plot(x_idx, cum_vals, color="#111111", marker="o", markersize=3.8, linewidth=1.4, label="Cumulative CAM")
        ax.bar(len(vals), cum_vals[-1], color="#7F8C8D", alpha=0.65, edgecolor="k", linewidth=0.6, hatch="//", label="Total (Top 15)")

        ax.set_xticks(list(x_idx) + [len(vals)])
        ax.set_xticklabels(feats_lbl + ["Total"], rotation=42, ha="right", fontsize=9.0)
        ax.set_ylabel("Macro-Mean CAM Sensitivity")
        ax.set_ylim(0, max(cum_vals[-1] * 1.24, 1e-6))
        ax.grid(True, axis="y", linestyle=":", alpha=0.5)
        ax.legend(loc="upper left", framealpha=0.92, edgecolor="#CCCCCC")
        fig.tight_layout()
        save_dual(fig, "CAM_Waterfall", f"CAM_Waterfall_{safe_name(mname)}")


# ==============================================================================
# 4. INDIVIDUAL TEST CONFUSION MATRICES, TEST ROC CURVES, TEST BRIER PLOTS
# ==============================================================================
def make_individual_test_diagnostics(wb, tag):
    models = [f"MLR({tag})", f"MLR({tag}) + POA", f"QDA({tag})", f"QDA({tag}) + POA"]
    short_classes = ["Moderate", "Optimal", "Poor"]

    # Individual Test Confusion Matrix for each model
    for mname in models:
        yr, yp, _, _ = load_model_arrays(wb, mname)
        sp = int(len(yr) * 0.8)
        cm = confusion_matrix(yr[sp:], yp[sp:], labels=[0, 1, 2])
        row_sums = cm.sum(axis=1, keepdims=True)
        thresh = cm.max() / 2.0

        fig, ax = plt.subplots(figsize=(5.6, 4.9))
        ax.imshow(cm, interpolation="nearest", cmap="Blues")
        for i in range(3):
            for j in range(3):
                pct = 100.0 * cm[i, j] / row_sums[i, 0] if row_sums[i, 0] > 0 else 0.0
                txt_col = "white" if cm[i, j] > thresh else "black"
                ax.text(j, i, f"{cm[i, j]}\n({pct:.1f}%)", ha="center", va="center", color=txt_col, fontsize=10.5, fontweight="bold")
        ax.set_xticks([0, 1, 2])
        ax.set_xticklabels(short_classes)
        ax.set_yticks([0, 1, 2])
        ax.set_yticklabels(short_classes)
        ax.set_xlabel("Predicted Class")
        ax.set_ylabel("Actual Class")
        fig.tight_layout()
        save_dual(fig, "Confusion_Matrices", f"Test_Confusion_Matrix_{safe_name(mname)}")

    # Individual Test Multiclass OvR ROC Curves for each model
    for mname in models:
        yr, _, pr, _ = load_model_arrays(wb, mname)
        sp = int(len(yr) * 0.8)
        yt, prt = yr[sp:], pr[sp:]

        fig, ax = plt.subplots(figsize=(6.4, 5.2))
        for c in [0, 1, 2]:
            y_bin = (yt == c).astype(int)
            fpr, tpr, _ = roc_curve(y_bin, prt[:, c])
            roc_a = auc(fpr, tpr)
            ax.plot(fpr, tpr, color=SCATTER_COLORS[c], linewidth=2.0, label=f"{CLASS_NAMES[c]} (AUC = {roc_a:.4f})")
        ax.plot([0, 1], [0, 1], linestyle="--", color="#777777", linewidth=1.1)
        ax.set_xlabel("False Positive Rate (Test)")
        ax.set_ylabel("True Positive Rate (Test)")
        ax.grid(True, linestyle=":", alpha=0.45)
        ax.legend(loc="lower right", framealpha=0.92, edgecolor="#CCCCCC")
        fig.tight_layout()
        save_dual(fig, "ROC_Curves", f"Test_ROC_Curve_{safe_name(mname)}")

    # Individual Test Brier Calibration Curve + Individual Test Brier Score Bar Plot
    fig_cal, ax_cal = plt.subplots(figsize=(6.6, 5.3))
    brier_scores = []
    edges = np.linspace(0.0, 1.0, 11)
    for idx, mname in enumerate(models):
        yr, _, pr, _ = load_model_arrays(wb, mname)
        sp = int(len(yr) * 0.8)
        yt, prt = yr[sp:], pr[sp:]
        bs_mc = float(np.mean(np.sum((prt - np.eye(3)[yt]) ** 2, axis=1)))
        brier_scores.append(bs_mc)

        p_flat = prt.ravel()
        y_flat = np.eye(3)[yt].ravel()
        bin_x, bin_y = [], []
        for b in range(len(edges) - 1):
            mask = (p_flat >= edges[b]) & (p_flat <= edges[b + 1] if b == len(edges) - 2 else p_flat < edges[b + 1])
            if np.sum(mask) > 0:
                bin_x.append(np.mean(p_flat[mask]))
                bin_y.append(np.mean(y_flat[mask]))
        ax_cal.plot(bin_x, bin_y, marker="o", markersize=4.8, linewidth=1.8, color=MODEL_COLORS[idx],
                    label=f"{mname} (BS = {bs_mc:.4f})")

    ax_cal.plot([0, 1], [0, 1], linestyle="--", color="#666666", linewidth=1.1, label="Perfect Calibration")
    ax_cal.set_xlabel("Mean Predicted Probability (Test)")
    ax_cal.set_ylabel("Observed Fraction of Positives (Test)")
    ax_cal.grid(True, linestyle=":", alpha=0.45)
    ax_cal.legend(loc="lower right", framealpha=0.92, edgecolor="#CCCCCC")
    fig_cal.tight_layout()
    save_dual(fig_cal, "Brier_Calibration", f"Test_Brier_Calibration_Curve_{safe_name(tag)}")

    fig_bar, ax_bar = plt.subplots(figsize=(6.4, 5.0))
    x_b = np.arange(len(models))
    bars = ax_bar.bar(x_b, brier_scores, color=MODEL_COLORS, width=0.52, edgecolor="k", linewidth=0.65)
    for b_rect, val in zip(bars, brier_scores):
        ax_bar.text(
            b_rect.get_x() + b_rect.get_width() / 2.0,
            val + max(brier_scores) * 0.02,
            f"{val:.4f}",
            ha="center", va="bottom", fontsize=10.0, fontweight="bold",
        )
    ax_bar.set_xticks(x_b)
    ax_bar.set_xticklabels([m.replace(f"({tag})", "") for m in models], rotation=12, ha="right")
    ax_bar.set_ylabel("Multiclass Brier Score (Test, Lower = Better)")
    ax_bar.set_ylim(0, max(brier_scores) * 1.18)
    ax_bar.grid(True, axis="y", linestyle=":", alpha=0.45)
    fig_bar.tight_layout()
    save_dual(fig_bar, "Brier_Calibration", f"Test_Brier_Score_Comparison_{safe_name(tag)}")


def main():
    if os.path.exists(PLOTS_DIR):
        shutil.rmtree(PLOTS_DIR)
    os.makedirs(PLOTS_DIR, exist_ok=True)

    print(f"Reading workbook (READ-ONLY): {EXCEL_PATH}")
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True, read_only=False)

    scenarios = [
        ("Unbalanced", "Data_after_KFold_MLR(Unbalanced", "Data_after_KFold_QDA(Unbalanced"),
        ("SMOTE-ENC", "Data_after_KFold_MLR(SMOTE-ENC)", "Data_after_KFold_QDA(SMOTE-ENC)"),
    ]

    for tag, s_mlr, s_qda in scenarios:
        print(f"\nGenerating individual figures for scenario: {tag}")
        df_mlr = pd.read_excel(EXCEL_PATH, sheet_name=s_mlr)
        df_qda = pd.read_excel(EXCEL_PATH, sheet_name=s_qda)
        df_cam = pd.read_excel(EXCEL_PATH, sheet_name=f"CAM_Sensitivity({tag})")

        make_individual_decision_boundaries(wb, tag, df_mlr, df_qda, df_cam)
        make_individual_scatter_ellipses(wb, tag, df_mlr, df_qda, df_cam)
        make_individual_cam_figures(tag, df_cam)
        make_individual_test_diagnostics(wb, tag)

    print(f"\nDone generating all individual figures under: {PLOTS_DIR}")


if __name__ == "__main__":
    main()
