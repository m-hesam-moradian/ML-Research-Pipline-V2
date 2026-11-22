import os
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.colors import ListedColormap
from sklearn.decomposition import PCA
from sklearn.neighbors import KNeighborsClassifier
from sklearn.ensemble import RandomForestClassifier

# Set publication standards
plt.rcParams['font.family'] = 'serif'
plt.rcParams['font.serif'] = ['Times New Roman', 'DejaVu Serif', 'serif']
plt.rcParams['svg.fonttype'] = 'none' # Editable vector text
plt.rcParams['axes.labelsize'] = 12
plt.rcParams['xtick.labelsize'] = 10
plt.rcParams['ytick.labelsize'] = 10
plt.rcParams['legend.fontsize'] = 10

excel_path = r'task/BMM-EI. No.219/Data.xlsx'
output_dir = r'task/BMM-EI. No.219/plots/Decision_Boundaries'
os.makedirs(output_dir, exist_ok=True)

# Aesthetic 3-class colormaps for publication
cmap_bg = ListedColormap(['#D6E4F0', '#FCF0CF', '#FADBD8'])
scatter_colors = ['#1F4E79', '#D35400', '#900C3F']
markers = ['o', 's', '^']
class_labels = ['Class 0', 'Class 1', 'Class 2']

scenarios = [
    {
        'tag': 'RFE',
        'sheet': 'Selected_Data_RFE',
        'models': {
            'KNNC': KNeighborsClassifier(n_neighbors=5, leaf_size=30, p=2),
            'KNNC_SOA': KNeighborsClassifier(n_neighbors=6, leaf_size=35, p=1.83928),
            'RFC': RandomForestClassifier(n_estimators=100, ccp_alpha=0.0, random_state=42),
            'RFC_SOA': RandomForestClassifier(n_estimators=156, max_samples=0.8429, ccp_alpha=0.0148, random_state=42)
        },
        'names': {
            'KNNC': 'KNNC (Baseline)',
            'KNNC_SOA': 'KNNC + SOA',
            'RFC': 'RFC (Baseline)',
            'RFC_SOA': 'RFC + SOA'
        }
    },
    {
        'tag': 'Chi2',
        'sheet': 'data_after_chi2',
        'models': {
            'KNNC': KNeighborsClassifier(n_neighbors=5, leaf_size=30, p=2),
            'KNNC_SOA': KNeighborsClassifier(n_neighbors=8, leaf_size=28, p=1.94827),
            'RFC': RandomForestClassifier(n_estimators=100, ccp_alpha=0.0, random_state=42),
            'RFC_SOA': RandomForestClassifier(n_estimators=134, max_samples=0.7918, ccp_alpha=0.0119, random_state=42)
        },
        'names': {
            'KNNC': 'KNNC (Baseline)',
            'KNNC_SOA': 'KNNC + SOA',
            'RFC': 'RFC (Baseline)',
            'RFC_SOA': 'RFC + SOA'
        }
    }
]

for sc in scenarios:
    tag = sc['tag']
    sheet = sc['sheet']
    models_dict = sc['models']
    names_dict = sc['names']
    
    print(f"\nProcessing Scenario: {tag} from sheet '{sheet}'...")
    df = pd.read_excel(excel_path, sheet_name=sheet)
    target_col = df.columns[-1]
    X = df.drop(columns=[target_col]).values
    y = df[target_col].values.astype(int)
    
    # 2D PCA projection
    pca = PCA(n_components=2, random_state=42)
    X_pca = pca.fit_transform(X)
    pc1_var = pca.explained_variance_ratio_[0] * 100
    pc2_var = pca.explained_variance_ratio_[1] * 100
    
    # Dense meshgrid for decision regions
    x_min, x_max = X_pca[:, 0].min() - 0.5, X_pca[:, 0].max() + 0.5
    y_min, y_max = X_pca[:, 1].min() - 0.5, X_pca[:, 1].max() + 0.5
    xx, yy = np.meshgrid(np.linspace(x_min, x_max, 400),
                         np.linspace(y_min, y_max, 400))
    grid = np.c_[xx.ravel(), yy.ravel()]
    
    # Stratified subsample for clean, readable scatter (last 800 test samples)
    np.random.seed(42)
    test_indices = np.arange(int(len(y) * 0.8), len(y))
    sample_idx = np.random.choice(test_indices, size=min(600, len(test_indices)), replace=False)
    X_sub = X_pca[sample_idx]
    y_sub = y[sample_idx]
    
    # 1. Combined 2x2 comparison figure
    fig, axes = plt.subplots(2, 2, figsize=(13, 10))
    axes_flat = axes.flatten()
    
    for idx, (m_key, clf) in enumerate(models_dict.items()):
        ax = axes_flat[idx]
        m_display = names_dict[m_key]
        
        # Fit model on 2D space
        clf.fit(X_pca, y)
        Z = clf.predict(grid).reshape(xx.shape)
        
        # Multiclass background contour
        ax.contourf(xx, yy, Z, levels=[-0.5, 0.5, 1.5, 2.5], cmap=cmap_bg, alpha=0.7)
        ax.contour(xx, yy, Z, levels=[0.5, 1.5], colors='#555555', linewidths=0.8, linestyles='--')
        
        # Distinct class scatters
        for c in [0, 1, 2]:
            mask = (y_sub == c)
            ax.scatter(X_sub[mask, 0], X_sub[mask, 1],
                       c=scatter_colors[c],
                       marker=markers[c],
                       edgecolors='k',
                       linewidths=0.5,
                       s=28,
                       alpha=0.75,
                       label=f"{class_labels[c]}")
                       
        ax.set_xlabel(f"Principal Component 1 ({pc1_var:.1f}%)")
        ax.set_ylabel(f"Principal Component 2 ({pc2_var:.1f}%)")
        ax.grid(True, linestyle=':', alpha=0.5)
        
        # In-plot model annotation (instead of title)
        ax.text(0.04, 0.94, m_display, transform=ax.transAxes,
                fontsize=11, fontweight='bold',
                bbox=dict(boxstyle='round,pad=0.3', facecolor='white', edgecolor='#999999', alpha=0.9))
                
        if idx == 0:
            ax.legend(loc='lower right', framealpha=0.9, edgecolor='#CCCCCC')
            
        # 2. Individual High-Res Plot (Zero titles!)
        fig_indiv, ax_indiv = plt.subplots(figsize=(7, 5.5))
        ax_indiv.contourf(xx, yy, Z, levels=[-0.5, 0.5, 1.5, 2.5], cmap=cmap_bg, alpha=0.7)
        ax_indiv.contour(xx, yy, Z, levels=[0.5, 1.5], colors='#555555', linewidths=0.8, linestyles='--')
        for c in [0, 1, 2]:
            mask = (y_sub == c)
            ax_indiv.scatter(X_sub[mask, 0], X_sub[mask, 1],
                             c=scatter_colors[c],
                             marker=markers[c],
                             edgecolors='k',
                             linewidths=0.5,
                             s=32,
                             alpha=0.8,
                             label=f"{class_labels[c]}")
        ax_indiv.set_xlabel(f"Principal Component 1 ({pc1_var:.1f}%)")
        ax_indiv.set_ylabel(f"Principal Component 2 ({pc2_var:.1f}%)")
        ax_indiv.grid(True, linestyle=':', alpha=0.5)
        ax_indiv.legend(loc='lower right', framealpha=0.9, edgecolor='#CCCCCC')
        
        # Save individual PNG and editable SVG
        indiv_base = f"Decision_Boundary_{m_key}_{tag}"
        fig_indiv.tight_layout()
        fig_indiv.savefig(os.path.join(output_dir, f"{indiv_base}.png"), dpi=300)
        fig_indiv.savefig(os.path.join(output_dir, f"{indiv_base}.svg"))
        plt.close(fig_indiv)
        print(f"  Saved individual: {indiv_base} (.png, .svg)")

    # Save combined comparison figure (Zero titles!)
    comb_base = f"Decision_Boundaries_Comparison_{tag}"
    fig.tight_layout()
    fig.savefig(os.path.join(output_dir, f"{comb_base}.png"), dpi=300)
    fig.savefig(os.path.join(output_dir, f"{comb_base}.svg"))
    plt.close(fig)
    print(f"[+] Saved combined 2x2 comparison figure: {comb_base} (.png, .svg)")

print(f"\nAll multiclass Decision Boundaries successfully generated in: {output_dir}")
