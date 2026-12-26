import os
import pandas as pd
import shap
import matplotlib.pyplot as plt
import xgboost as xgb

# ====================== لود داده ======================
df = pd.read_excel('BMM-EI. No.168-Data.xlsx', sheet_name='LGBC_Dataset')

target = 'QoS Class'

X = df.drop(columns=[target])
y = df[target]

print(f"Shape of data: {X.shape}")
print("Features:", X.columns.tolist())

# ====================== ساخت فولدر خروجی ======================
output_dir = "shap_results"
os.makedirs(output_dir, exist_ok=True)

# ====================== آموزش مدل ======================
model = xgb.XGBRegressor(
    n_estimators=300,
    learning_rate=0.05,
    max_depth=6,
    random_state=42
)

model.fit(X, y)

# ====================== SHAP ======================
explainer = shap.TreeExplainer(model)
shap_values = explainer.shap_values(X)

# ====================== Feature Importance ======================
plt.figure()
shap.summary_plot(shap_values, X, plot_type="bar", show=False)
plt.title("Feature Importance (SHAP)")
plt.tight_layout()

plt.savefig(os.path.join(output_dir, "feature_importance.png"), dpi=300, bbox_inches="tight")
plt.close()

# ====================== Dependence Plot - Auto Feature ======================
plt.figure()
shap.dependence_plot(
    shap_values.argmax(axis=1).mean().astype(int),
    shap_values,
    X,
    interaction_index="auto",
    show=False
)
plt.title("SHAP Dependence Plot - Most Important Feature")
plt.tight_layout()

plt.savefig(os.path.join(output_dir, "dependence_auto.png"), dpi=300, bbox_inches="tight")
plt.close()

# ====================== Dependence Plot - Most Important Feature ======================

import numpy as np

# محاسبه اهمیت هر Feature بر اساس Mean Absolute SHAP
feature_importance = np.abs(shap_values).mean(axis=0)

# پیدا کردن Feature با بیشترین اهمیت
most_important_feature = X.columns[np.argmax(feature_importance)]

print("Most Important Feature:", most_important_feature)
print("SHAP Importance:", feature_importance.max())


plt.figure(figsize=(8, 6))

shap.dependence_plot(
    most_important_feature,
    shap_values,
    X,
    interaction_index="auto",
    alpha=0.7,
    show=False
)

plt.title(f"SHAP Dependence Plot - {most_important_feature}")
plt.tight_layout()

plt.savefig(
    os.path.join(
        output_dir,
        f"dependence_most_important_{most_important_feature.replace(' ', '_')}.png"
    ),
    dpi=300,
    bbox_inches="tight"
)

plt.close()