import pandas as pd
import numpy as np
import time
import shap
import warnings
warnings.filterwarnings("ignore")

from scipy import stats
from sklearn.model_selection import StratifiedKFold
from sklearn.preprocessing import StandardScaler, LabelEncoder
from sklearn.metrics import (accuracy_score, precision_score, recall_score, 
                             f1_score, cohen_kappa_score, matthews_corrcoef, 
                             roc_auc_score, brier_score_loss, confusion_matrix)

from sklearn.linear_model import LogisticRegression
from sklearn.discriminant_analysis import QuadraticDiscriminantAnalysis, LinearDiscriminantAnalysis
from sklearn.ensemble import RandomForestClassifier

from imblearn.over_sampling import SMOTE
from statsmodels.stats.outliers_influence import variance_inflation_factor
from sklearn.feature_selection import chi2, SelectKBest

# =========================
# 1. LOAD DATA
# =========================
df = pd.read_excel("Data.xlsx")

# =========================
# 2. DAILY CONVERSION
# =========================
timestamp_col = "timestamp"  # تغییر بده اگر فرق داره
df[timestamp_col] = pd.to_datetime(df[timestamp_col])

df["date"] = df[timestamp_col].dt.date

num_cols = df.select_dtypes(include=np.number).columns.tolist()
cat_cols = df.select_dtypes(exclude=np.number).columns.tolist()

num_cols = [c for c in num_cols if c not in ["Curtailment Risk"]]

daily_df = df.groupby("date").agg({
    **{col: "mean" for col in num_cols},
    **{col: lambda x: x.mode()[0] if len(x.mode()) > 0 else x.iloc[0] for col in cat_cols}
}).reset_index()

# target
target = "Curtailment Risk"

# حذف timestamp
daily_df = daily_df.drop(columns=["date"])

# =========================
# 3. ENCODING
# =========================
for col in daily_df.select_dtypes(include='object').columns:
    le = LabelEncoder()
    daily_df[col] = le.fit_transform(daily_df[col])

# =========================
# 4. BALANCING CHECK
# =========================
X = daily_df.drop(columns=[target])
y = daily_df[target]

print("\nClass distribution BEFORE balancing:")
print(y.value_counts())

if y.value_counts().min() / y.value_counts().max() < 0.5:
    print("\nApplying SMOTE...")
    sm = SMOTE(random_state=42)
    X, y = sm.fit_resample(X, y)
    balancing_method = "SMOTE"
else:
    balancing_method = "None"

print("\nClass distribution AFTER balancing:")
print(pd.Series(y).value_counts())

# =========================
# 5. VIF FUNCTION
# =========================
def calculate_vif(X):
    vif_data = pd.DataFrame()
    vif_data["feature"] = X.columns
    vif_data["VIF"] = [variance_inflation_factor(X.values, i) for i in range(X.shape[1])]
    return vif_data

def vif_selection(X, threshold=5):
    X_vif = X.copy()
    step = 1
    while True:
        vif = calculate_vif(X_vif)
        max_vif = vif["VIF"].max()
        print(f"\nStep {step} VIF:\n", vif)

        if max_vif > threshold:
            drop_col = vif.sort_values("VIF", ascending=False)["feature"].iloc[0]
            print(f"Dropping: {drop_col}")
            X_vif = X_vif.drop(columns=[drop_col])
            step += 1
        else:
            break
    return X_vif

# =========================
# 6. METRICS FUNCTION
# =========================
def compute_metrics(y_true, y_pred, y_prob):
    cm = confusion_matrix(y_true, y_pred)
    class_error = 1 - np.diag(cm) / np.sum(cm, axis=1)

    return {
        "Accuracy": accuracy_score(y_true, y_pred),
        "Precision": precision_score(y_true, y_pred, average='weighted'),
        "Recall": recall_score(y_true, y_pred, average='weighted'),
        "F1": f1_score(y_true, y_pred, average='weighted'),
        "Kappa": cohen_kappa_score(y_true, y_pred),
        "MCC": matthews_corrcoef(y_true, y_pred),
        "AUC": roc_auc_score(y_true, y_prob),
        "Brier": brier_score_loss(y_true, y_prob),
        "Class Error": class_error
    }

# =========================
# 7. SIMPLE FFOA OPTIMIZER
# =========================
def simple_ffoa(model, param_grid, X, y):
    best_score = -1
    best_params = None

    for _ in range(10):  # iterations
        params = {k: np.random.choice(v) for k, v in param_grid.items()}
        model.set_params(**params)

        skf = StratifiedKFold(n_splits=3)
        scores = []

        for train_idx, val_idx in skf.split(X, y):
            X_tr, X_val = X.iloc[train_idx], X.iloc[val_idx]
            y_tr, y_val = y.iloc[train_idx], y.iloc[val_idx]

            model.fit(X_tr, y_tr)
            pred = model.predict(X_val)
            scores.append(f1_score(y_val, pred, average='weighted'))

        mean_score = np.mean(scores)

        if mean_score > best_score:
            best_score = mean_score
            best_params = params

    return best_params

# =========================
# 8. CROSS VALIDATION
# =========================
def run_cv(model, X, y):
    skf = StratifiedKFold(n_splits=5)
    metrics_list = []

    start = time.time()

    for train_idx, test_idx in skf.split(X, y):
        X_train, X_test = X.iloc[train_idx], X.iloc[test_idx]
        y_train, y_test = y.iloc[train_idx], y.iloc[test_idx]

        scaler = StandardScaler()
        X_train = scaler.fit_transform(X_train)
        X_test = scaler.transform(X_test)

        model.fit(X_train, y_train)

        pred = model.predict(X_test)
        prob = model.predict_proba(X_test)[:,1]

        metrics = compute_metrics(y_test, pred, prob)
        metrics_list.append(metrics)

    runtime = time.time() - start

    return pd.DataFrame(metrics_list), runtime

# =========================
# 9. SCENARIO 1 (VIF)
# =========================
print("\n========== SCENARIO 1 ==========")

X_vif = vif_selection(X)

models_s1 = {
    "LR": LogisticRegression(max_iter=500),
    "QDA": QuadraticDiscriminantAnalysis()
}

results_s1 = {}

for name, model in models_s1.items():
    print(f"\nRunning {name} with FFOA...")
    
    params = simple_ffoa(model, {"C":[0.1,1,10]} if name=="LR" else {}, X_vif, y)
    if params:
        model.set_params(**params)

    res, runtime = run_cv(model, X_vif, y)
    results_s1[name] = res
    print(res.mean())
    print("Runtime:", runtime)

# =========================
# 10. SCENARIO 2 (Chi2)
# =========================
print("\n========== SCENARIO 2 ==========")

chi_selector = SelectKBest(chi2, k=20)
X_chi = chi_selector.fit_transform(X, y)

X_chi = pd.DataFrame(X_chi)

models_s2 = {
    "LR": LogisticRegression(max_iter=500),
    "LDA": LinearDiscriminantAnalysis(),
    "RFC": RandomForestClassifier()
}

results_s2 = {}

for name, model in models_s2.items():
    print(f"\nRunning {name}...")
    res, runtime = run_cv(model, X_chi, y)
    results_s2[name] = res
    print(res.mean())
    print("Runtime:", runtime)

# =========================
# 11. WILCOXON TEST
# =========================
print("\n========== WILCOXON TEST ==========")

for m1 in results_s1:
    for m2 in results_s2:
        stat, p = stats.wilcoxon(results_s1[m1]["F1"], results_s2[m2]["F1"])
        print(f"{m1} vs {m2}: p-value={p}")

# =========================
# 12. SHAP ANALYSIS
# =========================
print("\n========== SHAP ==========")

model = RandomForestClassifier()
model.fit(X, y)

explainer = shap.TreeExplainer(model)
shap_values = explainer.shap_values(X)

shap.summary_plot(shap_values[1], X)
