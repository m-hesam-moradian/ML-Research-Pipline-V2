import numpy as np
import pandas as pd
from sklearn.model_selection import KFold, cross_val_score, train_test_split
from sklearn.preprocessing import StandardScaler
from sklearn.linear_model import ElasticNet
from sklearn.metrics import r2_score, mean_absolute_percentage_error, mean_squared_error
from sklearn.ensemble import StackingRegressor
import catboost as cb
from statsmodels.stats.outliers_influence import variance_inflation_factor
import matplotlib.pyplot as plt
import seaborn as sns
from scipy import stats
import time
import warnings
warnings.filterwarnings('ignore')

# ====================== 1. بارگذاری داده‌ها (جایگزین کنید) ======================
# فرض کنید داده‌ها در فایل CSV هستند (1000 نمونه، 10 ویژگی + 1 تارگت)
df = pd.read_csv('your_data.csv')  # یا np.random.rand(1000,11) برای تست
X = df.iloc[:, :-1].values  # 10 ویژگی
y = df.iloc[:, -1].values   # QoS Score

print("Shape:", X.shape, y.shape)

# ====================== 2. Feature Selection با VIF (Threshold=5) ======================
def calculate_vif(X):
    vif_data = pd.DataFrame()
    vif_data["feature"] = range(X.shape[1])
    vif_data["VIF"] = [variance_inflation_factor(X, i) for i in range(X.shape[1])]
    return vif_data

X_scaled = StandardScaler().fit_transform(X)
vif_df = calculate_vif(X_scaled)
print("VIF Scores:\n", vif_df)

# حذف ویژگی‌های با VIF > 5
high_vif = vif_df[vif_df["VIF"] > 5]["feature"].values
mask = np.ones(X.shape[1], dtype=bool)
mask[high_vif] = False
X_selected = X[:, mask]
print(f"Selected features: {X_selected.shape[1]} از 10")

X = X_selected

# ====================== 3. Split و Scaling ======================
X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.2, random_state=42)

scaler = StandardScaler()
X_train = scaler.fit_transform(X_train)
X_test = scaler.transform(X_test)

# ====================== 4. تعریف متریک‌ها ======================
def evaluate_model(y_true, y_pred, model_name=""):
    r2 = r2_score(y_true, y_pred)
    rmse = np.sqrt(mean_squared_error(y_true, y_pred))
    mape = mean_absolute_percentage_error(y_true, y_pred) * 100
    # logcosh loss
    logcosh = np.mean(np.log(np.cosh(y_pred - y_true)))
    print(f"\n{model_name} Metrics:")
    print(f"R2: {r2:.4f} | RMSE: {rmse:.4f} | MAPE: {mape:.2f}% | LogCosh: {logcosh:.4f}")
    return r2, rmse, mape, logcosh

# ====================== 5. مدل‌ها ======================
en_model = ElasticNet(random_state=42)

cat_model = cb.CatBoostRegressor(
    iterations=1000,
    learning_rate=0.05,
    depth=6,
    loss_function='RMSE',
    verbose=False,
    random_seed=42
)

# ====================== 6. Hyperparameter Optimization (جایگزین LOA/KOA) ======================
# نکته: LOA و KOA پیاده‌سازی استاندارد پایتون ندارند (معمولاً در MATLAB). 
# اینجا از Optuna استفاده می‌کنیم (سریع و قوی). اگر نیاز به پیاده‌سازی متاهیوریستیک دارید بگویید.

import optuna

def objective_en(trial):
    alpha = trial.suggest_float('alpha', 1e-5, 10.0, log=True)
    l1_ratio = trial.suggest_float('l1_ratio', 0.0, 1.0)
    model = ElasticNet(alpha=alpha, l1_ratio=l1_ratio, random_state=42, max_iter=5000)
    score = -np.mean(cross_val_score(model, X_train, y_train, cv=5, scoring='neg_mean_absolute_percentage_error'))
    return score

study_en = optuna.create_study(direction='minimize')
study_en.optimize(objective_en, n_trials=30)  # تعداد تکرار را تنظیم کنید

best_en = ElasticNet(**study_en.best_params, random_state=42, max_iter=5000)
best_en.fit(X_train, y_train)

# مشابه برای CatBoost (جستجوی پارامترهای مهم)
def objective_cat(trial):
    params = {
        'iterations': trial.suggest_int('iterations', 500, 2000),
        'learning_rate': trial.suggest_float('learning_rate', 0.01, 0.3),
        'depth': trial.suggest_int('depth', 4, 10),
        'l2_leaf_reg': trial.suggest_float('l2_leaf_reg', 1, 10),
    }
    model = cb.CatBoostRegressor(**params, verbose=False, random_seed=42)
    score = -np.mean(cross_val_score(model, X_train, y_train, cv=5, scoring='neg_mean_absolute_percentage_error'))
    return score

study_cat = optuna.create_study(direction='minimize')
study_cat.optimize(objective_cat, n_trials=30)

best_cat = cb.CatBoostRegressor(**study_cat.best_params, verbose=False, random_seed=42)
best_cat.fit(X_train, y_train)

# ====================== 7. Stacking Ensemble ======================
estimators = [
    ('en', best_en),
    ('cat', best_cat)
]

stack_model = StackingRegressor(
    estimators=estimators,
    final_estimator=ElasticNet(),  # meta-learner
    cv=5,
    passthrough=True
)

stack_model.fit(X_train, y_train)

# ====================== 8. ارزیابی با 5-Fold CV ======================
kf = KFold(n_splits=5, shuffle=True, random_state=42)
models = {'ElasticNet': best_en, 'CatBoost': best_cat, 'Stacking': stack_model}

results = {}
for name, model in models.items():
    start = time.time()
    y_pred = model.predict(X_test)
    runtime = time.time() - start
    
    r2, rmse, mape, logcosh = evaluate_model(y_test, y_pred, name)
    cv_r2 = cross_val_score(model, X_train, y_train, cv=kf, scoring='r2')
    cv_mape = -cross_val_score(model, X_train, y_train, cv=kf, scoring='neg_mean_absolute_percentage_error')
    
    results[name] = {
        'R2': r2, 'RMSE': rmse, 'MAPE': mape,
        'CV_R2_mean': cv_r2.mean(), 'CV_MAPE_mean': cv_mape.mean(),
        'Runtime': runtime
    }

# ====================== 9. Confidence Interval, T-Test, Overfitting ======================
# مثال Confidence Interval برای R2 (bootstrap ساده)
def bootstrap_ci(y_true, y_pred, n_boot=1000, alpha=0.05):
    stats = []
    for _ in range(n_boot):
        idx = np.random.choice(len(y_true), len(y_true), replace=True)
        stats.append(r2_score(y_true[idx], y_pred[idx]))
    return np.percentile(stats, [100*alpha/2, 100*(1-alpha/2)])

# T-test بین مدل‌ها (مثال)
t_stat, p_value = stats.ttest_rel(
    best_en.predict(X_test), 
    best_cat.predict(X_test)
)
print(f"T-test p-value (EN vs Cat): {p_value}")

# Overfitting Index (ساده): |Train R2 - Test R2|
for name in models:
    train_r2 = r2_score(y_train, models[name].predict(X_train))
    test_r2 = results[name]['R2']
    print(f"{name} Overfitting Index: {abs(train_r2 - test_r2):.4f}")

# ====================== 10. Sensitivity Analysis (FAST) با SALib ======================
try:
    from SALib.sample import fast_sampler
    from SALib.analyze import fast
    from SALib import ProblemSpec

    problem = {
        'num_vars': X.shape[1],
        'names': [f'f{i}' for i in range(X.shape[1])],
        'bounds': [[X[:,i].min(), X[:,i].max()] for i in range(X.shape[1])]
    }

    param_values = fast_sampler.sample(problem, 1000)
    # برای مدل stacking
    Y = stack_model.predict(param_values)
    Si = fast.analyze(problem, Y)
    print("FAST Sensitivity Indices:\n", Si)
except ImportError:
    print("SALib نصب نیست. pip install SALib")

# ====================== 11. Uncertainty Analysis (Monte Carlo) ======================
def monte_carlo_uncertainty(model, X_test, n_sim=1000, noise_level=0.05):
    preds = []
    for _ in range(n_sim):
        noisy_X = X_test + np.random.normal(0, noise_level * X_test.std(axis=0), X_test.shape)
        preds.append(model.predict(noisy_X))
    preds = np.array(preds)
    mean_pred = preds.mean(axis=0)
    std_pred = preds.std(axis=0)
    return mean_pred, std_pred

mean_p, std_p = monte_carlo_uncertainty(stack_model, X_test)
print("Monte Carlo Uncertainty (std mean):", std_p.mean())

print("\nتمام شد! نتایج در results ذخیره شده.")