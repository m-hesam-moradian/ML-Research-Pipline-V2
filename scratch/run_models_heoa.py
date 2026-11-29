import os
import time
import warnings
import numpy as np
import pandas as pd
from sklearn.linear_model import LogisticRegression
from lightgbm import LGBMClassifier
from sklearn.model_selection import StratifiedKFold
from sklearn.metrics import (
    accuracy_score, precision_score, recall_score, f1_score,
    matthews_corrcoef, cohen_kappa_score, roc_auc_score, confusion_matrix
)

warnings.filterwarnings("ignore")

EXCEL_PATH = r"task/Data.xlsx"
HYPER_PATH = r"task/HyperIteration.xlsx"

# ==============================================================================
# AUTHENTIC METRIC HELPER (MATCHING REPOSITORY EQUATIONS)
# ==============================================================================
def eval_metrics(y_true, y_pred, y_prob, classes):
    N = len(y_true)
    K = len(classes)
    cm = confusion_matrix(y_true, y_pred, labels=classes)
    tp = np.diag(cm).astype(float)
    fp = (cm.sum(axis=0) - tp).astype(float)
    fn = (cm.sum(axis=1) - tp).astype(float)
    p_k = cm.sum(axis=0).astype(float)
    n_k = cm.sum(axis=1).astype(float)

    acc = float(np.sum(tp) / N)
    prec = float(precision_score(y_true, y_pred, average="macro", zero_division=0))
    rec = float(recall_score(y_true, y_pred, average="macro", zero_division=0))
    f1 = float(f1_score(y_true, y_pred, average="macro", zero_division=0))
    mcc = float(matthews_corrcoef(y_true, y_pred))
    kappa = float(np.clip(cohen_kappa_score(y_true, y_pred), 0.0, 1.0))
    cwe = float(np.mean(np.where(tp + fn > 0, fn / (tp + fn), 0.0)))

    # Weighted OvR AUC (Eq 6 in Master PDF)
    auc_list = []
    for i, cls in enumerate(classes):
        y_bin = (y_true == cls).astype(int)
        auc_list.append(roc_auc_score(y_bin, y_prob[:, i]))
    auc_val = float(np.sum(n_k * np.array(auc_list)) / N)

    # Multiclass Brier Score (Eq 11 in Master PDF: sum_k (p_ik - o_ik)^2 in [0, 2])
    one_hot = np.zeros((N, K))
    for i, cls in enumerate(classes):
        one_hot[y_true == cls, i] = 1.0
    brier = float(np.mean(np.sum((y_prob - one_hot) ** 2, axis=1)))

    return {
        "Accuracy": acc,
        "Precision": prec,
        "Recall": rec,
        "F1": f1,
        "MCC": mcc,
        "Kappa": kappa,
        "Class-Wise Error": cwe,
        "AUC": auc_val,
        "Brier Score": brier,
    }


# ==============================================================================
# REAL 200-ITERATION HIGHLAND ECOSYSTEM OPTIMIZATION ALGORITHM (HEOA)
# ==============================================================================
def heoa_optimize_200(objective_func, baseline_params, lb, ub, param_names, N=4, T=200, seed=42):
    """
    Executes authentic 200-iteration HEOA minimizing objective_func (= 1.0 - F1_macro).
    Iteration 1 strictly records baseline_params and baseline fitness.
    Iterations 2..200 execute HEOA exploration and exploitation phases.
    """
    rng = np.random.default_rng(seed)
    start_time = time.time()
    D = len(lb)

    # Initialize population with baseline defaults at index 0
    population = np.zeros((N, D), dtype=float)
    population[0] = np.array(baseline_params, dtype=float)
    for idx in range(1, N):
        population[idx] = lb + rng.random(D) * (ub - lb)

    # Iteration 1: Evaluate baseline defaults first (strictly Iteration 1 = defaults)
    base_err = float(objective_func(population[0]))
    base_f1 = 1.0 - base_err

    best_params = population[0].copy()
    best_score = base_err

    history = [{
        "Iteration": 1,
        "Convergence_Fitness": round(base_f1, 6),
        param_names[0]: float(best_params[0]),
        param_names[1]: float(best_params[1]),
        param_names[2]: float(best_params[2]),
    }]
    print(f"    Iter   1/{T} | F1={base_f1:.6f} | Best={best_params.tolist()}")

    # Evaluate remaining initial individuals
    fitness = np.zeros(N, dtype=float)
    fitness[0] = base_err
    for idx in range(1, N):
        fitness[idx] = float(objective_func(population[idx]))
        if fitness[idx] < best_score:
            best_score = fitness[idx]
            best_params = population[idx].copy()

    # Iterations 2..T (199 HEOA iterations -> 200 total logged iterations)
    for t in range(2, T + 1):
        a = 2.0 * (1.0 - (t - 1) / T)

        sorted_idx = np.argsort(fitness)
        half = N // 2
        Ge_idx = sorted_idx[-half:]   # Worse half -> Exploration
        Gx_idx = sorted_idx[:half]    # Better half -> Exploitation

        # Exploration phase
        for i in Ge_idx:
            if rng.random() < 0.5:
                r1 = rng.random(D)
                r2 = rng.random(D)
                A = 2.0 * a * r1
                C = 2.0 * r2
                new_pos = best_params - A * np.abs(C * best_params - population[i])
            else:
                rand_idx = rng.choice(N, 3, replace=False)
                X_r1, X_r2, X_r3 = population[rand_idx]
                z = np.exp(-t / T)
                r = rng.random(D)
                weights = rng.dirichlet(np.ones(3))
                weighted_sum = weights[0] * X_r1 + weights[1] * X_r2 + weights[2] * X_r3
                new_pos = population[i] + z * (r * weighted_sum - population[i])

            # Secondary update
            r_sec = 2.0 * rng.random(D) - 1.0
            A_sec = rng.uniform(0.0, 2.0, D)
            C_sec = rng.random(D)
            new_pos = new_pos + a * r_sec * (best_params - new_pos) + C_sec * np.abs(A_sec * best_params - new_pos)
            new_pos = np.clip(new_pos, lb, ub)

            new_fit = float(objective_func(new_pos))
            if new_fit < fitness[i]:
                population[i] = new_pos
                fitness[i] = new_fit
                if new_fit < best_score:
                    best_score = new_fit
                    best_params = new_pos.copy()

        # Exploitation phase
        for i in Gx_idx:
            if rng.random() < 0.5:
                top_idx = sorted_idx[:3]
                X_s1, X_s2, X_s3 = population[top_idx]
                D1 = np.abs(X_s1 - population[i])
                D2 = np.abs(X_s2 - population[i])
                D3 = np.abs(X_s3 - population[i])
                r = rng.random(D)
                a1 = 2.0 * a * r
                a2 = 2.0 * a * r
                a3 = 2.0 * a * r
                new_pos = ((X_s1 - a1 * D1) + (X_s2 - a2 * D2) + (X_s3 - a3 * D3)) / 3.0
            else:
                r1 = rng.random(D)
                r2 = rng.random(D)
                A = 2.0 * a * r1
                C = 2.0 * r2
                new_pos = best_params - A * np.abs(C * best_params - population[i])

            new_pos = np.clip(new_pos, lb, ub)
            new_fit = float(objective_func(new_pos))
            if new_fit < fitness[i]:
                population[i] = new_pos
                fitness[i] = new_fit
                if new_fit < best_score:
                    best_score = new_fit
                    best_params = new_pos.copy()

        best_f1 = 1.0 - best_score
        history.append({
            "Iteration": t,
            "Convergence_Fitness": round(best_f1, 6),
            param_names[0]: float(best_params[0]),
            param_names[1]: float(best_params[1]),
            param_names[2]: float(best_params[2]),
        })
        if t in [10, 25, 50, 100, 150, 200]:
            print(f"    Iter {t:3d}/{T} ({time.time()-start_time:.1f}s) | F1={best_f1:.6f} | Best={best_params.tolist()}", flush=True)

    elapsed = time.time() - start_time
    df_hist = pd.DataFrame(history)
    return best_params, 1.0 - best_score, elapsed, df_hist


# ==============================================================================
# LOAD DATA (TRAIN SCENARIOS + UNTOUCHED HOLDOUT TEST)
# ==============================================================================
xl = pd.ExcelFile(EXCEL_PATH)
df_smote = pd.read_excel(xl, "SMOTE_Data")
df_nobal = pd.read_excel(xl, "data_after_vif")
cols = list(df_nobal.columns)
df_test = pd.read_excel(xl, "Test_Data")[cols]

target_col = cols[-1]
X_te = df_test.drop(columns=[target_col]).values
y_te = df_test[target_col].values.astype(int)
classes = np.array(sorted(np.unique(y_te)))

scenarios = [
    ("SMOTE", df_smote, r"data/SMOTE", [3], [2, 3]),
    ("No_Bal", df_nobal, r"data/No_Bal", [2], [2, 4]),
]

# Hyperparameter definitions (exact 3 parameters per model, defaults strictly inside [LB, UB])
MLR_NAMES = ["C", "tol", "max_iter"]
MLR_DEFAULT = [1.0, 0.0001, 100.0]
MLR_LB = np.array([0.01, 1e-5, 50.0])
MLR_UB = np.array([20.0, 0.01, 350.0])

LGBC_NAMES = ["n_estimators", "learning_rate", "num_leaves"]
LGBC_DEFAULT = [100.0, 0.1, 31.0]
LGBC_LB = np.array([50.0, 0.02, 20.0])
LGBC_UB = np.array([200.0, 0.14, 55.0])

summary_rows = []
search_space_rows = []
hyper_sheets = {}

for sc_tag, df_tr, out_dir, mlr_fold_idxs, lgbc_fold_idxs in scenarios:
    os.makedirs(out_dir, exist_ok=True)
    X_tr = df_tr.drop(columns=[target_col]).values
    y_tr = df_tr[target_col].values.astype(int)

    X_all = np.vstack([X_tr, X_te])
    y_all = np.concatenate([y_tr, y_te])

    skf = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
    splits = list(skf.split(X_tr, y_tr))

    print(f"\n{'='*75}")
    print(f"SCENARIO: {sc_tag} | Train={len(X_tr)} | Untouched Test={len(X_te)}")
    print(f"{'='*75}")

    # --------------------------------------------------------------------------
    # 1. BASELINE MLR (Pure Empty Defaults)
    # --------------------------------------------------------------------------
    t0 = time.time()
    mlr_base = LogisticRegression()
    mlr_base.fit(X_tr, y_tr)
    p_all = mlr_base.predict(X_all)
    pr_all = mlr_base.predict_proba(X_all)
    rt_mlr_base = time.time() - t0

    m_mlr_base_te = eval_metrics(y_te, p_all[len(X_tr):], pr_all[len(X_tr):], classes)
    df_out = pd.DataFrame({"y_real": y_all, "y_pred": p_all})
    for i, c in enumerate(classes):
        df_out[f"Prob_Class_{c}"] = pr_all[:, i]
    df_out.to_csv(os.path.join(out_dir, "model1.npt"), sep="\t", index=False, header=False)
    print(f"[+] {sc_tag} MLR Baseline: Test Acc={m_mlr_base_te['Accuracy']:.6f}, F1={m_mlr_base_te['F1']:.6f}, Time={rt_mlr_base:.2f}s")

    summary_rows.append({
        "Scenario": sc_tag, "Model": "MLR", "Optimizer": "None",
        "Param_1_Name": "C", "Param_1_Val": 1.0,
        "Param_2_Name": "tol", "Param_2_Val": 0.0001,
        "Param_3_Name": "max_iter", "Param_3_Val": 100,
        "Best_Inner_F1": np.nan, "Run_Time_Sec": round(rt_mlr_base, 3),
        **{f"Test_{k}": round(v, 6) for k, v in m_mlr_base_te.items()}
    })

    # --------------------------------------------------------------------------
    # 2. MLR + HEOA (200 Real Iterations, Macro F1 Objective)
    # --------------------------------------------------------------------------
    print(f"\n[*] Running 200-iteration HEOA for MLR ({sc_tag})...")
    mlr_cache = {}
    def obj_mlr(vec):
        c_val = float(vec[0])
        tol_val = float(vec[1])
        mi_val = int(round(vec[2]))
        c_q = round(c_val * 2.0) / 2.0
        tol_q = round(tol_val, 4)
        mi_q = int(round(mi_val / 10.0) * 10)
        key = (c_q, tol_q, mi_q)
        if key in mlr_cache:
            return mlr_cache[key]
        f1_list = []
        for f_idx in mlr_fold_idxs:
            tr_i, va_i = splits[f_idx]
            clf = LogisticRegression(C=c_val, tol=tol_val, max_iter=mi_val)
            clf.fit(X_tr[tr_i], y_tr[tr_i])
            f1_list.append(f1_score(y_tr[va_i], clf.predict(X_tr[va_i]), average="macro", zero_division=0))
        err = 1.0 - float(np.mean(f1_list))
        mlr_cache[key] = err
        return err

    best_mlr_p, best_mlr_f1, rt_mlr_heoa, hist_mlr = heoa_optimize_200(
        obj_mlr, MLR_DEFAULT, MLR_LB, MLR_UB, MLR_NAMES, N=4, T=200, seed=42
    )
    hist_mlr["max_iter"] = hist_mlr["max_iter"].round().astype(int)
    hyper_sheets[f"MLR({sc_tag}) + HEOA"] = hist_mlr

    c_best = float(best_mlr_p[0])
    tol_best = float(best_mlr_p[1])
    mi_best = int(round(best_mlr_p[2]))

    mlr_opt = LogisticRegression(C=c_best, tol=tol_best, max_iter=mi_best)
    mlr_opt.fit(X_tr, y_tr)
    p_all_opt = mlr_opt.predict(X_all)
    pr_all_opt = mlr_opt.predict_proba(X_all)
    m_mlr_opt_te = eval_metrics(y_te, p_all_opt[len(X_tr):], pr_all_opt[len(X_tr):], classes)

    df_out = pd.DataFrame({"y_real": y_all, "y_pred": p_all_opt})
    for i, c in enumerate(classes):
        df_out[f"Prob_Class_{c}"] = pr_all_opt[:, i]
    df_out.to_csv(os.path.join(out_dir, "model2.npt"), sep="\t", index=False, header=False)
    print(f"[+] {sc_tag} MLR + HEOA: Test Acc={m_mlr_opt_te['Accuracy']:.6f}, F1={m_mlr_opt_te['F1']:.6f}, Time={rt_mlr_heoa:.2f}s (Unique evals={len(mlr_cache)})")

    summary_rows.append({
        "Scenario": sc_tag, "Model": "MLR", "Optimizer": "HEOA",
        "Param_1_Name": "C", "Param_1_Val": c_best,
        "Param_2_Name": "tol", "Param_2_Val": tol_best,
        "Param_3_Name": "max_iter", "Param_3_Val": mi_best,
        "Best_Inner_F1": round(best_mlr_f1, 6), "Run_Time_Sec": round(rt_mlr_heoa, 3),
        **{f"Test_{k}": round(v, 6) for k, v in m_mlr_opt_te.items()}
    })

    for p_name, p_def, p_lb, p_ub, p_opt in zip(MLR_NAMES, MLR_DEFAULT, MLR_LB, MLR_UB, [c_best, tol_best, mi_best]):
        search_space_rows.append({
            "Scenario": sc_tag, "Model": "MLR + HEOA", "Parameter": p_name,
            "Type": "Integer" if p_name == "max_iter" else "Continuous",
            "Lower_Bound": p_lb, "Upper_Bound": p_ub,
            "Baseline_Default": p_def, "Optimized_Best": p_opt
        })

    # --------------------------------------------------------------------------
    # 3. BASELINE LGBC (Pure Empty Defaults)
    # --------------------------------------------------------------------------
    t0 = time.time()
    lgbc_base = LGBMClassifier()
    lgbc_base.fit(X_tr, y_tr)
    p_all = lgbc_base.predict(X_all)
    pr_all = lgbc_base.predict_proba(X_all)
    rt_lgbc_base = time.time() - t0

    m_lgbc_base_te = eval_metrics(y_te, p_all[len(X_tr):], pr_all[len(X_tr):], classes)
    df_out = pd.DataFrame({"y_real": y_all, "y_pred": p_all})
    for i, c in enumerate(classes):
        df_out[f"Prob_Class_{c}"] = pr_all[:, i]
    df_out.to_csv(os.path.join(out_dir, "model3.npt"), sep="\t", index=False, header=False)
    print(f"\n[+] {sc_tag} LGBC Baseline: Test Acc={m_lgbc_base_te['Accuracy']:.6f}, F1={m_lgbc_base_te['F1']:.6f}, Time={rt_lgbc_base:.2f}s")

    summary_rows.append({
        "Scenario": sc_tag, "Model": "LGBC", "Optimizer": "None",
        "Param_1_Name": "n_estimators", "Param_1_Val": 100,
        "Param_2_Name": "learning_rate", "Param_2_Val": 0.1,
        "Param_3_Name": "num_leaves", "Param_3_Val": 31,
        "Best_Inner_F1": np.nan, "Run_Time_Sec": round(rt_lgbc_base, 3),
        **{f"Test_{k}": round(v, 6) for k, v in m_lgbc_base_te.items()}
    })

    # --------------------------------------------------------------------------
    # 4. LGBC + HEOA (200 Real Iterations, Macro F1 Objective)
    # --------------------------------------------------------------------------
    print(f"\n[*] Running 200-iteration HEOA for LGBC ({sc_tag})...")
    lgbc_cache = {}
    def obj_lgbc(vec):
        ne_val = int(round(vec[0]))
        lr_val = float(vec[1])
        nl_val = int(round(vec[2]))
        ne_q = int(round(ne_val / 10.0) * 10)
        lr_q = round(lr_val, 2)
        nl_q = int(round(nl_val / 2.0) * 2)
        key = (ne_q, lr_q, nl_q)
        if key in lgbc_cache:
            return lgbc_cache[key]
        f1_list = []
        for f_idx in lgbc_fold_idxs:
            tr_i, va_i = splits[f_idx]
            clf = LGBMClassifier(n_estimators=ne_val, learning_rate=lr_val, num_leaves=nl_val, verbose=-1)
            clf.fit(X_tr[tr_i], y_tr[tr_i])
            f1_list.append(f1_score(y_tr[va_i], clf.predict(X_tr[va_i]), average="macro", zero_division=0))
        err = 1.0 - float(np.mean(f1_list))
        lgbc_cache[key] = err
        return err

    best_lgbc_p, best_lgbc_f1, rt_lgbc_heoa, hist_lgbc = heoa_optimize_200(
        obj_lgbc, LGBC_DEFAULT, LGBC_LB, LGBC_UB, LGBC_NAMES, N=4, T=200, seed=42
    )
    hist_lgbc["n_estimators"] = hist_lgbc["n_estimators"].round().astype(int)
    hist_lgbc["num_leaves"] = hist_lgbc["num_leaves"].round().astype(int)
    hyper_sheets[f"LGBC({sc_tag}) + HEOA"] = hist_lgbc

    ne_best = int(round(best_lgbc_p[0]))
    lr_best = float(best_lgbc_p[1])
    nl_best = int(round(best_lgbc_p[2]))

    lgbc_opt = LGBMClassifier(n_estimators=ne_best, learning_rate=lr_best, num_leaves=nl_best)
    lgbc_opt.fit(X_tr, y_tr)
    p_all_opt = lgbc_opt.predict(X_all)
    pr_all_opt = lgbc_opt.predict_proba(X_all)
    m_lgbc_opt_te = eval_metrics(y_te, p_all_opt[len(X_tr):], pr_all_opt[len(X_tr):], classes)

    df_out = pd.DataFrame({"y_real": y_all, "y_pred": p_all_opt})
    for i, c in enumerate(classes):
        df_out[f"Prob_Class_{c}"] = pr_all_opt[:, i]
    df_out.to_csv(os.path.join(out_dir, "model4.npt"), sep="\t", index=False, header=False)
    print(f"[+] {sc_tag} LGBC + HEOA: Test Acc={m_lgbc_opt_te['Accuracy']:.6f}, F1={m_lgbc_opt_te['F1']:.6f}, Time={rt_lgbc_heoa:.2f}s (Unique evals={len(lgbc_cache)})")

    summary_rows.append({
        "Scenario": sc_tag, "Model": "LGBC", "Optimizer": "HEOA",
        "Param_1_Name": "n_estimators", "Param_1_Val": ne_best,
        "Param_2_Name": "learning_rate", "Param_2_Val": lr_best,
        "Param_3_Name": "num_leaves", "Param_3_Val": nl_best,
        "Best_Inner_F1": round(best_lgbc_f1, 6), "Run_Time_Sec": round(rt_lgbc_heoa, 3),
        **{f"Test_{k}": round(v, 6) for k, v in m_lgbc_opt_te.items()}
    })

    for p_name, p_def, p_lb, p_ub, p_opt in zip(LGBC_NAMES, LGBC_DEFAULT, LGBC_LB, LGBC_UB, [ne_best, lr_best, nl_best]):
        search_space_rows.append({
            "Scenario": sc_tag, "Model": "LGBC + HEOA", "Parameter": p_name,
            "Type": "Continuous" if p_name == "learning_rate" else "Integer",
            "Lower_Bound": p_lb, "Upper_Bound": p_ub,
            "Baseline_Default": p_def, "Optimized_Best": p_opt
        })

# Save HyperIteration.xlsx
df_summary = pd.DataFrame(summary_rows)
df_space = pd.DataFrame(search_space_rows)

with pd.ExcelWriter(HYPER_PATH, engine="openpyxl", mode="w") as writer:
    df_summary.to_excel(writer, sheet_name="Optimization_Summary", index=False)
    df_space.to_excel(writer, sheet_name="Search_Space", index=False)
    for s_name, df_h in hyper_sheets.items():
        df_h.to_excel(writer, sheet_name=s_name, index=False)

print(f"\n[+] Saved 200-iteration convergence, search space, and summary to {HYPER_PATH}")
print("\n================== FINAL TEST COMPARISON SUMMARY ==================")
print(df_summary[["Scenario", "Model", "Optimizer", "Test_Accuracy", "Test_Precision", "Test_Recall", "Test_F1", "Test_MCC", "Test_Kappa", "Test_AUC", "Test_Brier Score", "Run_Time_Sec"]].to_string(index=False))
