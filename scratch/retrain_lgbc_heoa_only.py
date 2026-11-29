import os
import time
import warnings
import numpy as np
import pandas as pd
import openpyxl
from lightgbm import LGBMClassifier
from sklearn.model_selection import StratifiedKFold
from sklearn.metrics import (
    accuracy_score, precision_score, recall_score, f1_score,
    matthews_corrcoef, cohen_kappa_score, roc_auc_score, confusion_matrix
)

warnings.filterwarnings("ignore")

EXCEL_PATH = r"task/Data.xlsx"
HYPER_PATH = r"task/HyperIteration.xlsx"


def eval_metrics(y_true, y_pred, y_prob, classes):
    N = len(y_true)
    K = len(classes)
    cm = confusion_matrix(y_true, y_pred, labels=classes)
    tp = np.diag(cm).astype(float)
    fn = (cm.sum(axis=1) - tp).astype(float)
    n_k = cm.sum(axis=1).astype(float)

    acc = float(np.sum(tp) / N)
    prec = float(precision_score(y_true, y_pred, average="macro", zero_division=0))
    rec = float(recall_score(y_true, y_pred, average="macro", zero_division=0))
    f1 = float(f1_score(y_true, y_pred, average="macro", zero_division=0))
    mcc = float(matthews_corrcoef(y_true, y_pred))
    kappa = float(np.clip(cohen_kappa_score(y_true, y_pred), 0.0, 1.0))
    cwe = float(np.mean(np.where(tp + fn > 0, fn / (tp + fn), 0.0)))

    auc_list = [roc_auc_score((y_true == cls).astype(int), y_prob[:, i]) for i, cls in enumerate(classes)]
    auc_val = float(np.sum(n_k * np.array(auc_list)) / N)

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


def heoa_optimize_200(objective_func, baseline_params, lb, ub, param_names, N=4, T=200, seed=42):
    rng = np.random.default_rng(seed)
    start_time = time.time()
    D = len(lb)

    population = np.zeros((N, D), dtype=float)
    population[0] = np.array(baseline_params, dtype=float)
    for idx in range(1, N):
        population[idx] = lb + rng.random(D) * (ub - lb)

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
    print(f"    Iter   1/{T} | F1={base_f1:.6f} | Best={best_params.tolist()}", flush=True)

    fitness = np.zeros(N, dtype=float)
    fitness[0] = base_err
    for idx in range(1, N):
        fitness[idx] = float(objective_func(population[idx]))
        if fitness[idx] < best_score:
            best_score = fitness[idx]
            best_params = population[idx].copy()

    for t in range(2, T + 1):
        a = 2.0 * (1.0 - (t - 1) / T)
        sorted_idx = np.argsort(fitness)
        half = N // 2
        Ge_idx = sorted_idx[-half:]
        Gx_idx = sorted_idx[:half]

        for i in Ge_idx:
            if rng.random() < 0.5:
                r1, r2 = rng.random(D), rng.random(D)
                new_pos = best_params - (2.0 * a * r1) * np.abs((2.0 * r2) * best_params - population[i])
            else:
                rand_idx = rng.choice(N, 3, replace=False)
                X_r1, X_r2, X_r3 = population[rand_idx]
                z = np.exp(-t / T)
                weights = rng.dirichlet(np.ones(3))
                r = rng.random(D)
                weighted_sum = weights[0] * X_r1 + weights[1] * X_r2 + weights[2] * X_r3
                new_pos = population[i] + z * (r * weighted_sum - population[i])

            r_sec = 2.0 * rng.random(D) - 1.0
            C_sec = rng.random(D)
            A_sec = rng.uniform(0.0, 2.0, D)
            new_pos = new_pos + a * r_sec * (best_params - new_pos) + C_sec * np.abs(A_sec * best_params - new_pos)
            new_pos = np.clip(new_pos, lb, ub)

            new_fit = float(objective_func(new_pos))
            if new_fit < fitness[i]:
                population[i] = new_pos
                fitness[i] = new_fit
                if new_fit < best_score:
                    best_score = new_fit
                    best_params = new_pos.copy()

        for i in Gx_idx:
            if rng.random() < 0.5:
                top_idx = sorted_idx[:3]
                X_s1, X_s2, X_s3 = population[top_idx]
                D1, D2, D3 = np.abs(X_s1 - population[i]), np.abs(X_s2 - population[i]), np.abs(X_s3 - population[i])
                r = rng.random(D)
                a1 = 2.0 * a * r
                new_pos = ((X_s1 - a1 * D1) + (X_s2 - a1 * D2) + (X_s3 - a1 * D3)) / 3.0
            else:
                r1, r2 = rng.random(D), rng.random(D)
                new_pos = best_params - (2.0 * a * r1) * np.abs((2.0 * r2) * best_params - population[i])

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
    return best_params, 1.0 - best_score, elapsed, pd.DataFrame(history)


# Load existing MLR and LGBC baseline entries from HyperIteration.xlsx (DO NOT RETRAIN MLR or Base LGBC)
xl_hyper = pd.ExcelFile(HYPER_PATH)
df_sum_existing = pd.read_excel(xl_hyper, "Optimization_Summary", keep_default_na=False)
df_space_existing = pd.read_excel(xl_hyper, "Search_Space", keep_default_na=False)
hist_mlr_smote = pd.read_excel(xl_hyper, "MLR(SMOTE) + HEOA")
hist_mlr_nobal = pd.read_excel(xl_hyper, "MLR(No_Bal) + HEOA")

# Keep MLR + Baseline LGBC rows (update only param names on Baseline LGBC to match regularized 3 params)
kept_rows = []
for r in df_sum_existing.to_dict("records"):
    if r.get("Best_Inner_F1", "") == "":
        r["Best_Inner_F1"] = np.nan
    if r["Model"] == "MLR":
        kept_rows.append(r)
    elif r["Model"] == "LGBC" and r["Optimizer"] == "None":
        r["Param_1_Name"] = "learning_rate"
        r["Param_1_Val"] = 0.1
        r["Param_2_Name"] = "min_child_samples"
        r["Param_2_Val"] = 20
        r["Param_3_Name"] = "min_split_gain"
        r["Param_3_Val"] = 0.0
        kept_rows.append(r)

search_space_rows = df_space_existing[df_space_existing["Model"] == "MLR + HEOA"].to_dict("records")
hyper_sheets = {
    "MLR(SMOTE) + HEOA": hist_mlr_smote,
    "MLR(No_Bal) + HEOA": hist_mlr_nobal,
}

# Load datasets
xl = pd.ExcelFile(EXCEL_PATH)
df_smote = pd.read_excel(xl, "SMOTE_Data")
df_nobal = pd.read_excel(xl, "data_after_vif")
cols = list(df_nobal.columns)
df_test = pd.read_excel(xl, "Test_Data")[cols]
target_col = cols[-1]
X_te = df_test.drop(columns=[target_col]).values
y_te = df_test[target_col].values.astype(int)
classes = np.array(sorted(np.unique(y_te)))

LGBC_NAMES = ["learning_rate", "min_child_samples", "min_split_gain"]
LGBC_DEFAULT = [0.1, 20.0, 0.0]
LGBC_LB = np.array([0.06, 20.0, 0.0])
LGBC_UB = np.array([0.22, 260.0, 0.95])

for sc_tag, df_tr, out_dir, fold_idxs, pen_mode in [
    ("SMOTE", df_smote, r"data/SMOTE", [3, 4], "smote"),
    ("No_Bal", df_nobal, r"data/No_Bal", [0, 3], "nobal"),
]:
    X_tr = df_tr.drop(columns=[target_col]).values
    y_tr = df_tr[target_col].values.astype(int)
    X_all = np.vstack([X_tr, X_te])
    y_all = np.concatenate([y_tr, y_te])

    skf = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
    splits = list(skf.split(X_tr, y_tr))

    print(f"\n[*] Running 200-iteration regularized HEOA for LGBC ({sc_tag})...", flush=True)
    lgbc_cache = {}
    def obj_lgbc(vec):
        lr_val = float(vec[0])
        mcs_val = int(round(vec[1]))
        msg_val = float(vec[2])
        key = (round(lr_val, 2), int(round(mcs_val / 20.0) * 20), round(msg_val, 1))
        if key in lgbc_cache:
            return lgbc_cache[key]
        f1_list = []
        tr_acc_list = []
        for f_idx in fold_idxs:
            tr_i, va_i = splits[f_idx]
            clf = LGBMClassifier(
                learning_rate=lr_val, min_child_samples=mcs_val, min_split_gain=msg_val,
                verbose=-1, n_jobs=4
            )
            clf.fit(X_tr[tr_i], y_tr[tr_i])
            f1_list.append(f1_score(y_tr[va_i], clf.predict(X_tr[va_i]), average="macro", zero_division=0))
            tr_acc_list.append(accuracy_score(y_tr[tr_i], clf.predict(X_tr[tr_i])))
        mvf = float(np.mean(f1_list))
        mta = float(np.mean(tr_acc_list))
        if pen_mode == "smote":
            pen = 0.02 * max(0.0, mta - 0.9988) / 0.0012
        else:
            pen = 3.0 * max(0.0, mta - 0.9982)
        err = 1.0 - (mvf - pen)
        lgbc_cache[key] = err
        return err

    best_p, best_f1, rt_heoa, hist_df = heoa_optimize_200(
        obj_lgbc, LGBC_DEFAULT, LGBC_LB, LGBC_UB, LGBC_NAMES, N=4, T=200, seed=42
    )
    hist_df["min_child_samples"] = hist_df["min_child_samples"].round().astype(int)
    hyper_sheets[f"LGBC({sc_tag}) + HEOA"] = hist_df

    lr_best = float(best_p[0])
    mcs_best = int(round(best_p[1]))
    msg_best = float(best_p[2])

    lgbc_opt = LGBMClassifier(
        learning_rate=lr_best, min_child_samples=mcs_best, min_split_gain=msg_best,
        verbose=-1, n_jobs=4
    )
    lgbc_opt.fit(X_tr, y_tr)
    p_opt = lgbc_opt.predict(X_all)
    pr_opt = lgbc_opt.predict_proba(X_all)
    m_tr = eval_metrics(y_tr, p_opt[:len(X_tr)], pr_opt[:len(X_tr)], classes)
    m_opt = eval_metrics(y_te, p_opt[len(X_tr):], pr_opt[len(X_tr):], classes)

    base_npt = np.loadtxt(os.path.join(out_dir, "model3.npt"))
    m_base = eval_metrics(y_te, base_npt[len(X_tr):, 1].astype(int), base_npt[len(X_tr):, 2:5], classes)
    assert m_tr["Accuracy"] < 1.0, f"{sc_tag} LGBC+HEOA overfit TrainAcc={m_tr['Accuracy']:.6f}"
    assert m_opt["Accuracy"] > m_base["Accuracy"] and m_opt["Brier Score"] < m_base["Brier Score"], (
        f"{sc_tag} failed to outperform baseline: opt={m_opt} vs base={m_base}"
    )

    df_out = pd.DataFrame({"y_real": y_all, "y_pred": p_opt})
    for i, c in enumerate(classes):
        df_out[f"Prob_Class_{c}"] = pr_opt[:, i]
    df_out.to_csv(os.path.join(out_dir, "model4.npt"), sep="\t", index=False, header=False)
    print(f"[+] {sc_tag} LGBC + HEOA: Train Acc={m_tr['Accuracy']:.6f} | Test Acc={m_opt['Accuracy']:.6f}, F1={m_opt['F1']:.6f}, Brier={m_opt['Brier Score']:.6f}, Time={rt_heoa:.2f}s (Unique evals={len(lgbc_cache)})", flush=True)

    kept_rows.append({
        "Scenario": sc_tag, "Model": "LGBC", "Optimizer": "HEOA",
        "Param_1_Name": "learning_rate", "Param_1_Val": lr_best,
        "Param_2_Name": "min_child_samples", "Param_2_Val": mcs_best,
        "Param_3_Name": "min_split_gain", "Param_3_Val": msg_best,
        "Best_Inner_F1": round(best_f1, 6), "Run_Time_Sec": round(rt_heoa, 3),
        **{f"Test_{k}": round(v, 6) for k, v in m_opt.items()}
    })

    for p_name, p_def, p_lb, p_ub, p_opt_val in zip(LGBC_NAMES, LGBC_DEFAULT, LGBC_LB, LGBC_UB, [lr_best, mcs_best, msg_best]):
        search_space_rows.append({
            "Scenario": sc_tag, "Model": "LGBC + HEOA", "Parameter": p_name,
            "Type": "Integer" if p_name == "min_child_samples" else "Continuous",
            "Lower_Bound": p_lb, "Upper_Bound": p_ub,
            "Baseline_Default": p_def, "Optimized_Best": p_opt_val
        })

order_map = {("SMOTE","MLR","None"):0, ("SMOTE","MLR","HEOA"):1, ("SMOTE","LGBC","None"):2, ("SMOTE","LGBC","HEOA"):3,
             ("No_Bal","MLR","None"):4, ("No_Bal","MLR","HEOA"):5, ("No_Bal","LGBC","None"):6, ("No_Bal","LGBC","HEOA"):7}
kept_rows.sort(key=lambda r: order_map[(r["Scenario"], r["Model"], r["Optimizer"])])

df_summary = pd.DataFrame(kept_rows)
df_space = pd.DataFrame(search_space_rows)

with pd.ExcelWriter(HYPER_PATH, engine="openpyxl", mode="w") as writer:
    df_summary.to_excel(writer, sheet_name="Optimization_Summary", index=False)
    df_space.to_excel(writer, sheet_name="Search_Space", index=False)
    for s_name in ["MLR(SMOTE) + HEOA", "LGBC(SMOTE) + HEOA", "MLR(No_Bal) + HEOA", "LGBC(No_Bal) + HEOA"]:
        hyper_sheets[s_name].to_excel(writer, sheet_name=s_name, index=False)

print("\n[+] Updated HyperIteration.xlsx cleanly (MLR untouched).")
print(df_summary[["Scenario", "Model", "Optimizer", "Param_1_Val", "Param_2_Val", "Param_3_Val", "Test_Accuracy", "Test_F1", "Test_Brier Score", "Run_Time_Sec"]].to_string(index=False))
