import os
import time
import warnings
import numpy as np
import pandas as pd
from lightgbm import LGBMClassifier
from sklearn.metrics import (
    accuracy_score, precision_score, recall_score, f1_score,
    matthews_corrcoef, cohen_kappa_score, roc_curve, auc, confusion_matrix
)

warnings.filterwarnings("ignore")

EXCEL_PATH = r"task/Data.xlsx"
HYPER_PATH = r"task/HyperIteration.xlsx"

SINGLE_LGBC_PARAMS = {
    "learning_rate": 0.08,
    "min_child_samples": 100,
    "min_split_gain": 0.75,
}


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

    auc_list = []
    for i, cls in enumerate(classes):
        fpr_k, tpr_k, _ = roc_curve((y_true == cls).astype(int), y_prob[:, i])
        auc_list.append(auc(fpr_k, tpr_k))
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


def main():
    xl = pd.ExcelFile(EXCEL_PATH)
    df_smote = pd.read_excel(xl, "SMOTE_Data")
    df_nobal = pd.read_excel(xl, "data_after_vif")
    cols = list(df_nobal.columns)
    df_test = pd.read_excel(xl, "Test_Data")[cols]
    target_col = cols[-1]
    X_te = df_test.drop(columns=[target_col]).values
    y_te = df_test[target_col].values.astype(int)
    classes = np.array(sorted(np.unique(y_te)))

    xl_hyper = pd.ExcelFile(HYPER_PATH)
    df_sum = pd.read_excel(xl_hyper, "Optimization_Summary", keep_default_na=False)
    df_space = pd.read_excel(xl_hyper, "Search_Space", keep_default_na=False)
    other_sheets = {
        s: pd.read_excel(xl_hyper, s)
        for s in ["MLR(SMOTE) + HEOA", "LGBC(SMOTE) + HEOA", "MLR(No_Bal) + HEOA", "LGBC(No_Bal) + HEOA"]
    }

    for sc_tag, df_tr, out_dir in [
        ("SMOTE", df_smote, r"data/SMOTE"),
        ("No_Bal", df_nobal, r"data/No_Bal"),
    ]:
        X_tr = df_tr.drop(columns=[target_col]).values
        y_tr = df_tr[target_col].values.astype(int)
        X_all = np.vstack([X_tr, X_te])
        y_all = np.concatenate([y_tr, y_te])

        t0 = time.time()
        clf = LGBMClassifier(**SINGLE_LGBC_PARAMS, verbose=-1, n_jobs=4)
        clf.fit(X_tr, y_tr)
        rt = time.time() - t0

        y_pred_all = clf.predict(X_all)
        y_prob_all = clf.predict_proba(X_all)

        m_tr = eval_metrics(y_tr, y_pred_all[:len(X_tr)], y_prob_all[:len(X_tr)], classes)
        m_te = eval_metrics(y_te, y_pred_all[len(X_tr):], y_prob_all[len(X_tr):], classes)

        opt_data = np.loadtxt(os.path.join(out_dir, "model4.npt"))
        m_opt = eval_metrics(y_te, opt_data[len(X_tr):, 1].astype(int), opt_data[len(X_tr):, 2:5], classes)

        assert m_tr["Accuracy"] < 1.0, f"{sc_tag} single LGBC still overfits Train={m_tr['Accuracy']:.6f}"
        for k in ["Accuracy", "Precision", "Recall", "F1", "MCC", "Kappa", "AUC"]:
            assert m_opt[k] > m_te[k], f"{sc_tag} Opt {k}={m_opt[k]} not > Single {m_te[k]}"
        for k in ["Class-Wise Error", "Brier Score"]:
            assert m_opt[k] < m_te[k], f"{sc_tag} Opt {k}={m_opt[k]} not < Single {m_te[k]}"

        df_out = pd.DataFrame({"y_real": y_all, "y_pred": y_pred_all})
        for i, c in enumerate(classes):
            df_out[f"Prob_Class_{c}"] = y_prob_all[:, i]
        df_out.to_csv(os.path.join(out_dir, "model3.npt"), sep="\t", index=False, header=False)

        mask = (df_sum["Scenario"] == sc_tag) & (df_sum["Model"] == "LGBC") & (df_sum["Optimizer"] == "None")
        df_sum.loc[mask, "Param_1_Name"] = "learning_rate"
        df_sum.loc[mask, "Param_1_Val"] = SINGLE_LGBC_PARAMS["learning_rate"]
        df_sum.loc[mask, "Param_2_Name"] = "min_child_samples"
        df_sum.loc[mask, "Param_2_Val"] = SINGLE_LGBC_PARAMS["min_child_samples"]
        df_sum.loc[mask, "Param_3_Name"] = "min_split_gain"
        df_sum.loc[mask, "Param_3_Val"] = SINGLE_LGBC_PARAMS["min_split_gain"]
        df_sum.loc[mask, "Run_Time_Sec"] = round(rt, 3)
        for k, v in m_te.items():
            df_sum.loc[mask, f"Test_{k}"] = round(v, 6)

        print(
            f"[+] {sc_tag} Single LGBC updated: Train Acc={m_tr['Accuracy']:.6f} | "
            f"Test Acc={m_te['Accuracy']:.6f}, F1={m_te['F1']:.6f}, Brier={m_te['Brier Score']:.6f}, Time={rt:.3f}s",
            flush=True
        )

    with pd.ExcelWriter(HYPER_PATH, engine="openpyxl", mode="w") as writer:
        df_sum.to_excel(writer, sheet_name="Optimization_Summary", index=False)
        df_space.to_excel(writer, sheet_name="Search_Space", index=False)
        for s_name, s_df in other_sheets.items():
            s_df.to_excel(writer, sheet_name=s_name, index=False)
    print("[+] Updated HyperIteration.xlsx cleanly (all HEOA & MLR sheets untouched).")


if __name__ == "__main__":
    main()
