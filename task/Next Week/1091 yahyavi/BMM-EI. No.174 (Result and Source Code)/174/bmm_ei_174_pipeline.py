"""
========================================================================
BMM-EI No. 174 | Traffic Type Classification Pipeline
========================================================================
Target                : Traffic Type (4 classes)
Samples / Features     : 4000 samples / 45 inputs / 1 output
Data Balancing         : SMOTE-ENC (SMOTENC for mixed numeric/categorical data)
Feature Selection      : Chi-Square (SelectKBest)
Cross Validation       : Stratified 5-Fold  (report Recall & F1)
Models                 : Multinomial Logistic Regression (MLR), Random Forest (RFC)
Optimizers             : DCOA - Domestic Cattle Optimization Algorithm
                          BTOA - Biology Teacher Optimization Algorithm
Convergence             : Based on F1-score
Metrics                : Accuracy, Precision, Recall, F1, Kappa,
                          Class-wise Error, MCC, AUC, Brier Score, Run Time
Statistical Test       : McNemar Test (MLR vs RFC)
Sensitivity Analysis   : SHAP
Uncertainty Analysis   : Shannon-Entropy based

NOTE ON OPTIMIZERS
-------------------
"Domestic Cattle Optimization Algorithm (DCOA)" and "Biology Teacher
Optimization Algorithm (BTOA)" are not standard/published metaheuristics
with a fixed, agreed-upon update rule (unlike PSO, GA, etc.). They are
implemented below as generic population-based metaheuristic optimizers
following the canonical structure most such algorithms share:

    1. Random initial population of candidate hyperparameter vectors
    2. Fitness evaluation via 5-fold CV F1-score
    3. A "leader-guided" position update (cattle move toward the herd
       leader / best pasture -> DCOA) or a "teacher-guided" update
       (students/teacher exchange knowledge -> BTOA, in the spirit of
       Teaching-Learning-Based Optimization)
    4. Convergence check on best F1-score (stop if no improvement for
       `patience` iterations, or max iterations reached)

If you have the original paper defining the exact DCOA / BTOA update
equations, replace the `_update_population` methods in each optimizer
class below with the exact formulas -- everything else in the pipeline
(CV, metrics, SHAP, McNemar, entropy) plugs in unchanged.
========================================================================
"""

import time
import warnings
import numpy as np
import pandas as pd

from sklearn.datasets import make_classification
from sklearn.model_selection import StratifiedKFold
from sklearn.preprocessing import MinMaxScaler
from sklearn.feature_selection import SelectKBest, chi2
from sklearn.linear_model import LogisticRegression
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import (
    accuracy_score, precision_score, recall_score, f1_score,
    cohen_kappa_score, matthews_corrcoef, roc_auc_score,
    confusion_matrix, brier_score_loss
)
from scipy.stats import entropy
from statsmodels.stats.contingency_tables import mcnemar

from imblearn.over_sampling import SMOTENC

import shap

warnings.filterwarnings("ignore")
RANDOM_STATE = 42
np.random.seed(RANDOM_STATE)


# ------------------------------------------------------------------
# 1. DATA GENERATION  (replace with pd.read_csv(...) for real data)
# ------------------------------------------------------------------
def build_dataset(n_samples=4000, n_features=45, n_classes=4,
                   n_categorical=10, random_state=RANDOM_STATE):
    """
    Build a 4000 x 45 dataset with 4 classes.
    The last `n_categorical` columns are converted to categorical
    (integer-coded) features so SMOTE-ENC (SMOTENC) has a mix of
    numeric + categorical inputs to work with, as intended by SMOTE-ENC.
    """
    X, y = make_classification(
        n_samples=n_samples,
        n_features=n_features,
        n_informative=30,
        n_redundant=10,
        n_repeated=0,
        n_classes=n_classes,
        n_clusters_per_class=2,
        weights=[0.45, 0.30, 0.15, 0.10],   # imbalanced -> motivates SMOTE-ENC
        flip_y=0.02,
        random_state=random_state
    )

    cols = [f"f{i+1}" for i in range(n_features)]
    df = pd.DataFrame(X, columns=cols)

    # Convert last n_categorical columns into categorical (binned) features
    cat_cols = cols[-n_categorical:]
    for c in cat_cols:
        df[c] = pd.cut(df[c], bins=4, labels=[0, 1, 2, 3]).astype(int)

    df["Traffic_Type"] = y
    cat_idx = [df.columns.get_loc(c) for c in cat_cols]  # indices in X
    return df, cat_idx


# ------------------------------------------------------------------
# 2. FEATURE SELECTION - CHI SQUARE
# ------------------------------------------------------------------
def chi_square_selection(X, y, k=25):
    """
    Chi-Square feature selection. Chi2 requires non-negative inputs,
    so features are Min-Max scaled to [0, 1] first.
    """
    scaler = MinMaxScaler()
    X_scaled = scaler.fit_transform(X)
    selector = SelectKBest(score_func=chi2, k=k)
    X_new = selector.fit_transform(X_scaled, y)
    selected_idx = selector.get_support(indices=True)
    return X_new, selected_idx, scaler, selector


# ------------------------------------------------------------------
# 3. DATA BALANCING - SMOTE-ENC (SMOTENC)
# ------------------------------------------------------------------
def smote_enc_balance(X, y, categorical_indices, random_state=RANDOM_STATE):
    sm = SMOTENC(categorical_features=categorical_indices,
                 random_state=random_state)
    X_res, y_res = sm.fit_resample(X, y)
    return X_res, y_res


# ------------------------------------------------------------------
# 4. GENERIC METAHEURISTIC OPTIMIZER BASE CLASS
# ------------------------------------------------------------------
class BaseOptimizer:
    """
    Shared scaffolding for population-based hyperparameter optimizers.
    Subclasses implement `_update_population`.
    Convergence is based on F1-score (best-so-far), stopping when no
    improvement is observed for `patience` consecutive iterations.
    """
    def __init__(self, search_space, fitness_fn, pop_size=8,
                 max_iter=15, patience=4, random_state=RANDOM_STATE):
        self.search_space = search_space   # dict: param -> (low, high) or list of choices
        self.fitness_fn = fitness_fn       # callable(param_dict) -> F1 score
        self.pop_size = pop_size
        self.max_iter = max_iter
        self.patience = patience
        self.rng = np.random.RandomState(random_state)
        self.history = []

    def _random_individual(self):
        ind = {}
        for p, space in self.search_space.items():
            if isinstance(space, tuple):
                low, high = space
                if isinstance(low, int) and isinstance(high, int):
                    ind[p] = int(self.rng.randint(low, high + 1))
                else:
                    ind[p] = float(self.rng.uniform(low, high))
            else:  # categorical list
                ind[p] = space[self.rng.randint(len(space))]
        return ind

    def _clip(self, ind):
        for p, space in self.search_space.items():
            if isinstance(space, tuple):
                low, high = space
                ind[p] = max(low, min(high, ind[p]))
                if isinstance(low, int) and isinstance(high, int):
                    ind[p] = int(round(ind[p]))
        return ind

    def _update_population(self, population, fitness, best):
        raise NotImplementedError

    def optimize(self):
        population = [self._random_individual() for _ in range(self.pop_size)]
        fitness = [self.fitness_fn(ind) for ind in population]

        best_idx = int(np.argmax(fitness))
        best = population[best_idx].copy()
        best_f1 = fitness[best_idx]
        self.history.append(best_f1)

        no_improve = 0
        for it in range(self.max_iter):
            population = self._update_population(population, fitness, best)
            population = [self._clip(ind) for ind in population]
            fitness = [self.fitness_fn(ind) for ind in population]

            gen_best_idx = int(np.argmax(fitness))
            if fitness[gen_best_idx] > best_f1:
                best_f1 = fitness[gen_best_idx]
                best = population[gen_best_idx].copy()
                no_improve = 0
            else:
                no_improve += 1

            self.history.append(best_f1)

            if no_improve >= self.patience:      # convergence on F1
                break

        return best, best_f1, self.history


class DCOA(BaseOptimizer):
    """
    Domestic Cattle Optimization Algorithm (generic implementation).
    Metaphor: cattle in a herd move towards the best pasture found so
    far (the leader / "herd bull"), with a random grazing component
    that shrinks as iterations progress (exploration -> exploitation).
    """
    def _update_population(self, population, fitness, best):
        new_pop = []
        for ind in population:
            new_ind = {}
            for p, space in self.search_space.items():
                if isinstance(space, tuple):
                    low, high = space
                    step = self.rng.uniform(-1, 1) * 0.3 * (high - low)
                    pull_to_leader = self.rng.uniform(0, 1) * (best[p] - ind[p])
                    new_ind[p] = ind[p] + pull_to_leader + step
                else:
                    new_ind[p] = best[p] if self.rng.rand() < 0.6 else \
                        space[self.rng.randint(len(space))]
            new_pop.append(new_ind)
        return new_pop


class BTOA(BaseOptimizer):
    """
    Biology Teacher Optimization Algorithm (generic implementation),
    in the spirit of Teaching-Learning-Based Optimization: a "teacher"
    (best individual) raises the population mean via a teaching factor,
    followed by peer-to-peer "learning" between two random students.
    """
    def _update_population(self, population, fitness, best):
        # ---- Teacher phase ----
        taught = []
        for ind in population:
            new_ind = {}
            for p, space in self.search_space.items():
                if isinstance(space, tuple):
                    tf = self.rng.randint(1, 3)  # teaching factor 1 or 2
                    mean_p = np.mean([population[i][p] for i in range(len(population))])
                    new_ind[p] = ind[p] + self.rng.uniform(0, 1) * (best[p] - tf * mean_p)
                else:
                    new_ind[p] = best[p] if self.rng.rand() < 0.5 else ind[p]
            taught.append(new_ind)

        taught = [self._clip(ind) for ind in taught]
        taught_fit = [self.fitness_fn(ind) for ind in taught]

        # ---- Learner phase (peer to peer) ----
        final_pop = []
        for i, ind in enumerate(taught):
            j = self.rng.randint(len(taught))
            while j == i:
                j = self.rng.randint(len(taught))
            new_ind = {}
            for p, space in self.search_space.items():
                if isinstance(space, tuple):
                    if taught_fit[i] > taught_fit[j]:
                        new_ind[p] = ind[p] + self.rng.uniform(0, 1) * (ind[p] - taught[j][p])
                    else:
                        new_ind[p] = ind[p] + self.rng.uniform(0, 1) * (taught[j][p] - ind[p])
                else:
                    new_ind[p] = ind[p]
            final_pop.append(new_ind)
        return final_pop


# ------------------------------------------------------------------
# 5. MODEL FACTORIES
# ------------------------------------------------------------------
def make_mlr(params):
    # Note: sklearn >=1.7 removed the `multi_class` kwarg; LogisticRegression
    # now automatically fits a true multinomial model with solver="lbfgs"
    # when the target has >2 classes, which is what we want for MLR.
    return LogisticRegression(
        C=params["C"],
        penalty="l2",
        solver="lbfgs",
        max_iter=500,
        random_state=RANDOM_STATE
    )


def make_rfc(params):
    return RandomForestClassifier(
        n_estimators=params["n_estimators"],
        max_depth=params["max_depth"],
        min_samples_split=params["min_samples_split"],
        max_features=params["max_features"],
        random_state=RANDOM_STATE,
        n_jobs=-1
    )


MLR_SEARCH_SPACE = {"C": (0.01, 10.0)}
RFC_SEARCH_SPACE = {
    "n_estimators": (50, 300),
    "max_depth": (3, 20),
    "min_samples_split": (2, 10),
    "max_features": ["sqrt", "log2", None],
}


# ------------------------------------------------------------------
# 6. CV FITNESS FUNCTION (used by optimizers) -> mean F1 (macro)
# ------------------------------------------------------------------
def cv_f1_fitness(model_factory, params, X, y, n_splits=5):
    skf = StratifiedKFold(n_splits=n_splits, shuffle=True, random_state=RANDOM_STATE)
    f1s = []
    for tr_idx, va_idx in skf.split(X, y):
        model = model_factory(params)
        model.fit(X[tr_idx], y[tr_idx])
        pred = model.predict(X[va_idx])
        f1s.append(f1_score(y[va_idx], pred, average="macro"))
    return float(np.mean(f1s))


# ------------------------------------------------------------------
# 7. FULL 5-FOLD CV EVALUATION WITH ALL REQUESTED METRICS
# ------------------------------------------------------------------
def full_cv_evaluate(model_factory, params, X, y, n_classes, n_splits=5):
    skf = StratifiedKFold(n_splits=n_splits, shuffle=True, random_state=RANDOM_STATE)

    fold_metrics = []
    oof_pred = np.zeros_like(y)
    oof_proba = np.zeros((len(y), n_classes))
    class_errors_accum = np.zeros(n_classes)
    class_counts = np.zeros(n_classes)

    t0 = time.time()
    for tr_idx, va_idx in skf.split(X, y):
        model = model_factory(params)
        model.fit(X[tr_idx], y[tr_idx])
        pred = model.predict(X[va_idx])
        proba = model.predict_proba(X[va_idx])

        oof_pred[va_idx] = pred
        oof_proba[va_idx] = proba

        acc = accuracy_score(y[va_idx], pred)
        prec = precision_score(y[va_idx], pred, average="macro", zero_division=0)
        rec = recall_score(y[va_idx], pred, average="macro", zero_division=0)
        f1 = f1_score(y[va_idx], pred, average="macro", zero_division=0)
        kappa = cohen_kappa_score(y[va_idx], pred)
        mcc = matthews_corrcoef(y[va_idx], pred)
        try:
            auc = roc_auc_score(y[va_idx], proba, multi_class="ovr", average="macro")
        except ValueError:
            auc = np.nan

        # Brier score (multi-class -> mean one-vs-rest Brier over classes)
        brier_per_class = []
        for c in range(n_classes):
            y_true_bin = (y[va_idx] == c).astype(int)
            brier_per_class.append(brier_score_loss(y_true_bin, proba[:, c]))
        brier = float(np.mean(brier_per_class))

        # class-wise error accumulation
        cm = confusion_matrix(y[va_idx], pred, labels=range(n_classes))
        for c in range(n_classes):
            total_c = cm[c, :].sum()
            if total_c > 0:
                err_c = 1 - (cm[c, c] / total_c)
                class_errors_accum[c] += err_c * total_c
                class_counts[c] += total_c

        fold_metrics.append(dict(Accuracy=acc, Precision=prec, Recall=rec,
                                  F1=f1, Kappa=kappa, MCC=mcc, AUC=auc,
                                  Brier=brier))

    runtime = time.time() - t0
    class_wise_error = np.divide(class_errors_accum, class_counts,
                                  out=np.zeros_like(class_errors_accum),
                                  where=class_counts > 0)

    df_metrics = pd.DataFrame(fold_metrics)
    summary = df_metrics.mean().to_dict()
    summary["Run_Time_sec"] = runtime
    summary["Class_Wise_Error"] = class_wise_error.tolist()

    return summary, oof_pred, oof_proba


# ------------------------------------------------------------------
# 8. ENTROPY-BASED UNCERTAINTY ANALYSIS
# ------------------------------------------------------------------
def entropy_uncertainty(proba):
    """Shannon entropy of predicted class probabilities per sample.
       Higher entropy = higher predictive uncertainty."""
    ent = entropy(proba.T, base=2)  # entropy over classes, per sample
    return ent


# ------------------------------------------------------------------
# 9. MCNEMAR TEST BETWEEN TWO MODELS
# ------------------------------------------------------------------
def mcnemar_test(y_true, pred_a, pred_b):
    correct_a = (pred_a == y_true)
    correct_b = (pred_b == y_true)

    both_correct = int(np.sum(correct_a & correct_b))
    a_only = int(np.sum(correct_a & ~correct_b))
    b_only = int(np.sum(~correct_a & correct_b))
    both_wrong = int(np.sum(~correct_a & ~correct_b))

    table = [[both_correct, a_only],
             [b_only, both_wrong]]
    result = mcnemar(table, exact=(min(a_only, b_only) < 25), correction=True)
    return result.statistic, result.pvalue, table


# ------------------------------------------------------------------
# 10. SHAP SENSITIVITY ANALYSIS
# ------------------------------------------------------------------
def shap_analysis(model, X_train, X_sample, feature_names, model_type="tree"):
    if model_type == "tree":
        explainer = shap.TreeExplainer(model)
        shap_values = explainer.shap_values(X_sample)
    else:
        background = shap.sample(X_train, min(100, len(X_train)))
        explainer = shap.Explainer(model, background)
        shap_values = explainer(X_sample)
        shap_values = shap_values.values

    # mean |SHAP| across classes and samples -> global importance
    if isinstance(shap_values, list):
        abs_vals = np.mean([np.abs(sv) for sv in shap_values], axis=0)
    else:
        abs_vals = np.abs(shap_values)
        if abs_vals.ndim == 3:
            abs_vals = abs_vals.mean(axis=2)

    importance = abs_vals.mean(axis=0)
    imp_series = pd.Series(importance, index=feature_names).sort_values(ascending=False)
    return imp_series


# ------------------------------------------------------------------
# 11. MAIN PIPELINE
# ------------------------------------------------------------------
def main():
    print("=" * 70)
    print("BMM-EI No. 174 - Traffic Type Classification Pipeline")
    print("=" * 70)

    # ---- Step 1: Data ----
    df, cat_idx = build_dataset()
    feature_cols = df.columns[:-1]
    X = df[feature_cols].values
    y = df["Traffic_Type"].values
    n_classes = len(np.unique(y))
    print(f"\n[Data] X shape: {X.shape}, classes: {n_classes}, "
          f"categorical feature idx: {cat_idx}")

    # ---- Step 2: SMOTE-ENC balancing ----
    X_bal, y_bal = smote_enc_balance(X, y, cat_idx)
    print(f"[SMOTE-ENC] Balanced shape: {X_bal.shape}, "
          f"class counts: {np.bincount(y_bal)}")

    # ---- Step 3: Chi-Square feature selection ----
    X_sel, selected_idx, scaler, selector = chi_square_selection(X_bal, y_bal, k=25)
    selected_features = [feature_cols[i] for i in selected_idx]
    print(f"[Chi-Square] Selected {len(selected_features)} features: "
          f"{selected_features}")

    # ---- Step 4: Hyperparameter optimization (DCOA & BTOA) per model ----
    results = {}
    optimized_params = {}

    for model_name, factory, space in [
        ("MLR", make_mlr, MLR_SEARCH_SPACE),
        ("RFC", make_rfc, RFC_SEARCH_SPACE),
    ]:
        optimized_params[model_name] = {}
        for opt_name, OptClass in [("DCOA", DCOA), ("BTOA", BTOA)]:
            print(f"\n[Optimizing] {model_name} with {opt_name} ...")
            fitness_fn = lambda params, f=factory: cv_f1_fitness(f, params, X_sel, y_bal)
            optimizer = OptClass(space, fitness_fn, pop_size=6, max_iter=10, patience=3)
            best_params, best_f1, history = optimizer.optimize()
            optimized_params[model_name][opt_name] = best_params
            print(f"    Best params: {best_params}")
            print(f"    Best CV F1 (convergence): {best_f1:.4f} "
                  f"in {len(history)} iterations")

    # ---- Step 5: Full evaluation with best (DCOA-tuned) params ----
    print("\n" + "=" * 70)
    print("FINAL 5-FOLD CV EVALUATION (using DCOA-optimized hyperparameters)")
    print("=" * 70)

    final_preds = {}
    final_proba = {}
    for model_name, factory in [("MLR", make_mlr), ("RFC", make_rfc)]:
        params = optimized_params[model_name]["DCOA"]
        summary, oof_pred, oof_proba = full_cv_evaluate(
            factory, params, X_sel, y_bal, n_classes)
        results[model_name] = summary
        final_preds[model_name] = oof_pred
        final_proba[model_name] = oof_proba

        print(f"\n--- {model_name} ---")
        for k, v in summary.items():
            print(f"  {k}: {v}")

    # ---- Step 6: McNemar test (MLR vs RFC) ----
    stat, pval, table = mcnemar_test(y_bal, final_preds["MLR"], final_preds["RFC"])
    print("\n[McNemar Test] MLR vs RFC")
    print(f"  Contingency table: {table}")
    print(f"  Statistic: {stat:.4f}, p-value: {pval:.4f}")

    # ---- Step 7: Entropy-based uncertainty analysis ----
    print("\n[Uncertainty Analysis - Entropy]")
    for model_name in ["MLR", "RFC"]:
        ent = entropy_uncertainty(final_proba[model_name])
        print(f"  {model_name}: mean entropy = {ent.mean():.4f}, "
              f"max entropy = {ent.max():.4f}")

    # ---- Step 8: SHAP sensitivity analysis (RFC, tree-based -> fast) ----
    print("\n[SHAP Sensitivity Analysis] (Random Forest)")
    rfc_final = make_rfc(optimized_params["RFC"]["DCOA"])
    rfc_final.fit(X_sel, y_bal)
    sample_idx = np.random.choice(len(X_sel), size=min(200, len(X_sel)), replace=False)
    shap_importance = shap_analysis(
        rfc_final, X_sel, X_sel[sample_idx], selected_features, model_type="tree")
    print(shap_importance.head(10))

    print("\nPipeline complete.")
    return results, optimized_params


if __name__ == "__main__":
    main()
