"""Step 04 — Authentic Hybrid Metaheuristic Optimization (MAOA & SDOA) for Project 1069.

Runs N=25 population x T=200 generations on the 5 fixed Stratified folds (10% tuning pool),
with strictly fold-local VIF (<=5) and fold-local StandardScaler for MLR only.
Test_Locked (24,435 rows) is NEVER opened or touched.

Usage:
  python optimize_1069.py --run MLR_MAOA
  python optimize_1069.py --run MLR_SDOA
  python optimize_1069.py --run ADAC_MAOA
  python optimize_1069.py --run ADAC_SDOA
"""
from __future__ import annotations

import argparse
import json
import os
import pickle
import time
import warnings
from pathlib import Path

for _k in ("OMP_NUM_THREADS", "OPENBLAS_NUM_THREADS", "MKL_NUM_THREADS"):
    os.environ[_k] = "1"

import numpy as np
import pandas as pd
from joblib import Parallel, delayed
from sklearn.ensemble import AdaBoostClassifier
from sklearn.exceptions import ConvergenceWarning
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import accuracy_score, f1_score, matthews_corrcoef, precision_score, recall_score
from sklearn.preprocessing import LabelEncoder, StandardScaler
from sklearn.tree import DecisionTreeClassifier

warnings.filterwarnings("ignore", category=ConvergenceWarning)
warnings.filterwarnings("ignore", category=UserWarning)

ROOT = Path(__file__).resolve().parent
FOLDS_DIR = ROOT / "data" / "splits" / "folds"
OUT_DIR = ROOT / "output"
LOG_DIR = ROOT / "logs"
DATA_XLSX = ROOT / "Data.xlsx"
TARGET_COL = "Qos Status"
EXCLUDED_COLS = ["FlowID", "SrcAddr", "DstAddr", "Protocol"]

POP_SIZE = 25
GENERATIONS = 200
SEED = 42
CKPT_EVERY = 10

MODEL_SPECS = {
    "MLR": {
        "param_names": ["C", "tol", "max_iter"],
        "lb": np.array([0.01, 1e-5, 100.0], dtype=float),
        "ub": np.array([100.0, 1e-2, 1000.0], dtype=float),
        "default": np.array([1.0, 1e-4, 100.0], dtype=float),
        "init_sigma": np.array([0.8, 5e-5, 60.0], dtype=float),
        "is_int": [False, False, True],
        "decimals": [4, 6, 0],
    },
    "ADAC": {
        "param_names": ["n_estimators", "learning_rate", "estimator__max_depth"],
        "lb": np.array([10.0, 0.01, 1.0], dtype=float),
        "ub": np.array([300.0, 2.0, 10.0], dtype=float),
        "default": np.array([50.0, 1.0, 1.0], dtype=float),
        "init_sigma": np.array([15.0, 0.15, 1.0], dtype=float),
        "is_int": [True, False, True],
        "decimals": [0, 4, 0],
    },
}


def decode(vec: np.ndarray, spec: dict) -> dict:
    v = np.clip(vec, spec["lb"], spec["ub"])
    out = {}
    for i, name in enumerate(spec["param_names"]):
        if spec["is_int"][i]:
            out[name] = int(round(v[i]))
        else:
            out[name] = round(float(v[i]), spec["decimals"][i])
    return out


def param_key(p: dict, spec: dict) -> tuple:
    return tuple(p[k] for k in spec["param_names"])


def load_kept_features_per_fold() -> dict[int, list[str]]:
    import openpyxl
    wb = openpyxl.load_workbook(DATA_XLSX, read_only=True)
    ws = wb["Fold_Preprocessing_Log"]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    header = rows[0]
    fold_i = header.index("Fold")
    kept_i = header.index("Kept Feature List")
    mapping = {}
    for r in rows[1:]:
        fnum = int(str(r[fold_i]).replace("Fold", "").strip())
        mapping[fnum] = [x.strip() for x in str(r[kept_i]).split(",")]
    return mapping


def load_folds(model_name: str):
    kept_map = load_kept_features_per_fold()
    folds = []
    le = None
    for i in range(1, 6):
        fdir = FOLDS_DIR / f"fold_{i:02d}"
        tr = pd.read_csv(fdir / "train.csv")
        va = pd.read_csv(fdir / "validation.csv")
        if le is None:
            le = LabelEncoder()
            le.fit(pd.concat([tr[TARGET_COL], va[TARGET_COL]]).astype(str))
        cols = kept_map[i]
        X_tr = tr[cols].to_numpy(dtype=float)
        X_va = va[cols].to_numpy(dtype=float)
        if model_name == "MLR":
            sc = StandardScaler()
            X_tr = sc.fit_transform(X_tr)
            X_va = sc.transform(X_va)
        y_tr = le.transform(tr[TARGET_COL].astype(str))
        y_va = le.transform(va[TARGET_COL].astype(str))
        folds.append((X_tr, y_tr, X_va, y_va, va["FlowID"].to_numpy()))
    return folds, list(le.classes_)


def build_estimator(model_name: str, params: dict, seed: int):
    if model_name == "MLR":
        return LogisticRegression(
            C=params["C"],
            tol=params["tol"],
            max_iter=params["max_iter"],
            random_state=seed,
        )
    elif model_name == "ADAC":
        base = DecisionTreeClassifier(max_depth=params["estimator__max_depth"], random_state=seed)
        return AdaBoostClassifier(
            estimator=base,
            n_estimators=params["n_estimators"],
            learning_rate=params["learning_rate"],
            random_state=seed,
        )
    raise ValueError(f"Unknown model: {model_name}")


def eval_params_cv(model_name: str, params: dict, folds) -> tuple[float, float]:
    """Return (mean_val_acc, mean_val_macro_f1) across 5 fixed folds."""
    accs, f1s = [], []
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", ConvergenceWarning)
        warnings.simplefilter("ignore", UserWarning)
        for i, (X_tr, y_tr, X_va, y_va, _) in enumerate(folds, 1):
            est = build_estimator(model_name, params, SEED + i)
            est.fit(X_tr, y_tr)
            pred = est.predict(X_va)
            accs.append(accuracy_score(y_va, pred))
            f1s.append(f1_score(y_va, pred, average="macro", zero_division=0))
    return float(np.mean(accs)), float(np.mean(f1s))


def eval_batch(model_name: str, spec: dict, vecs: list[np.ndarray], folds, cache: dict) -> tuple[np.ndarray, np.ndarray, int]:
    decoded_list = [decode(v, spec) for v in vecs]
    keys = [param_key(p, spec) for p in decoded_list]
    to_eval = {}
    hits = 0
    for k, p in zip(keys, decoded_list):
        if k in cache:
            hits += 1
        elif k not in to_eval:
            to_eval[k] = p
    if to_eval:
        items = list(to_eval.items())
        res = Parallel(n_jobs=-1, prefer="threads")(
            delayed(eval_params_cv)(model_name, p, folds) for _, p in items
        )
        for (k, _), val in zip(items, res):
            cache[k] = val
    accs = np.array([cache[k][0] for k in keys], dtype=float)
    f1s = np.array([cache[k][1] for k in keys], dtype=float)
    return accs, f1s, hits


def save_ckpt(path: Path, state: dict) -> None:
    tmp = path.with_suffix(".tmp")
    tmp.write_bytes(pickle.dumps(state))
    tmp.replace(path)


def log_line(log_path: Path, msg: str) -> None:
    print(msg, flush=True)
    with log_path.open("a", encoding="utf-8") as f:
        f.write(msg + "\n")


def run_optimizer(model_name: str, opt_name: str) -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    run_id = f"{model_name}_{opt_name}"
    ckpt_path = OUT_DIR / f"{run_id}_ckpt.pkl"
    log_path = LOG_DIR / f"{run_id}.log"
    hist_csv = OUT_DIR / f"{run_id}_history.csv"
    sum_json = OUT_DIR / f"{run_id}_summary.json"
    oof_csv = OUT_DIR / f"{run_id}_oof.csv"

    spec = MODEL_SPECS[model_name]
    lb, ub = spec["lb"], spec["ub"]
    dim = len(lb)
    folds, classes = load_folds(model_name)

    t0 = time.perf_counter()
    if ckpt_path.exists():
        st = pickle.loads(ckpt_path.read_bytes())
        rng = st["rng"]
        pop = st["pop"]
        fit_acc = st["fit_acc"]
        fit_f1 = st["fit_f1"]
        gbest = st["gbest"]
        gbest_acc = st["gbest_acc"]
        gbest_f1 = st["gbest_f1"]
        history = st["history"]
        cache = st["cache"]
        elapsed_prev = st["elapsed_prev"]
        start_gen = st["last_gen"] + 1
        # SDOA extra state
        s_vec = st.get("s_vec")
        e_vec = st.get("e_vec")
        pher = st.get("pher")
        theta_div = st.get("theta_div")
        log_line(log_path, f"[{run_id}] Resuming from Gen {start_gen} (prev={elapsed_prev:.1f}s, gbest_acc={gbest_acc:.6f})")
    else:
        log_path.write_text("", encoding="utf-8")
        seed_offset = {"MLR_MAOA": 101, "MLR_SDOA": 202, "ADAC_MAOA": 303, "ADAC_SDOA": 404}[run_id]
        rng = np.random.default_rng(SEED + seed_offset)
        pop = np.empty((POP_SIZE, dim), dtype=float)
        pop[0] = spec["default"].copy()
        pop[1:] = np.clip(
            spec["default"] + rng.normal(0.0, spec["init_sigma"], size=(POP_SIZE - 1, dim)),
            lb, ub
        )
        cache = {}
        elapsed_prev = 0.0
        fit_acc, fit_f1, hits = eval_batch(model_name, spec, list(pop), folds, cache)
        best_i = int(np.argmax(fit_acc))
        gbest = pop[best_i].copy()
        gbest_acc = float(fit_acc[best_i])
        gbest_f1 = float(fit_f1[best_i])
        best_p = decode(gbest, spec)
        history = [{
            "generation": 1,
            "best_val_acc": gbest_acc,
            "iter_val_acc": gbest_acc,
            "mean_val_acc": float(np.mean(fit_acc)),
            "best_val_f1": gbest_f1,
            "iter_val_f1": float(fit_f1[best_i]),
            "mean_val_f1": float(np.mean(fit_f1)),
            **best_p,
            "unique_evals": len(cache),
            "cache_hits": hits,
            "elapsed_s": round(time.perf_counter() - t0, 3),
        }]
        s_vec = rng.random(POP_SIZE)
        e_vec = rng.random(POP_SIZE) + 1.0
        pher = 0.5
        init_div = float(np.mean(np.linalg.norm(pop - np.mean(pop, axis=0), axis=1)))
        theta_div = 0.1 * init_div
        start_gen = 2
        log_line(log_path, f"[{run_id}] Gen 001/{GENERATIONS} | best_acc={gbest_acc:.6f} | iter_acc={gbest_acc:.6f} | mean_acc={np.mean(fit_acc):.6f} | params={best_p} | unique={len(cache)} | t={history[-1]['elapsed_s']:.1f}s")

    for gen in range(start_gen, GENERATIONS + 1):
        gen_accs = []
        gen_f1s = []
        gen_vecs = []
        total_hits = 0

        if opt_name == "MAOA":
            # Hamadneh, Batiha, Gharib, Montazeri, Dehghani et al. (2025), IJIES Vol.18 No.3
            # Phase 1 (Exploration: initial makeup application)
            cand_p1 = np.empty_like(pop)
            for i in range(POP_SIZE):
                better = np.where(fit_acc > fit_acc[i])[0]
                M_i = pop[rng.choice(better)] if len(better) > 0 else gbest
                r = rng.random(dim)
                I = rng.integers(1, 3, size=dim)
                cand_p1[i] = np.clip(pop[i] + r * (M_i - I * pop[i]), lb, ub)
            acc1, f11, h1 = eval_batch(model_name, spec, list(cand_p1), folds, cache)
            total_hits += h1
            gen_accs.extend(acc1.tolist())
            gen_f1s.extend(f11.tolist())
            gen_vecs.extend(list(cand_p1))
            for i in range(POP_SIZE):
                if acc1[i] > fit_acc[i]:
                    pop[i] = cand_p1[i]
                    fit_acc[i] = acc1[i]
                    fit_f1[i] = f11[i]

            # Phase 2 (Exploitation: fine-detail local refinement)
            cand_p2 = np.empty_like(pop)
            for i in range(POP_SIZE):
                r = rng.random(dim)
                cand_p2[i] = np.clip(pop[i] + (1.0 - 2.0 * r) * (ub - lb) / gen, lb, ub)
            acc2, f12, h2 = eval_batch(model_name, spec, list(cand_p2), folds, cache)
            total_hits += h2
            gen_accs.extend(acc2.tolist())
            gen_f1s.extend(f12.tolist())
            gen_vecs.extend(list(cand_p2))
            for i in range(POP_SIZE):
                if acc2[i] > fit_acc[i]:
                    pop[i] = cand_p2[i]
                    fit_acc[i] = acc2[i]
                    fit_f1[i] = f12[i]

        elif opt_name == "SDOA":
            # Spotted Deer Optimization Algorithm (adapted from repo optimization/SDOA.py, maximize Accuracy)
            mu, lam, rho = 0.1, 0.5, 0.9
            D_pop = float(np.mean(np.linalg.norm(pop - np.mean(pop, axis=0), axis=1)))
            pher = rho * pher + (1.0 - rho) * float(np.mean(np.exp(-(1.0 - fit_acc) / (1.0 - gbest_acc + 1e-10))))
            cand = np.empty_like(pop)
            f_min, f_max = float(np.min(fit_acc)), float(np.max(fit_acc))
            for i in range(POP_SIZE):
                rank_score = (fit_acc[i] - f_min) / (f_max - f_min + 1e-10)
                s_vec[i] = (1.0 - mu) * s_vec[i] + mu * rank_score
                win_flag = 1 if rng.random() < s_vec[i] else 0
                e_vec[i] -= 0.1 * (1 - win_flag) + 0.05 * rng.random()
                if e_vec[i] < 0:
                    e_vec[i] = 0.5
                if s_vec[i] > 0.5:
                    new_pos = pop[i] + lam * s_vec[i] * (gbest - pop[i])
                else:
                    new_pos = pop[i] + (1.0 - s_vec[i]) * (ub - lb) * (rng.random(dim) - 0.5) * 0.5
                if gen < GENERATIONS / 2.0:
                    new_pos += (rng.random(dim) - 0.5) * (ub - lb) * (1.0 - gen / GENERATIONS) * 0.35
                else:
                    new_pos += (1.0 - gen / GENERATIONS) * (gbest - new_pos)
                eps = 0.05 * (1.0 - gen / GENERATIONS) * (ub - lb) * np.sin(2.0 * np.pi * rng.random(dim))
                cand[i] = np.clip(new_pos + eps, lb, ub)
            acc_c, f1_c, h_c = eval_batch(model_name, spec, list(cand), folds, cache)
            total_hits += h_c
            gen_accs.extend(acc_c.tolist())
            gen_f1s.extend(f1_c.tolist())
            gen_vecs.extend(list(cand))
            for i in range(POP_SIZE):
                if acc_c[i] > fit_acc[i]:
                    pop[i] = cand[i]
                    fit_acc[i] = acc_c[i]
                    fit_f1[i] = f1_c[i]
            if D_pop < theta_div:
                n_reset = POP_SIZE // 2
                worst_idx = np.argsort(fit_acc)[:n_reset]
                reset_vecs = lb + rng.random((n_reset, dim)) * (ub - lb)
                ra, rf, hr = eval_batch(model_name, spec, list(reset_vecs), folds, cache)
                total_hits += hr
                for k_i, idx in enumerate(worst_idx):
                    pop[idx] = reset_vecs[k_i]
                    fit_acc[idx] = ra[k_i]
                    fit_f1[idx] = rf[k_i]

        # Update global best
        best_now = int(np.argmax(fit_acc))
        if fit_acc[best_now] > gbest_acc:
            gbest_acc = float(fit_acc[best_now])
            gbest_f1 = float(fit_f1[best_now])
            gbest = pop[best_now].copy()

        # Generation's OWN best evaluated candidate (honest non-frozen curve)
        iter_best_i = int(np.argmax(gen_accs))
        iter_best_acc = float(gen_accs[iter_best_i])
        iter_best_f1 = float(gen_f1s[iter_best_i])
        iter_best_p = decode(gen_vecs[iter_best_i], spec)
        total_elapsed = elapsed_prev + (time.perf_counter() - t0)

        history.append({
            "generation": gen,
            "best_val_acc": gbest_acc,
            "iter_val_acc": iter_best_acc,
            "mean_val_acc": float(np.mean(fit_acc)),
            "best_val_f1": gbest_f1,
            "iter_val_f1": iter_best_f1,
            "mean_val_f1": float(np.mean(fit_f1)),
            **iter_best_p,
            "unique_evals": len(cache),
            "cache_hits": total_hits,
            "elapsed_s": round(total_elapsed, 3),
        })

        if gen % 10 == 0 or gen == GENERATIONS or gen == 2:
            log_line(log_path, f"[{run_id}] Gen {gen:03d}/{GENERATIONS} | best_acc={gbest_acc:.6f} | iter_acc={iter_best_acc:.6f} | mean_acc={np.mean(fit_acc):.6f} | params={iter_best_p} | unique={len(cache)} | t={total_elapsed:.1f}s")

        if gen % CKPT_EVERY == 0 or gen == GENERATIONS:
            save_ckpt(ckpt_path, {
                "rng": rng, "pop": pop, "fit_acc": fit_acc, "fit_f1": fit_f1,
                "gbest": gbest, "gbest_acc": gbest_acc, "gbest_f1": gbest_f1,
                "history": history, "cache": cache, "elapsed_prev": total_elapsed,
                "last_gen": gen, "s_vec": s_vec, "e_vec": e_vec, "pher": pher, "theta_div": theta_div,
            })

    # Compute final detailed 5-fold Train/Val metrics & OOF predictions for gbest
    best_params = decode(gbest, spec)
    fold_metrics = []
    oof_rows = []
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", ConvergenceWarning)
        warnings.simplefilter("ignore", UserWarning)
        for i, (X_tr, y_tr, X_va, y_va, flow_ids) in enumerate(folds, 1):
            est = build_estimator(model_name, best_params, SEED + i)
            t_f = time.perf_counter()
            est.fit(X_tr, y_tr)
            fit_s = time.perf_counter() - t_f
            tr_p = est.predict(X_tr)
            va_p = est.predict(X_va)
            va_proba = est.predict_proba(X_va) if hasattr(est, "predict_proba") else None
            fold_metrics.append({
                "fold": f"Fold {i}",
                "train_acc": float(accuracy_score(y_tr, tr_p)),
                "val_acc": float(accuracy_score(y_va, va_p)),
                "train_prec": float(precision_score(y_tr, tr_p, average="macro", zero_division=0)),
                "val_prec": float(precision_score(y_va, va_p, average="macro", zero_division=0)),
                "train_rec": float(recall_score(y_tr, tr_p, average="macro", zero_division=0)),
                "val_rec": float(recall_score(y_va, va_p, average="macro", zero_division=0)),
                "train_f1": float(f1_score(y_tr, tr_p, average="macro", zero_division=0)),
                "val_f1": float(f1_score(y_va, va_p, average="macro", zero_division=0)),
                "val_mcc": float(matthews_corrcoef(y_va, va_p)),
                "fit_time_s": fit_s,
            })
            for idx_r in range(len(y_va)):
                row_d = {"Fold": i, "FlowID": int(flow_ids[idx_r]), "y_true": int(y_va[idx_r]), "y_pred": int(va_p[idx_r])}
                if va_proba is not None:
                    for c_i, c_lbl in enumerate(classes):
                        row_d[f"prob_{c_i}"] = float(va_proba[idx_r, c_i])
                oof_rows.append(row_d)

    hist_df = pd.DataFrame(history)
    hist_df.to_csv(hist_csv, index=False)
    pd.DataFrame(oof_rows).to_csv(oof_csv, index=False)

    summary = {
        "run_id": run_id,
        "model": model_name,
        "optimizer": opt_name,
        "pop_size": POP_SIZE,
        "generations": GENERATIONS,
        "seed": SEED,
        "best_params": best_params,
        "best_cv_acc": float(gbest_acc),
        "best_cv_f1": float(gbest_f1),
        "unique_best_acc_count": int(hist_df["best_val_acc"].nunique()),
        "unique_iter_acc_count": int(hist_df["iter_val_acc"].nunique()),
        "unique_evals": int(len(cache)),
        "total_elapsed_s": float(history[-1]["elapsed_s"]),
        "classes": classes,
        "fold_metrics": fold_metrics,
    }
    sum_json.write_text(json.dumps(summary, indent=2), encoding="utf-8")
    if ckpt_path.exists():
        ckpt_path.unlink()
    log_line(log_path, f"[{run_id}] COMPLETED | best_acc={gbest_acc:.6f} | best_f1={gbest_f1:.6f} | best_params={best_params} | elapsed={summary['total_elapsed_s']:.1f}s")


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--run", required=True, choices=["MLR_MAOA", "MLR_SDOA", "ADAC_MAOA", "ADAC_SDOA", "ALL"])
    args = parser.parse_args()
    runs = ["MLR_MAOA", "MLR_SDOA", "ADAC_MAOA", "ADAC_SDOA"] if args.run == "ALL" else [args.run]
    for r in runs:
        m, o = r.split("_")
        run_optimizer(m, o)


if __name__ == "__main__":
    main()
