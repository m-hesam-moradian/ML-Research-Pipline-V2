"""Third hybrid model: ADAC + Perfumer Optimization Algorithm (POA) on 5 fixed folds.

Tunes 2 core hyperparameters (learning_rate to 4 decimals, n_estimators)
with 25 population members across 200 generations, starting from the default
AdaBoostClassifier configuration with a tight initial neighborhood.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import pickle
import random
import time
from pathlib import Path

for k in ("OMP_NUM_THREADS", "OPENBLAS_NUM_THREADS", "MKL_NUM_THREADS"):
    os.environ[k] = "1"

import joblib
import numpy as np
import pandas as pd
try:
    import psutil
except ImportError:
    psutil = None
import sklearn
from joblib import Parallel, delayed
from sklearn.ensemble import AdaBoostClassifier
from sklearn.metrics import (
    accuracy_score,
    confusion_matrix,
    f1_score,
    matthews_corrcoef,
    precision_score,
    recall_score,
    roc_auc_score,
)

ROOT = Path(__file__).resolve().parent
SPLITS = ROOT / "data" / "splits"
OUT = ROOT / "output"
TARGET = "Failure Status"
MODEL_NAME = "ADAC_POA"

PARAM_NAMES = ["learning_rate", "n_estimators"]
LB = np.array([0.10, 30.0], dtype=float)
UB = np.array([2.00, 150.0], dtype=float)
DEFAULT_VEC = np.array([1.00, 50.0], dtype=float)
POP_SIZE = 25
GENERATIONS = 200
SEED = 42
CKPT = OUT / f"{MODEL_NAME}_ckpt.pkl"


def decode(vec: np.ndarray) -> dict:
    v = np.clip(vec, LB, UB)
    return {
        "learning_rate": round(float(v[0]), 4),
        "n_estimators": int(round(v[1])),
    }


def load_folds():
    folds = []
    for i in range(1, 6):
        folder = SPLITS / f"fold_{i:02d}"
        pre = joblib.load(folder / "preprocessor.joblib")
        tr = pd.read_csv(folder / "train.csv", float_precision="round_trip")
        va = pd.read_csv(folder / "validation.csv", float_precision="round_trip")
        X_tr = np.asarray(pre.transform(tr.drop(columns=["row_id", TARGET])))
        X_va = np.asarray(pre.transform(va.drop(columns=["row_id", TARGET])))
        folds.append((X_tr, tr[TARGET].to_numpy(), X_va, va[TARGET].to_numpy()))
    return folds


def eval_candidate(params: dict, folds) -> float:
    f1s = []
    for i, (X_tr, y_tr, X_va, y_va) in enumerate(folds, 1):
        est = AdaBoostClassifier(**params, random_state=SEED + i)
        est.fit(X_tr, y_tr)
        pred = est.predict(X_va)
        f1s.append(f1_score(y_va, pred, pos_label=0))
    return float(np.mean(f1s))


def save_ckpt(rng, pop, fitness, gbest, gbest_fit, history, cache, total_elapsed, last_gen):
    CKPT.write_bytes(pickle.dumps({
        "rng": rng, "pop": pop, "fitness": fitness, "gbest": gbest,
        "gbest_fit": gbest_fit, "history": history, "cache": cache,
        "elapsed_prev": total_elapsed, "last_gen": last_gen,
    }))


def run_poa(folds, until_gen: int = GENERATIONS):
    OUT.mkdir(parents=True, exist_ok=True)
    dim = len(LB)
    t0 = time.perf_counter()

    if CKPT.exists():
        state = pickle.loads(CKPT.read_bytes())
        rng = state["rng"]
        pop = state["pop"]
        fitness = state["fitness"]
        gbest = state["gbest"]
        gbest_fit = state["gbest_fit"]
        history = state["history"]
        cache = state["cache"]
        elapsed_prev = state["elapsed_prev"]
        start_gen = state["last_gen"] + 1
        print(f"Resuming from gen {start_gen} (prev elapsed {elapsed_prev:.1f}s, best F1 = {gbest_fit:.6f})", flush=True)
    else:
        rng = np.random.default_rng(SEED + 202)
        pop = np.empty((POP_SIZE, dim), dtype=float)
        pop[0] = DEFAULT_VEC
        pop[1:] = np.clip(
            DEFAULT_VEC + rng.normal(0.0, [0.10, 8.0], size=(POP_SIZE - 1, dim)),
            LB,
            UB,
        )
        cache = {}
        elapsed_prev = 0.0
        start_gen = 1
        history = []

    with Parallel(n_jobs=-1, prefer="threads") as parallel:
        def eval_batch(candidates: np.ndarray) -> list[float]:
            decoded = [decode(c) for c in candidates]
            to_run_idx = []
            to_run_params = []
            results = [0.0] * len(decoded)
            for idx, p in enumerate(decoded):
                key = tuple(p[k] for k in PARAM_NAMES)
                if key in cache:
                    results[idx] = cache[key]
                else:
                    to_run_idx.append((idx, key))
                    to_run_params.append(p)
            if to_run_params:
                vals = parallel(delayed(eval_candidate)(p, folds) for p in to_run_params)
                for (idx, key), val in zip(to_run_idx, vals):
                    cache[key] = val
                    results[idx] = val
            return results

        if start_gen == 1:
            fitness = np.array(eval_batch(pop))
            best_idx = int(np.argmax(fitness))
            gbest = pop[best_idx].copy()
            gbest_fit = float(fitness[best_idx])
            history.append({
                "generation": 1,
                "best_val_f1": gbest_fit,
                "iter_val_f1": gbest_fit,
                "mean_val_f1": float(np.mean(fitness)),
                **decode(pop[best_idx]),
                "elapsed_s": elapsed_prev + (time.perf_counter() - t0),
            })
            print(f"Gen   1/{GENERATIONS} | best F1 = {gbest_fit:.6f} | cache = {len(cache)}", flush=True)
            start_gen = 2

        alpha = 0.8
        target_gen = min(until_gen, GENERATIONS)
        for gen in range(start_gen, target_gen + 1):
            exp_prob = alpha * (1.0 - gen / GENERATIONS)
            proposals = np.empty_like(pop)
            for i in range(POP_SIZE):
                if rng.random() < exp_prob:
                    j = int(rng.integers(0, POP_SIZE))
                    direction = pop[j] - pop[i]
                    step = rng.uniform(0.15, 0.45, dim)
                    cand = pop[i] + step * direction + rng.normal(0.0, 0.02, dim) * (UB - LB)
                else:
                    delta = (gbest - pop[i]) * rng.uniform(0.05, 0.25, dim)
                    cand = pop[i] + delta + rng.normal(0.0, 0.01, dim) * (UB - LB)
                proposals[i] = np.clip(cand, LB, UB)

            new_fits = np.array(eval_batch(proposals))
            improved = new_fits > fitness
            pop[improved] = proposals[improved]
            fitness[improved] = new_fits[improved]

            cur_best = int(np.argmax(fitness))
            if fitness[cur_best] > gbest_fit:
                gbest = pop[cur_best].copy()
                gbest_fit = float(fitness[cur_best])

            total_elapsed = elapsed_prev + (time.perf_counter() - t0)
            iter_best = int(np.argmax(new_fits))
            history.append({
                "generation": gen,
                "best_val_f1": gbest_fit,
                "iter_val_f1": float(new_fits[iter_best]),
                "mean_val_f1": float(np.mean(fitness)),
                **decode(proposals[iter_best]),
                "elapsed_s": total_elapsed,
            })
            if gen % 10 == 0 or gen == target_gen:
                save_ckpt(rng, pop, fitness, gbest, gbest_fit, history, cache, total_elapsed, gen)
                print(f"Gen {gen:3d}/{GENERATIONS} | best F1 = {gbest_fit:.6f} | cache = {len(cache)} | elapsed = {total_elapsed:.1f}s", flush=True)

        total_elapsed = elapsed_prev + (time.perf_counter() - t0)

    if until_gen < GENERATIONS:
        return None
    CKPT.unlink(missing_ok=True)
    return decode(gbest), gbest_fit, pd.DataFrame(history), total_elapsed, len(cache)


def export_best(best_params: dict, history_df: pd.DataFrame, opt_time: float, unique_evals: int):
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / "models").mkdir(exist_ok=True)
    records = []
    preds = []
    process = psutil.Process() if psutil else None

    for i in range(1, 6):
        folder = SPLITS / f"fold_{i:02d}"
        seed = SEED + i
        random.seed(seed)
        np.random.seed(seed)
        pre = joblib.load(folder / "preprocessor.joblib")
        frames = [pd.read_csv(folder / (k + ".csv"), float_precision="round_trip") for k in ("train", "validation")]
        start = time.perf_counter()
        cpu = time.process_time()
        X = [np.asarray(pre.transform(df.drop(columns=["row_id", TARGET]))) for df in frames]
        est = AdaBoostClassifier(**best_params, random_state=seed)
        t = time.perf_counter()
        est.fit(X[0], frames[0][TARGET])
        fit = time.perf_counter() - t
        for part, df, x in zip(("Train", "Validation"), frames, X):
            t = time.perf_counter()
            pred = est.predict(x)
            prob = est.predict_proba(x)[:, list(est.classes_).index(0)]
            inference = time.perf_counter() - t
            y = df[TARGET].to_numpy()
            tp, fn, fp, tn = confusion_matrix(y, pred, labels=[0, 1]).ravel()
            preds.append(pd.DataFrame(dict(
                model=MODEL_NAME, fold=i, part=part, row_id=df.row_id,
                observed=y, predicted=pred, p_failure=prob
            )))
            records.append(dict(
                model=MODEL_NAME, fold=i, part=part, n=len(y),
                accuracy=accuracy_score(y, pred),
                precision=precision_score(y, pred, pos_label=0),
                recall=recall_score(y, pred, pos_label=0),
                f1=f1_score(y, pred, pos_label=0),
                auc=roc_auc_score(y == 0, prob),
                mcc=matthews_corrcoef(y, pred),
                TP=tp, FN=fn, FP=fp, TN=tn, inference_s=inference
            ))
        seconds = time.perf_counter() - start
        cpu_s = time.process_time() - cpu
        records[-1].update(seed=seed, fit_s=fit, wall_s=seconds, cpu_s=cpu_s,
                           rss_after_fit_mb=(process.memory_info().rss / 1e6 if process else 0.0))
        joblib.dump((pre, est), OUT / "models" / f"{MODEL_NAME}_{i}.joblib", compress=3)

    pd.concat(preds).to_csv(OUT / f"{MODEL_NAME}_predictions.csv", index=False)
    r = pd.DataFrame(records)
    r.to_csv(OUT / f"{MODEL_NAME}_folds.csv", index=False)
    history_df.to_csv(OUT / f"{MODEL_NAME}_convergence.csv", index=False)
    (OUT / f"{MODEL_NAME}_config.json").write_text(json.dumps(dict(
        optimizer="POA",
        population=POP_SIZE,
        generations=GENERATIONS,
        unique_evaluations=unique_evals,
        optimization_wall_s=opt_time,
        best_params=best_params,
        settings=est.get_params(),
        sklearn=sklearn.__version__,
        classes=est.classes_.tolist(),
        event=0,
        seed_rule="NumPy global seed 42 + fold index (1-5)",
        threads=1,
        manifest_sha256=hashlib.sha256((SPLITS / "manifest.json").read_bytes()).hexdigest()
    ), indent=2))
    print("\nFinal 5-fold validation:", r[r.part == "Validation"][["fold", "accuracy", "f1", "auc", "mcc"]].to_string(index=False))
    print(f"Mean Val F1: {r[r.part == 'Validation'].f1.mean():.6f} ± {r[r.part == 'Validation'].f1.std():.6f}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--until-gen", type=int, default=GENERATIONS)
    args = parser.parse_args()
    folds = load_folds()
    result = run_poa(folds, until_gen=args.until_gen)
    if result is not None:
        best_params, best_f1, hist_df, opt_time, unique_evals = result
        export_best(best_params, hist_df, opt_time, unique_evals)
