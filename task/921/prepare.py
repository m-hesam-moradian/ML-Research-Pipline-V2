"""Reproduce and audit the fixed raw split before fitting fold-specific encoders.

Run from any directory with python prepare.py. No classifier is trained here.
"""
from pathlib import Path
import hashlib
import json
import os
import platform
from tempfile import TemporaryDirectory

import joblib
import numpy as np
import openpyxl
import pandas as pd
import sklearn
from sklearn.compose import ColumnTransformer
from sklearn.model_selection import StratifiedKFold, train_test_split
from sklearn.preprocessing import OneHotEncoder

ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "data" / "source.xlsx"
SPLITS = ROOT / "data" / "splits"
FEATURES = ["Temperature", "Pressure", "Vibration", "Network_Latency",
            "Edge_Processing_Time", "Maintenance_Status", "Fuzzy_PID_Output"]
CATEGORY = "Maintenance_Status"
NUMERIC = [f for f in FEATURES if f != CATEGORY]
TARGET = "Failure Status"
SEED = 42


def make_preprocessor():
    """Fit one-hot levels on one training partition. Pass numeric values unchanged."""
    return ColumnTransformer([
        ("numeric", "passthrough", NUMERIC),
        ("status", OneHotEncoder(handle_unknown="ignore", sparse_output=False), [CATEGORY])
    ], remainder="drop", verbose_feature_names_out=False)


def check(condition, message):
    if not condition:
        raise ValueError(message)


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def write_json(path, data):
    path.write_text(json.dumps(data, indent=2, sort_keys=True) + "\n", encoding="utf-8")


def counts(frame):
    return {str(c): int(n) for c, n in frame[TARGET].value_counts().sort_index().items()}


def read_csv(path):
    return pd.read_csv(path, float_precision="round_trip")


def run(staging):
    source_hash = digest(SOURCE)
    # A:H contains observations. Columns K:L are a separate target legend.
    raw = pd.read_excel(SOURCE, sheet_name="Data", usecols="A:H", engine="openpyxl")
    check(raw.columns.tolist() == FEATURES + [TARGET], "Source schema changed")
    check(len(raw) == 1000 and counts(raw) == {"0": 546, "1": 454}, "Unexpected source counts")
    check(not raw.isna().any().any(), "Missing entries require protocol review")
    check(not raw.duplicated(FEATURES).any(), "Repeated feature profiles require review")
    check(np.isfinite(raw[NUMERIC].to_numpy()).all(), "Non-finite source values")
    raw.insert(0, "row_id", np.arange(1, len(raw) + 1))
    root = staging / "data" / "splits"
    root.mkdir(parents=True)
    manifest = {
        "source": "data/source.xlsx", "source_sha256": source_hash, "worksheet": "Data",
        "range": "A1:H1001", "row_id": "Original one-based record index. Excel row = row_id + 1.",
        "id_role": "Metadata only", "features": FEATURES, "target": TARGET,
        "target_codes": "Preserved verbatim. Source legend in Data!K8:L10.",
        "source_dtypes": raw.dtypes.astype(str).to_dict(),
        "csv": "UTF-8, comma. Use pandas.read_csv(float_precision='round_trip').",
        "outer": {"method":"train_test_split", "test_size":0.2, "shuffle":True,
                  "stratify":TARGET, "random_state":SEED},
        "inner": {"method":"StratifiedKFold", "n_splits":5, "shuffle":True,
                  "random_state":SEED, "pool_order":"train_pool.csv"},
        "versions": {"python":platform.python_version(), "pandas":pd.__version__,
                     "scikit-learn":sklearn.__version__, "joblib":joblib.__version__,
                     "numpy":np.__version__, "openpyxl":openpyxl.__version__},
        "partitions":{}
    }

    def save_raw(rel, frame):
        path = root / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        frame.to_csv(path, index=False)
        restored = read_csv(path)
        pd.testing.assert_frame_equal(restored, frame.reset_index(drop=True), check_exact=True)
        expected = raw.iloc[restored.row_id.to_numpy() - 1].reset_index(drop=True)
        pd.testing.assert_frame_equal(restored, expected, check_exact=True)
        check(restored.row_id.is_unique and set(restored[TARGET]) == {0, 1}, rel)
        manifest["partitions"][rel] = {"rows":len(restored), "counts":counts(restored),
                                       "sha256":digest(path), "ids":"row_id column"}
        return restored

    pool, test = train_test_split(raw, test_size=0.2, random_state=SEED,
                                  stratify=raw[TARGET], shuffle=True)
    pool = save_raw("train_pool.csv", pool)
    test = save_raw("holdout_test.csv", test)
    development, reserved = set(pool.row_id), set(test.row_id)
    check(not (development & reserved) and development | reserved == set(raw.row_id),
          "Outer partition integrity")
    splitter = StratifiedKFold(n_splits=5, shuffle=True, random_state=SEED)
    seen = []
    folds = []
    for i, (t, v) in enumerate(splitter.split(pool[FEATURES], pool[TARGET]), 1):
        folder = f"fold_{i:02d}"
        fit = save_raw(folder + "/train.csv", pool.iloc[t])
        val = save_raw(folder + "/validation.csv", pool.iloc[v])
        a, b = set(fit.row_id), set(val.row_id)
        check(a | b == development and not (a & b) and not ((a | b) & reserved), folder)
        check((len(a),len(b)) == (640,160), "Unexpected fold sizes")
        seen.extend(val.row_id)
        folds.append({"fold":i, "train_rows": len(a), "validation_rows":len(b),
                      "train_counts":counts(fit), "validation_counts":counts(val),
                      "train_validation_overlap":len(a & b), "holdout_overlap":len((a | b) & reserved)})
    check(sorted(seen) == sorted(development), "Validation coverage mismatch")
    write_json(root / "manifest.json", manifest)
    write_json(staging / "split_audit.json", {
        "status":"PASS", "source_rows":len(raw), "source_counts":counts(raw),
        "missing_values":int(raw.isna().sum().sum()), "duplicate_feature_vectors":int(raw.duplicated(FEATURES).sum()),
        "assumptions":"Independent observations and all seven variables available before prediction confirmed by user. No group or time columns supplied.",
        "pool_rows":len(pool), "pool_counts":counts(pool), "holdout_rows":len(test),
        "holdout_counts":counts(test), "outer_overlap":len(development & reserved), "folds":folds,
        "each_development_row_validated_once":True, "all_raw_partitions_round_trip_exact":True,
        "split_manifest_sha256":digest(root / "manifest.json")})

    # Split integrity has passed. Only fold training CSVs enter learned transforms.
    records = []
    for i in range(1, 6):
        folder = root / f"fold_{i:02d}"
        frame = read_csv(folder / "train.csv")
        X = frame[FEATURES]
        encoder = make_preprocessor().fit(X)
        names = encoder.get_feature_names_out().tolist()
        check(list(encoder.feature_names_in_) == FEATURES and TARGET not in names and "row_id" not in names,
              "Metadata or target entered a transform")
        check(set(frame.row_id) <= development, "Outside fit scope")
        levels = encoder.named_transformers_["status"].categories_[0].tolist()
        check(levels == sorted(frame[CATEGORY].unique()), "Unexpected category map")
        expected = np.column_stack([X[NUMERIC].to_numpy()] + [(X[CATEGORY]==c).to_numpy() for c in levels])
        transformed = encoder.transform(X)
        np.testing.assert_array_equal(transformed, expected)
        check(np.isfinite(transformed).all(), "Non-finite transformed inputs")
        processed = pd.DataFrame(transformed, columns=names)
        processed.insert(0, "row_id", frame.row_id)
        processed[TARGET] = frame[TARGET]
        processed.to_csv(folder / "train_processed.csv", index=False)
        pd.testing.assert_frame_equal(processed, read_csv(folder / "train_processed.csv"), check_exact=True)
        joblib.dump(encoder, folder / "preprocessor.joblib", compress=3)
        reloaded = joblib.load(folder / "preprocessor.joblib")
        np.testing.assert_array_equal(reloaded.transform(X), expected)
        records.append({"fold":i, "fit_rows":len(X), "processed_rows":len(processed),
                        "fit_id_reference":f"data/splits/fold_{i:02d}/train.csv#row_id",
                        "class_counts_before":counts(frame), "class_counts_after":counts(processed),
                        "category_levels":levels, "transformed_features":names,
                        "synthetic_rows":0, "dropped_rows":0, "dropped_inputs":[],
                        "file_sha256":{n:digest(folder / n) for n in ("preprocessor.joblib","train_processed.csv","train.csv")}})
    check(digest(SOURCE)==source_hash,"Source changed during preparation")
    for rel, meta in manifest["partitions"].items():
        check(digest(root/rel) == meta["sha256"], "Raw partition changed")
    write_json(staging / "preprocessing_audit.json", {
        "status":"PASS", "recipe":"prepare.make_preprocessor", "numeric_passthrough":NUMERIC,
        "one_hot":CATEGORY, "unknown_levels":"ignore (all zeros)", "fit_scope":"Each fold training subset only",
        "validation_fit_rows":0, "holdout_fit_rows":0, "row_lineage":"row_id preserved, all original observations",
        "checks":["Serialized encoder matches independent indicator calculation","No target or row_id in X",
                  "Finite outputs","No change to source or raw partitions","Identical output row order and labels"],
        "folds":records, "split_manifest_sha256":digest(root / "manifest.json")})


if __name__ == "__main__":
    with TemporaryDirectory(dir=ROOT) as tmp:
        staging = Path(tmp)
        run(staging)
        files = [f for f in staging.rglob("*") if f.is_file()]
        for f in files:
            dest = ROOT / f.relative_to(staging)
            if dest.exists():
                check(digest(dest)==digest(f), f"Existing artifact differs: {dest}. Use a fresh project directory.")
        for f in files:
            dest = ROOT / f.relative_to(staging)
            if not dest.exists():
                dest.parent.mkdir(parents=True, exist_ok=True)
                os.replace(f, dest)
    print("Split and preprocessing audits passed. See split_audit.json and preprocessing_audit.json.")
