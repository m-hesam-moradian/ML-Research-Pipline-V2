"""Independent checks on the fixed development folds. Only Python's standard library is used."""
import csv
import hashlib
import json
import math
import statistics
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent
BASE = ROOT / "data" / "splits"
OUT = ROOT / "output"
REPORT = OUT / "verification_report.txt"
TARGET = "Failure Status"


def rows(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))


def check(test, message):
    if not test:
        raise ValueError(message)


def recompute(records):
    counts = Counter()
    cases, controls = [], []
    for r in records:
        y, label, p = int(r["observed"]), int(r["predicted"]), float(r["p_failure"])
        check(y in (0, 1) and label in (0, 1) and 0 <= p <= 1, "Invalid labels or probabilities")
        check((label == 0) == (p >= .5), "Predicted label inconsistent with failure probability")
        counts[y, label] += 1
        (cases if y == 0 else controls).append(p)
    a, b, c, d = counts[0,0], counts[0,1], counts[1,0], counts[1,1]
    # Pairwise concordance with half credit for ties. Failure is class zero.
    auc = sum((i > j) + 0.5 * (i == j) for i in cases for j in controls) / (len(cases)*len(controls))
    return dict(n=len(records), TP=a, FN=b, FP=c, TN=d, accuracy=(a+d)/len(records),
                precision=a/(a+c), recall=a/(a+b), f1=2*a/(2*a+b+c), auc=auc,
                mcc=(a*d-b*c)/math.sqrt((a+b)*(a+c)*(c+d)*(b+d)) if (a+b)*(a+c)*(c+d)*(b+d) else 0.0)


def model_names():
    return [model+suffix for suffix in ("_Balanced","_WideLeaves","_Stumps", "_Compact", "_Shallow", "", "_NoStatus", "_NoPID", "_Neither", "_Balanced_NoStatus", "_Balanced_NoPID", "_Balanced_Neither") for model in ("HGBC","RFC")]


def verify():
    lines = ["Development comparison verification | Failure = 0",
             "Checks are limited to saved development folds and predictions. No holdout rows were read.",
             "All six metrics use independent formulas. ROC AUC uses pairwise score concordance.",
             "Tolerance for agreement with saved metrics is 1e-12 absolute.", ""]
    pool = rows(BASE / "train_pool.csv")
    source = {r["row_id"]: r for r in pool}
    check(len(pool) == len(source) == 800, "Development ID count")
    partitions = {}
    validation_ids = []
    for i in range(1, 6):
        sets = []
        for part, n in (("Train", 640), ("Validation", 160)):
            fold = rows(BASE / f"fold_{i:02d}" / f"{part.lower()}.csv")
            ids = [r["row_id"] for r in fold]
            check(len(fold) == len(set(ids)) == n and all(r == source[r["row_id"]] for r in fold),
                  f"Unexpected membership or altered data in fold {i} {part}")
            sets.append(set(ids))
            partitions[str(i), part] = [(r["row_id"], r[TARGET]) for r in fold]
            if part == "Validation":
                validation_ids.extend(ids)
        check(sets[0].isdisjoint(sets[1]) and set(source) == sets[0] | sets[1], f"Split mismatch {i}")
    check(Counter(validation_ids) == Counter(source.keys()), "Validation coverage")
    lines.append("PASS   Each development row appears in validation once and training four times.")
    digest = hashlib.sha256((BASE / "manifest.json").read_bytes()).hexdigest()
    for model in model_names():
        config = json.loads((OUT / f"{model}_config.json").read_text())
        check(config['event'] == 0 and config['classes'] == [0, 1] and config['manifest_sha256'] == digest,
              f"Configuration mismatch for {model}")
        predictions = rows(OUT / f"{model}_predictions.csv")
        scores = rows(OUT / f"{model}_folds.csv")
        check(len(predictions) == 4000 and all(r['model'] == model for r in predictions + scores),
              f"Model assignment or sample count mismatch for {model}")
        estimates = {(r["fold"], r["part"]): r for r in scores}
        check(len(estimates) == len(scores) == 10 and estimates.keys() == partitions.keys(),
              f"Incomplete or duplicated summary for {model}")
        lines.append(f"\n{model}   fold / subset / N / TP FN FP TN / accuracy precision recall F1 AUC MCC")
        f1s = []
        for (k, part), expected in partitions.items():
            actual = [r for r in predictions if r["fold"] == k and r["part"] == part]
            check([(r["row_id"],r["observed"]) for r in actual] == expected,
                  f"Misaligned IDs or labels for {model} {k} {part}")
            scores_here = recompute(actual)
            for metric, value in scores_here.items():
                check(math.isclose(value, float(estimates[k, part][metric]), abs_tol=1e-12, rel_tol=0),
                      f"Unexpected {model} {k} {part} {metric}")
            lines.append(f"{k}   {part:<10} " + "  ".join(f"{v:.6f}" if type(v) is float else str(v)
                                                         for v in scores_here.values()))
            if part == 'Validation':
                f1s.append(scores_here['f1'])
        lines.append(f"PASS   {model} validation F1 mean {statistics.mean(f1s):.6f}, sample SD {statistics.stdev(f1s):.6f}")
    matches = sum((float(r["Fuzzy_PID_Output"]) >= .70 and r["Maintenance_Status"] != "Failure")
                  == (int(r[TARGET]) == 0) for r in pool)
    lines += ["", "Exploratory rule check on data/splits/train_pool.csv only",
              "Predict code 0 exactly when Fuzzy_PID_Output >= 0.70 and Maintenance_Status differs from Failure.",
              f"Matches {matches}/{len(pool)} development rows. This check was formulated after viewing development data.",
              "MAJOR   Verify how the target was generated and when the two inputs were recorded.",
              "Perfect separation could reflect reconstruction of a labeling rule. It does not prove leakage or field performance.",
              "The audit verifies recorded metrics only. The project has not received final scientific clearance."]
    return "\n".join(lines)+"\n"


if __name__ == "__main__":
    try:
        report = verify()
    except Exception as error:
        REPORT.write_text(f"FAILED   {error}\n", encoding="utf-8")
        raise
    REPORT.write_text(report, encoding="utf-8")
    print(report)
