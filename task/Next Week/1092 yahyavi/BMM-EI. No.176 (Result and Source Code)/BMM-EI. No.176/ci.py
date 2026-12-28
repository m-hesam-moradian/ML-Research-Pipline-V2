import numpy as np
import pandas as pd
from sklearn.metrics import (
    accuracy_score,
    balanced_accuracy_score,
    precision_score,
    recall_score,
    f1_score,
    matthews_corrcoef,
    cohen_kappa_score
)
import warnings
warnings.filterwarnings("ignore")


def build_ci_classification_reports(
        y_real,
        y_pred,
        model_name="Model",
        n_bootstrap=1000,
        ci=95):

    def get_core_metrics(y_true, y_pred):

        return {
            "Accuracy": accuracy_score(y_true, y_pred),
            "Balanced Accuracy": balanced_accuracy_score(y_true, y_pred),
            "Precision": precision_score(
                y_true,
                y_pred,
                average="weighted",
                zero_division=0
            ),
            "Recall": recall_score(
                y_true,
                y_pred,
                average="weighted",
                zero_division=0
            ),
            "F1": f1_score(
                y_true,
                y_pred,
                average="weighted"
            ),
            "MCC": matthews_corrcoef(y_true, y_pred),
            "Kappa": cohen_kappa_score(y_true, y_pred)
        }

    def get_metrics_with_ci(y_true, y_pred):

        base_metrics = get_core_metrics(y_true, y_pred)

        n = len(y_true)
        boot_results = {k: [] for k in base_metrics.keys()}

        for _ in range(n_bootstrap):

            idx = np.random.choice(n, n, replace=True)

            sample_true = y_true[idx]
            sample_pred = y_pred[idx]

            sample_metrics = get_core_metrics(sample_true, sample_pred)

            for k, v in sample_metrics.items():
                boot_results[k].append(v)

        lower = (100 - ci) / 2
        upper = 100 - lower

        results = {}

        for k in base_metrics.keys():

            low = np.percentile(boot_results[k], lower)
            high = np.percentile(boot_results[k], upper)

            results[k] = f"{base_metrics[k]:.4f} ({low:.4f}-{high:.4f})"

        return results

    # تقسیم Train/Test مشابه کد شما
    split = int(len(y_real) * 0.8)

    y_train = y_real[:split]
    y_test = y_real[split:]

    pred_train = y_pred[:split]
    pred_test = y_pred[split:]

    cols = [
        "Model",
        "Set",
        "Accuracy",
        "Balanced Accuracy",
        "Precision",
        "Recall",
        "F1",
        "MCC",
        "Kappa"
    ]

    df_report = pd.DataFrame([
        [model_name, "All", *get_metrics_with_ci(y_real, y_pred).values()],
        [model_name, "Train", *get_metrics_with_ci(y_train, pred_train).values()],
        [model_name, "Test", *get_metrics_with_ci(y_test, pred_test).values()]
    ], columns=cols)

    return df_report


# -------------------- Example --------------------

predictions = pd.read_excel(
    "s1 result.xlsx",
    sheet_name="predictions"
)

y_true = pd.read_excel(
    "s1 result.xlsx",
    sheet_name="BC_Dataset"
)["Security Level"].values

models = predictions.columns.tolist()

reports = []

for model in models:

    y_pred = predictions[model].values

    reports.append(
        build_ci_classification_reports(
            y_true,
            y_pred,
            model_name=model
        )
    )

final_report = pd.concat(reports, ignore_index=True)

print(final_report)

# در صورت نیاز ذخیره در اکسل
 