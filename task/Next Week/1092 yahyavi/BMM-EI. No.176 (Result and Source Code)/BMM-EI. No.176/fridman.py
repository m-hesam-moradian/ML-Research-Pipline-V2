import pandas as pd
import numpy as np
from scipy.stats import friedmanchisquare
from itertools import combinations

# ==========================
# Read Excel
# ==========================
file_name = "s1 result.xlsx"
sheet_name = "predictions"

df = pd.read_excel(file_name, sheet_name=sheet_name)
print("\n===== Information =====")

for name, values in df.items():
    print(f"{name}")
    print("Length:", len(values))
    print("Type:", values.dtype)
    print("NaN:", np.isnan(values).sum())
    print("Unique:", len(np.unique(values)))
    print(values[:10])
    print("-------------------")
print("Data Shape:", df.shape)
print("Columns:")
print(df.columns.tolist())

# ==========================
# Check number of columns
# ==========================
if df.shape[1] < 2:
    raise ValueError("The Excel file must contain at least two columns.")

structured_data = []

# فقط تا ستون ماقبل آخر جلو می‌رود
for i in range(0, df.shape[1] - 1, 2):

    name = str(df.columns[i]).strip()

    y_real = df.iloc[:, i].dropna().to_numpy()

    y_predict = df.iloc[:, i + 1].dropna().to_numpy()

    # برابر کردن طول داده‌ها
    n = min(len(y_real), len(y_predict))

    if n == 0:
        print(f"Skipping {name}: empty column")
        continue

    structured_data.append({
        "name": name,
        "y_real": y_real[:n],
        "y_predict": y_predict[:n]
    })

# ==========================
# Check models
# ==========================
if len(structured_data) < 3:
    raise ValueError("At least three models are required for the Friedman test.")

# ==========================
# Prediction dictionary
# ==========================
predictions = {}

for item in structured_data:
    predictions[item["name"]] = item["y_predict"]

# برابر کردن طول همه مدل‌ها
min_len = min(len(v) for v in predictions.values())

for key in predictions:
    predictions[key] = predictions[key][:min_len]

print("\nModels Found:")
print(list(predictions.keys()))

print("Number of samples:", min_len)

# ==========================
# Friedman Test
# ==========================
results = []

for model1, model2, model3 in combinations(predictions.keys(), 3):

    try:
        stat, p = friedmanchisquare(
            predictions[model1],
            predictions[model2],
            predictions[model3]
        )

        results.append({
            "Comparison": f"{model1} vs {model2} vs {model3}",
            "Statistic": stat,
            "P-Value": p
        })

    except Exception as e:
        print(f"Error in {model1}, {model2}, {model3}")
        print(e)

# ==========================
# Results
# ==========================
df_results = pd.DataFrame(results)

print("\n========================")
print("Friedman Results")
print("========================")

print(df_results)

# ==========================
# Significant Results
# ==========================
alpha = 0.05

if not df_results.empty:

    print("\nSignificant comparisons:")

    significant = df_results[df_results["P-Value"] < alpha]

    if significant.empty:
        print("No significant differences.")
    else:
        print(significant)

# ==========================
# Save Results
# ==========================
output_file = "friedman_results.xlsx"

df_results.to_excel(output_file, index=False)

print(f"\nResults saved in: {output_file}")

# Copy to clipboard
df_results.to_clipboard(index=False)

print("Copied to clipboard successfully.")