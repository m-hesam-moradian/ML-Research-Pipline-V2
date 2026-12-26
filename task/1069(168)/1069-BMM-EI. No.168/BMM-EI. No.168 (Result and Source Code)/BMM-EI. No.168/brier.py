import pandas as pd
import numpy as np

# =========================
# خواندن فایل اکسل
# =========================
df = pd.read_excel(
    "BMM-EI result.xlsx",
    sheet_name="predictions",
    header=None
)

# سطر اول = اسم ستون‌ها
model_names = df.iloc[0].tolist()

# داده‌ها
data = df.iloc[1:].reset_index(drop=True)

# تنظیم نام ستون‌ها
data.columns = model_names

# تبدیل به عدد
data = data.astype(float)

# =========================
# نمایش اطلاعات فایل
# =========================
print("\nستون‌های موجود:")
print(data.columns.tolist())

print("\nابعاد دیتا:")
print(data.shape)

# =========================
# ستون واقعی (True Values)
# =========================
# فرض: ستون اول مقدار واقعی است
true_values = data.iloc[:, 0]

# =========================
# تابع Brier Score
# =========================
def calc_brier(pred, true):
    return np.mean((pred - true) ** 2)

# =========================
# محاسبه Brier Score
# =========================
brier_scores = {}

for model in model_names:

    # ستون واقعی را رد کن
    if model == model_names[0]:
        continue

    pred_values = data[model]

    score = calc_brier(pred_values, true_values)

    brier_scores[model] = score

# =========================
# بدترین مدل
# =========================
worst_brier = max(brier_scores.values())

# =========================
# Brier Skill Score
# =========================
bss_scores = {}

for model, brier in brier_scores.items():

    if worst_brier == 0:
        bss_scores[model] = 1.0
    else:
        bss_scores[model] = 1 - (brier / worst_brier)

# =========================
# بهترین مدل
# =========================
best_model = min(brier_scores, key=brier_scores.get)

best_brier = brier_scores[best_model]

best_bss = bss_scores[best_model]

# =========================
# ساخت جدول نهایی
# =========================
table_data = {
    "Metric": [
        "Brier Score",
        "Brier Skill Score"
    ]
}

for model in brier_scores.keys():

    table_data[model] = [
        f"{brier_scores[model]:.4f}",
        f"{bss_scores[model]:.4f}"
    ]

result_df = pd.DataFrame(table_data)

# =========================
# چاپ نتایج
# =========================
print("\n" + "═" * 80)

print("      نتایج Brier Score و Brier Skill Score")

print("═" * 80)

print(result_df.to_string(index=False))

print("═" * 80)

print(f"\nبهترین مدل: {best_model}")

print(f"Brier Score = {best_brier:.4f}")

print(f"Brier Skill Score = {best_bss:.4f}")

# =========================
# ذخیره اکسل
# =========================
output_file = "Complete_Brier_Comparison_Table.xlsx"

result_df.to_excel(output_file, index=False)

print(f"\nفایل اکسل ذخیره شد:")
print(output_file)