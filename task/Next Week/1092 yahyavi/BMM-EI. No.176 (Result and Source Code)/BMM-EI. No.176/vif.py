import numpy as np
import pandas as pd
from statsmodels.stats.outliers_influence import variance_inflation_factor
import seaborn as sns
import matplotlib.pyplot as plt

# ====================== تنظیمات ======================
VIF_THRESHOLD = 5.0
TARGET = "Security Level"

# ====================== بارگذاری داده ======================
df = pd.read_excel('BMM-EI. No.176-Data.xlsx',sheet_name='encoder_df')
df = df.dropna().reset_index(drop=True)

print("Shape of dataset:", df.shape)

X = df.drop(columns=[TARGET])
y = df[TARGET]

print(f"تعداد فیچرهای اولیه: {X.shape[1]}")

# ====================== ذخیره گزارش‌های VIF ======================
vif_reports = []

# ====================== تابع حذف هم‌خطی ======================
def handle_multicollinearity(X, vif_threshold=5.0, verbose=True):
    """
    حذف تکراری (Iterative) ویژگی‌هایی که VIF بالایی دارند.
    """

    X = X.copy()
    dropped = []
    iteration = 0

    while True:
        iteration += 1

        # محاسبه VIF
        vif_data = pd.DataFrame({
            "Variable": X.columns,
            "VIF": [
                variance_inflation_factor(X.values, i)
                for i in range(X.shape[1])
            ]
        }).sort_values("VIF", ascending=False).reset_index(drop=True)

        # ذخیره گزارش این مرحله
        vif_reports.append(vif_data.copy())

        if verbose:
            print("\n" + "=" * 70)
            print(f"Iteration {iteration}")
            print(f"Number of Features: {X.shape[1]}")
            print(vif_data.round(2))

        # شرط توقف
        if vif_data["VIF"].max() <= vif_threshold:
            print("\n✅ فرآیند حذف هم‌خطی پایان یافت.")
            break

        # حذف فیچر با بیشترین VIF
        variable_to_drop = vif_data.loc[0, "Variable"]
        vif_value = vif_data.loc[0, "VIF"]

        dropped.append((variable_to_drop, vif_value))

        print(f"❌ حذف: {variable_to_drop} (VIF = {vif_value:.2f})")

        X = X.drop(columns=[variable_to_drop])

    return X, dropped, vif_data

# ====================== اجرای حذف هم‌خطی ======================
X_selected, dropped_features, final_vif = handle_multicollinearity(
    X,
    vif_threshold=VIF_THRESHOLD
)

# ====================== ساخت دیتاست نهایی ======================
# فقط ستون‌های انتخاب‌شده + ستون هدف
final_dataset = df[X_selected.columns.tolist() + [TARGET]]

# ====================== نمایش نتایج ======================
print("\n" + "=" * 70)
print("✅ ویژگی‌های نهایی:")

for col in X_selected.columns:
    print(col)

print("\nتعداد ویژگی‌های نهایی:", len(X_selected.columns))

print("\nویژگی‌های حذف‌شده:")
for var, vif in dropped_features:
    print(f"{var:<50} VIF = {vif:.2f}")

print("\nابعاد دیتاست نهایی:", final_dataset.shape)

print("\nگزارش نهایی VIF:")
print(final_vif.round(2))

# ====================== ذخیره دیتاست نهایی ======================
output_file = "Final_Selected_Features.xlsx"
final_dataset.to_excel(output_file, index=False)

print(f"\n✅ دیتاست نهایی در فایل '{output_file}' ذخیره شد.")

# ====================== اگر برای ادامه مدل‌سازی لازم باشد ======================
X = final_dataset.drop(columns=[TARGET])
y = final_dataset[TARGET]

print("\nShape of X:", X.shape)
print("Shape of y:", y.shape)

# ====================== تعداد گزارش‌های VIF ======================
print(f"\nتعداد گزارش‌های ذخیره‌شده VIF: {len(vif_reports)}")