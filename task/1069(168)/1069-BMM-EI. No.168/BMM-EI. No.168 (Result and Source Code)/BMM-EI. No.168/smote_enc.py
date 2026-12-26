import pandas as pd
from imblearn.over_sampling import SMOTE

# ==========================
# خواندن داده
# ==========================
df = pd.read_excel(
    'BMM-EI. No.168-Data.xlsx',
    sheet_name='encoder'
)

# ==========================
# جدا کردن X و y
# ==========================
target = "QoS Class"

X = df.drop(columns=[target])
y = df[target]


# ==========================
# SMOTE برای داده‌های عددی
# ==========================
smote = SMOTE(
    random_state=42
)

X_resampled, y_resampled = smote.fit_resample(X, y)


# ==========================
# دیتاست متعادل‌شده
# ==========================
df_balanced = pd.DataFrame(
    X_resampled,
    columns=X.columns
)

df_balanced[target] = y_resampled


# ==========================
# نمایش نتایج
# ==========================
print("\nBefore:")
print(y.value_counts())

print("\nAfter:")
print(y_resampled.value_counts())


# ذخیره
df_balanced.to_excel(
    "balanced_dataset.xlsx",
    index=False
)