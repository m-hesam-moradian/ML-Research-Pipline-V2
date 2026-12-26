from statsmodels.stats.contingency_tables import mcnemar
import pandas as pd
import numpy as np
from itertools import combinations

# مسیر فایل
file_path = "RESULT.xlsx"

# خواندن فایل
df = pd.read_excel(file_path, sheet_name="predictions", header=0)

# حذف ردیف‌هایی که دارای مقدار خالی (NaN) هستند تا نتایج دقیق بماند
df = df.dropna()

# ستون واقعی (اولین ستون)
y_true = df.iloc[:, 0]

# ستون‌های پیش‌بینی مدل‌ها
preds = df.iloc[:, 1:]

results = []

# استفاده از combinations برای جلوگیری از مقایسه تکراری (مثلا A با B بررسی میشود، اما B با A دیگر بررسی نمیشود)
for col1, col2 in combinations(preds.columns, 2):

    # درست/غلط بودن پیش‌بینی هر مدل
    m1_correct = preds[col1] == y_true
    m2_correct = preds[col2] == y_true

    # محاسبه b و c
    b = np.sum(m1_correct & ~m2_correct)
    c = np.sum(~m1_correct & m2_correct)

    # جلوگیری از خطای تقسیم بر صفر: اگر b و c هر دو صفر باشند، مدل‌ها دقیقا یکسان عمل کرده‌اند
    if b + c == 0:
        results.append({
            "Model_1": col1,
            "Model_2": col2,
            "b": b,
            "c": c,
            "Statistic": 0.0,
            "p_value": 1.0  # اگر هیچ تفاوتی نباشد، p-value باید 1 باشد (عدم رد فرض صفر)
        })
        continue

    # جدول مک‌نمار (محاسبه a و d اختیاری است چون در فرمول تاثیری ندارند، اما برای اطلاع خوب است)
    # a = np.sum(m1_correct & m2_correct)
    # d = np.sum(~m1_correct & ~m2_correct)
    
    table = [[0, b],
             [c, 0]]

    # آزمون مک‌نمار
    # exact=False برای نمونه‌های بزرگ مناسب است. اگر داده‌هایتان کم است، آن را به True تغییر دهید.
    result = mcnemar(table, exact=False, correction=True)

    results.append({
        "Model_1": col1,
        "Model_2": col2,
        "b": b,
        "c": c,
        "Statistic": result.statistic,
        "p_value": result.pvalue
    })

# تبدیل به دیتافریم
results_df = pd.DataFrame(results)

# مرتب‌سازی بر اساس نام مدل‌ها برای خوانایی بهتر (اختیاری)
results_df = results_df.sort_values(by=["Model_1", "Model_2"]).reset_index(drop=True)

# نمایش نتیجه
print(results_df)

# ذخیره در فایل اکسل
results_df.to_excel("McNemar_Results.xlsx", index=False)

print("\nنتایج در فایل McNemar_Results.xlsx ذخیره شد.")