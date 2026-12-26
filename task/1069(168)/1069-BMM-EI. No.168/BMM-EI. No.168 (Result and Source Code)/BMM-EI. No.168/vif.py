import numpy as np
import pandas as pd
from statsmodels.stats.outliers_influence import variance_inflation_factor
import seaborn as sns
import matplotlib.pyplot as plt

# ====================== تنظیمات ======================
VIF_THRESHOLD = 5.0
TARGET = "QoS Class"

# ====================== بارگذاری داده ======================
df = pd.read_excel("BMM-EI. No.168-Data.xlsx",sheet_name='randomize')
df = df.dropna().reset_index(drop=True)

print("Shape of dataset:", df.shape)

X = df.drop(columns=[TARGET])
y = df[TARGET]

print(f"تعداد فیچرهای اولیه: {X.shape[1]}")

# ====================== لیست برای ذخیره گزارش‌های هر مرحله ======================
vif_reports = []   # ← اینجا تمام گزارش‌های VIF هر iteration ذخیره می‌شود

# ====================== تابع بهبود یافته ======================
def handle_multicollinearity(X, vif_threshold=VIF_THRESHOLD, verbose=True):
    """
    حذف iterative فیچر با بیشترین VIF + ذخیره گزارش هر مرحله
    """
    X = X.copy()
    dropped = []
    iteration = 0

    while True:
        iteration += 1
        
        # محاسبه VIF
        vif_data = pd.DataFrame()
        vif_data["Variable"] = X.columns
        vif_data["VIF"] = [variance_inflation_factor(X.values, i) 
                          for i in range(X.shape[1])]
        vif_data = vif_data.sort_values("VIF", ascending=False).reset_index(drop=True)
        
        # ذخیره گزارش این مرحله در لیست
        vif_reports.append({
            'iteration': iteration,
            'vif_dataframe': vif_data.copy(),           # دیتافریم کامل
            'num_features': X.shape[1],
            'max_vif': vif_data["VIF"].max()
        })
        
        if verbose:
            print(f"\n--- Iteration {iteration} | Features: {X.shape[1]} | Max VIF: {vif_data['VIF'].max():.2f} ---")
            print(vif_data.round(2))
        
        # شرط توقف
        if vif_data["VIF"].max() <= vif_threshold:
            print(f"\n✅ فرآیند تمام شد! {len(dropped)} فیچر حذف شد.")
            break
        
        # حذف فیچر با بیشترین VIF
        variable_to_drop = vif_data.iloc[0]["Variable"]
        vif_value = vif_data.iloc[0]["VIF"]
        
        dropped.append((variable_to_drop, vif_value))
        X = X.drop(columns=[variable_to_drop])
        
        print(f"حذف شد: {variable_to_drop:<45} (VIF = {vif_value:.2f})")

    return X, dropped, vif_data


# ====================== اجرای تابع ======================
X_clean, dropped_features, final_vif = handle_multicollinearity(X)

# ====================== نمایش خلاصه نهایی ======================
print("\n" + "="*80)
print("✅ فیچرهای نهایی:")
print(X_clean.columns.tolist())
print(f"تعداد فیچرهای نهایی: {X_clean.shape[1]}")

print("\nفیچرهای حذف شده:")
for var, vif_val in dropped_features:
    print(f"   • {var:<50} VIF = {vif_val:.2f}")

# ====================== دسترسی به گزارش‌های هر مرحله ======================
print(f"\nتعداد گزارش‌های ذخیره شده: {len(vif_reports)}")

# مثال نمایش گزارش مرحله خاص
for report in vif_reports:
    print(f"\nگزارش مرحله {report['iteration']} (تعداد فیچر: {report['num_features']})")
    print(report['vif_dataframe'].round(2))

# ====================== ذخیره تمام گزارش‌ها در یک فایل اکسل (اختیاری) ======================
with pd.ExcelWriter("VIF_Reports_All_Stages.xlsx") as writer:
    for report in vif_reports:
        sheet_name = f"Iteration_{report['iteration']}"
        report['vif_dataframe'].to_excel(writer, sheet_name=sheet_name, index=False)
    
    # شیت خلاصه
    summary = pd.DataFrame({
        'Iteration': [r['iteration'] for r in vif_reports],
        'Num_Features': [r['num_features'] for r in vif_reports],
        'Max_VIF': [r['max_vif'] for r in vif_reports]
    })
    summary.to_excel(writer, sheet_name='Summary', index=False)

print("\n✅ تمام گزارش‌ها در فایل 'VIF_Reports_All_Stages.xlsx' ذخیره شدند.")

# ====================== ماتریس همبستگی نهایی ======================
plt.figure(figsize=(14, 10))
sns.heatmap(X_clean.corr(), annot=True, cmap='coolwarm', center=0, fmt='.2f', linewidths=0.5)
plt.title('Correlation Matrix After Multicollinearity Removal')
plt.tight_layout()
plt.show()