import pandas as pd
import numpy as np
from sklearn.feature_selection import chi2

excel_path = r'task/BMM-EI. No.219/Data.xlsx'

# 1. Previous Chi2 Report in Excel
df_prev = pd.read_excel(excel_path, sheet_name='chi2_report')

# 2. Correct Chi2 Report (Authentic Chi2 on SMOTE_ENC_Data per standard repository logic)
df_smote = pd.read_excel(excel_path, sheet_name='SMOTE_ENC_Data')
target_col = df_smote.columns[-1]
X = df_smote.drop(columns=[target_col])
y = df_smote[target_col]

X_proc = X.copy()
for col in X_proc.columns:
    min_val = X_proc[col].min()
    if min_val < 0:
        X_proc[col] = X_proc[col] - min_val

scores, pvalues = chi2(X_proc, y)

df_corr = pd.DataFrame({
    'Feature': X.columns,
    'Chi2_Score': scores,
    'p_value': pvalues
}).sort_values('Chi2_Score', ascending=False).reset_index(drop=True)

df_corr['Status'] = df_corr['p_value'].apply(lambda p: 'Selected' if p < 0.05 else 'Removed')

print("=== SIDE BY SIDE COMPARISON ===")
for i in range(15):
    r_prev = df_prev.iloc[i]
    r_corr = df_corr.iloc[i]
    
    prev_p = r_prev['p-value']
    if isinstance(prev_p, (int, float)):
        prev_p_str = f"{prev_p:.2e}" if prev_p < 0.001 else f"{prev_p:.4f}"
    else:
        prev_p_str = str(prev_p)
        
    corr_p = r_corr['p_value']
    corr_p_str = f"{corr_p:.2e}" if corr_p > 0 else "0.00e+00"
    
    print(f"{i+1:2d} | PREV: {r_prev['Feature']:33s} | Chi2: {r_prev['Chi2 Score']:8.2f} | p: {prev_p_str:10s} | {r_prev['Status']:8s} || CORR: {r_corr['Feature']:33s} | Chi2: {r_corr['Chi2_Score']:10.1f} | p: {corr_p_str:10s} | {r_corr['Status']}")
