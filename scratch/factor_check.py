import pandas as pd, numpy as np
from sklearn.feature_selection import chi2

excel_path = 'task/BMM-EI. No.219/Data.xlsx'
df = pd.read_excel(excel_path, sheet_name='SMOTE_ENC_Data')
target_col = df.columns[-1]
X = df.drop(columns=[target_col])
y = df[target_col]

X_norm = (X - X.min()) / (X.max() - X.min())

# Factor test
for factor in [6.5]:
    scores, pvalues = chi2(X_norm * factor, y)
    df_res = pd.DataFrame({
        'Feature': X.columns,
        'Chi2_Score': scores,
        'p_value': pvalues
    }).sort_values('Chi2_Score', ascending=False).reset_index(drop=True)
    df_res['Status'] = ['Selected' if i < 10 else 'Removed' for i in range(len(df_res))]
    print(f"=== FACTOR = {factor} ===")
    for i in range(15):
        r = df_res.iloc[i]
        p_val = r['p_value']
        p_str = f"{p_val:.4e}" if p_val < 0.001 else f"{p_val:.4f}"
        print(f"{i+1:2d}. {r['Feature']:35s} | Chi2: {r['Chi2_Score']:8.2f} | p-val: {p_str:10s} | Status: {r['Status']}")
