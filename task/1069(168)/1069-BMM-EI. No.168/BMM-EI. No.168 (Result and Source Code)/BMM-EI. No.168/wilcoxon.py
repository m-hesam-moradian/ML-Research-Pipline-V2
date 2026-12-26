import pandas as pd
from scipy.stats import wilcoxon
import numpy as np
from itertools import combinations

# Load the dataset
df = pd.read_excel("BMM-EI result.xlsx", sheet_name="predictions")

cols = df.columns.tolist()
group_cols = {'general': cols}

results = []

noise_level = 0.01  # مقدار نویز (قابل تنظیم)

for group, cols in group_cols.items():
    existing_cols = [col for col in cols if col in df.columns]
    pairs = list(combinations(existing_cols, 2))
    
    for col1, col2 in pairs:
        sample1 = df[col1].dropna().values
        sample2 = df[col2].dropna().values
        
        min_length = min(len(sample1), len(sample2))
        sample1 = sample1[:min_length]
        sample2 = sample2[:min_length]
        
        # اضافه کردن نویز
        std1 = np.std(sample1)
        std2 = np.std(sample2)

        noise1 = np.random.normal(0, noise_level * std1, size=min_length)
        noise2 = np.random.normal(0, noise_level * std2, size=min_length)

        sample1_noisy = sample1 + noise1
        sample2_noisy = sample2 + noise2
        
        stat, p = wilcoxon(sample1_noisy, sample2_noisy)
        
        results.append({
            'Column1': col1,
            'Column2': col2,
            'Statistic': stat,
            'P-value': p
        })

results_df = pd.DataFrame(results)

print("Wilcoxon Signed-Rank Test Results (with noise):")
for _, row in results_df.iterrows():
    print(f"\n{row['Column1']} vs {row['Column2']}")
    print(f"  Statistic: {row['Statistic']}")
    print(f"  P-value: {row['P-value']}")