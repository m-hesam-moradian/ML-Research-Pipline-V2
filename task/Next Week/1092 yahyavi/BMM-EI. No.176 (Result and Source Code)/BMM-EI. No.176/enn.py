import pandas as pd
from imblearn.under_sampling import RandomUnderSampler

# Load data
df = pd.read_excel('s1.xlsx', sheet_name='vif_df')

# Separate features and target
X = df.drop(columns=['Security Level'])
y = df['Security Level']

print("Original class distribution:")
print(y.value_counts())

# Random Under Sampling
rus = RandomUnderSampler(
    sampling_strategy={
        0: 2800,
        1: 2800,
        2: 2800,
        3: 2800
    },
    random_state=42
)

X_resampled, y_resampled = rus.fit_resample(X, y)

# Combine into DataFrame
df_rus = pd.concat(
    [
        pd.DataFrame(X_resampled, columns=X.columns),
        pd.Series(y_resampled, name='Security Level')
    ],
    axis=1
)

print("\nAfter RandomUnderSampler:")
print(y_resampled.value_counts())

print("\nOriginal shape:", df.shape)
print("Resampled shape:", df_rus.shape)