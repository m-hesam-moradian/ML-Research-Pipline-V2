import pandas as pd
import numpy as np

from sklearn.model_selection import train_test_split
from sklearn.ensemble import ExtraTreesClassifier
from lightgbm import LGBMClassifier

# =====================================================
# Load Dataset
# =====================================================

file_path = "RESULT.xlsx"

df = pd.read_excel(
    file_path,
    sheet_name="LGBC_Dataset"
).head(1000)

X = df.iloc[:, :-1]
y = df.iloc[:, -1]

# =====================================================
# Train/Test Split
# =====================================================

X_train, X_test, y_train, y_test = train_test_split(
    X,
    y,
    test_size=0.30,
    random_state=42,
    stratify=y
)

print("X_train shape:", X_train.shape)
print("y_train shape:", y_train.shape)

print("Unique labels:", np.unique(y_train))
print("Number of classes:", len(np.unique(y_train)))

print("NaN in y_train:", pd.isna(y_train).sum())

classes = np.sort(y.unique())
M = len(classes)

# =====================================================
# Entropy Function (Paper Eq. 6 & 17)
# =====================================================

def entropy_table_from_probs(probs, y_true, classes):

    results = []

    for cls in classes:

        idx = (y_true == cls)

        if np.sum(idx) == 0:
            continue

        mean_membership = probs[idx].mean(axis=0)

        entropy = -np.sum(
            mean_membership *
            np.log2(mean_membership + 1e-12)
        )

        c_entropy = (
            np.log2(M) - entropy
        ) / np.log2(M)

        row = {"True_Class": cls}

        for i, c in enumerate(classes):
            row[f"Class_{c}"] = mean_membership[i]

        row["Entropy"] = entropy
        row["C_Entropy"] = c_entropy

        results.append(row)

    return pd.DataFrame(results)

# =====================================================
# Model 1 : Extra Trees (ETR)
# =====================================================

etr = ExtraTreesClassifier(
    n_estimators=300,
    random_state=42,
    n_jobs=-1
)

etr.fit(X_train, y_train)

etr_probs = etr.predict_proba(X_test)

etr_entropy_df = entropy_table_from_probs(
    etr_probs,
    y_test.values,
    classes
)

# =====================================================
# Model 2 : LightGBM (LGBC)
# =====================================================

lgbc = LGBMClassifier(
    n_estimators=300,
    learning_rate=0.05,
    max_depth=6,
    random_state=42
)

lgbc.fit(X_train, y_train)

lgbc_probs = lgbc.predict_proba(X_test)

lgbc_entropy_df = entropy_table_from_probs(
    lgbc_probs,
    y_test.values,
    classes
)

# =====================================================
# Summary Table
# =====================================================

summary_df = pd.DataFrame({
    "Model": ["ETR", "LGBC"],
    "Mean_Entropy": [
        etr_entropy_df["Entropy"].mean(),
        lgbc_entropy_df["Entropy"].mean()
    ],
    "Mean_C_Entropy": [
        etr_entropy_df["C_Entropy"].mean(),
        lgbc_entropy_df["C_Entropy"].mean()
    ]
}).round(4)

# =====================================================
# Display Results
# =====================================================

print("\n==============================")
print("Extra Trees (ETR)")
print("==============================")
print(etr_entropy_df.round(4))

print("\n==============================")
print("LightGBM (LGBC)")
print("==============================")
print(lgbc_entropy_df.round(4))

print("\n==============================")
print("Summary")
print("==============================")
print(summary_df)

# =====================================================
# Save Results to Excel
# =====================================================

output_file = "Entropy_Comparison_ETR_LGBC.xlsx"

with pd.ExcelWriter(output_file) as writer:

    etr_entropy_df.to_excel(
        writer,
        sheet_name="ETR",
        index=False
    )

    lgbc_entropy_df.to_excel(
        writer,
        sheet_name="LGBC",
        index=False
    )

    summary_df.to_excel(
        writer,
        sheet_name="Summary",
        index=False
    )

print(f"\nResults saved successfully: {output_file}")