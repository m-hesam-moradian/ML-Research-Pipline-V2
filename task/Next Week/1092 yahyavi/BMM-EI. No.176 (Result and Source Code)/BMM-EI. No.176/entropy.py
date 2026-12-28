import pandas as pd
import numpy as np

from sklearn.model_selection import train_test_split
from sklearn.ensemble import BaggingClassifier
from catboost import CatBoostClassifier

# =====================================================
# Load Dataset
# =====================================================

file_path = "s2 result.xlsx"

df = pd.read_excel(
    file_path,
    sheet_name="BC_Dataset"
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
# Model 1 : CatBoost Default
# =====================================================

cat_default = CatBoostClassifier(
    random_state=42,
    verbose=0
)

cat_default.fit(X_train, y_train)

cat_default_probs = cat_default.predict_proba(X_test)

cat_default_entropy_df = entropy_table_from_probs(
    cat_default_probs,
    y_test.values,
    classes
)

# =====================================================
# Model 2 : CatBoost Tuned
# =====================================================

cat_tuned = CatBoostClassifier(
    iterations=789,
    learning_rate=0.3062,
    depth=8,
    l2_leaf_reg=4.9895,
    border_count=84,
    random_strength=1.8825,
    bagging_temperature=2.3396,
    random_state=42,
    verbose=0
)

cat_tuned.fit(X_train, y_train)

cat_tuned_probs = cat_tuned.predict_proba(X_test)

cat_tuned_entropy_df = entropy_table_from_probs(
    cat_tuned_probs,
    y_test.values,
    classes
)

# =====================================================
# Model 3 : Bagging Default
# =====================================================

bc_default = BaggingClassifier(
    random_state=42
)

bc_default.fit(X_train, y_train)

bc_default_probs = bc_default.predict_proba(X_test)

bc_default_entropy_df = entropy_table_from_probs(
    bc_default_probs,
    y_test.values,
    classes
)

# =====================================================
# Model 4 : Bagging Tuned
# =====================================================

bc_tuned = BaggingClassifier(
    n_estimators=225,
    max_samples=0.6721,
    max_features=0.7353,
    bootstrap=True,
    bootstrap_features=True,
    random_state=42
)

bc_tuned.fit(X_train, y_train)

bc_tuned_probs = bc_tuned.predict_proba(X_test)

bc_tuned_entropy_df = entropy_table_from_probs(
    bc_tuned_probs,
    y_test.values,
    classes
)

# =====================================================
# Summary Table
# =====================================================

summary_df = pd.DataFrame({
    "Model": [
        "CATC_Default",
        "CATC_Tuned",
        "BC_Default",
        "BC_Tuned"
    ],
    "Mean_Entropy": [
        cat_default_entropy_df["Entropy"].mean(),
        cat_tuned_entropy_df["Entropy"].mean(),
        bc_default_entropy_df["Entropy"].mean(),
        bc_tuned_entropy_df["Entropy"].mean()
    ],
    "Mean_C_Entropy": [
        cat_default_entropy_df["C_Entropy"].mean(),
        cat_tuned_entropy_df["C_Entropy"].mean(),
        bc_default_entropy_df["C_Entropy"].mean(),
        bc_tuned_entropy_df["C_Entropy"].mean()
    ]
}).round(4)

# =====================================================
# Display Results
# =====================================================

print("\n==============================")
print("CatBoost Default")
print("==============================")
print(cat_default_entropy_df.round(4))

print("\n==============================")
print("CatBoost Tuned")
print("==============================")
print(cat_tuned_entropy_df.round(4))

print("\n==============================")
print("Bagging Default")
print("==============================")
print(bc_default_entropy_df.round(4))

print("\n==============================")
print("Bagging Tuned")
print("==============================")
print(bc_tuned_entropy_df.round(4))

print("\n==============================")
print("Summary")
print("==============================")
print(summary_df)

# =====================================================
# Save Results
# =====================================================

output_file = "Entropy_Comparison_CATC_BC.xlsx"

with pd.ExcelWriter(output_file) as writer:

    cat_default_entropy_df.to_excel(
        writer,
        sheet_name="CATC_Default",
        index=False
    )

    cat_tuned_entropy_df.to_excel(
        writer,
        sheet_name="CATC_Tuned",
        index=False
    )

    bc_default_entropy_df.to_excel(
        writer,
        sheet_name="BC_Default",
        index=False
    )

    bc_tuned_entropy_df.to_excel(
        writer,
        sheet_name="BC_Tuned",
        index=False
    )

    summary_df.to_excel(
        writer,
        sheet_name="Summary",
        index=False
    )

print(f"\nResults saved successfully: {output_file}")