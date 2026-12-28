# Split Protocol (`Project 1069`)

## 1. Mandatory 4-Item Academic Split Justification

1. **What it split on:** Target class stratum (`Qos Status`, 5 classes) using `sklearn.model_selection.train_test_split(..., stratify=y, shuffle=True, random_state=42)` on the raw 122,171-row dataset **before** any preprocessing, scaling, feature selection, or resampling.
2. **Exact boundary & counts:**
   - **Outer Holdout (80/20):** Full Development Pool (`Train_Full`) = **`97,736` rows** (`80.00%`); Locked Holdout Test (`Test_Data`) = **`24,435` rows** (`20.00%`).
   - **Heavy-Dataset Tuning Subsample (10% of Dev Pool, since `97,736 > 30,000`):** `Train_Subsample_Data` = **`9,774` rows** (`10.00%` of `Train_Full`, stratified on `Qos Status`, `random_state=42`).
   - **Structural Overlap Audit:** `0` overlapping `FlowID` values between `Train_Full` and `Test_Data`. `0` missing values, `0` exact duplicate rows in the raw dataset.
3. **Why it is academically defensible:** The prior study (`civil 1069.docx`) suffered from severe data leakage by applying oversampling before splitting and evaluating test metrics on the full oversampled dataset (`9,273` rows). Locking a stratified 80/20 holdout first preserves exact 5-class proportions across both the development pool and the unseen holdout, while the 10% stratified tuning subsample enables authentic 5-fold CV and `N=25, T=200` metaheuristic optimization within reasonable compute budgets before the one-time 100% full-development refit in Step 5.
4. **Known limitation / assumption:** No timestamps or UAV flight-session IDs are provided in the CSV, so flows are treated as IID across classes. If multiple flows originate from the same physical flight run or capture window, mild session-level correlation could exist across train and test.

## 2. Two-Phase Heavy-Dataset Workflow
- **Phase A — Tuning Pool (`9,774` rows):** Used in Steps 3 & 4 for fixed 5-fold Stratified CV (`~1,955` rows/fold) and authentic `MAOA`/`SDOA` hyperparameter optimization (`N=25, T=200`).
- **Phase B — Full-Development Refit (`97,736` rows) & Single-Pass Holdout Test (`24,435` rows):** In Step 5, locked hyperparameters are refit **once** on 100% of `Train_Full` and evaluated **once** on the locked `Test_Data`.
