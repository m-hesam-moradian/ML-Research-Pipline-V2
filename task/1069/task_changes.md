# Task Changes Log (`Original Brief` → `Revised Leakage-Free Protocol`)

| Item | Original Brief (`BMM-EI No. 168`) | Revised Protocol (`Project 1069`) | Reason |
|---|---|---|---|
| Dataset | 5,000 samples, 11 inputs, 3 classes | UAVIDS-2025 CSV: 122,171 rows, 18 numeric predictors, 5 classes | Prior manuscript flagged for unvalidated synthetic dataset (`Prob- Civil 1069.docx`); real CSV supplied |
| Excluded features | None specified | `FlowID`, `SrcAddr`, `DstAddr`, `Protocol` | Prevent ID memorization, IP/topology leakage (~29–31% class-exclusive IPs), and zero-variance column |
| Data splitting | Undefined holdout; oversampled before CV (`9,273` rows) | Stratified 80/20 holdout locked FIRST (`97,736` dev / `24,435` test) + 10% tuning subsample (`9,774` rows) | Eliminates severe data leakage; respects `N > 30,000` rule |
| Oversampling | SMOTE-ENC on full dataset before CV | Fold-local only; note numeric-only inputs make SMOTE-ENC incompatible | Fixes `Prob- Civil 1069.docx` leakage & algorithm mismatch |
| Feature selection | Global VIF before CV | Fold-local VIF / collinearity check inside each training fold | Prevents validation leakage |
| Candidate models | MLR, LDA, ETC, LGBC, ADAC, GPC | `MLR`, `ADAC` selected (original-first eligible); `ETC` (`Train F1=1.0`), `LGBC` (missing package), `GPC` (`O(N³)` infeasible) excluded | Enforces `0.70–0.98` screening & `Train < 1.0` rules |
| Hyperparameter validity | Invalid floats reported (`subsample=1.04`, `n_estimators=156.2`, etc.) | Strict bounded types & constraints inside valid library ranges | Ensures reproducible, executable models |
