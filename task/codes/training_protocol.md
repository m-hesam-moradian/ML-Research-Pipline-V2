# EI-836 model run protocol

Use the current ANOVA workbook at `task/ANOVA_KFold_Data.xlsx`. Its `K3`, `K5`, and `K8` sheets share five shuffled inner-fold assignments from `Train_Data`. Each paired `Train` and `Test` sheet has the predictor columns selected from that fold's training rows. `Power` is the regression target.

- Archive the scripts used to prepare data, train models, export reports, and verify results under `task/codes/` for each new run.
- Start the model or hybrid when the user names it. Use all five pairs for each applicable k setting. Treat k = 3, 5, and 8 as separate comparisons when the user names a model without specifying a feature count.
- For each single model, fit a fresh estimator on each fold's training rows. Evaluate its paired held-out rows and report the arithmetic mean across all five scores for each metric. Retain the individual fold results.
- For each optimizer-based hybrid, evaluate every candidate across the same five folds. Use mean held-out RMSE for fitness unless the user specifies another objective. For every iteration, record the best-so-far candidate's mean fitness and its hyperparameters. Keep each k setting's convergence separate.
- Use the repository's `RegressionFunctionModelToExcel.py` for regression metrics and its prediction, hyperparameter, metric, and optimizer convergence report layout. Report fold metrics and means alongside the existing report blocks.
- When creating the final prediction report, use the current `Train_Data`, `Validation_Data`, and `Test_Data` sheet memberships from `Data.xlsx`. Lock model settings using the inner folds before final scoring and retain aligned `y_real` and `y_pred` values. Both outer evaluation sheets come from the earlier score-selected fold, so describe their results as exploratory.
