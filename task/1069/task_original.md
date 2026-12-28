# Original Task Definition (`BMM-EI No. 168`)

Source: `task/1069(168)/1069-BMM-EI. No.168/BMM-EI. No.168-Task Definition.docx`

- **Tag:** BMM-EI No. 168
- **Target:** QoS Class (`Classification`)
- **Samples / Inputs / Classes (brief):** `5,000` samples, `11` inputs, `1` output, `3` classes
- **Data Balancing:** SMOTE-ENC oversampling
- **Feature Selection:** VIF feature selection
- **Cross-Validation:** 5-Fold; report Recall and F1-score
- **Candidate Models (6):** MLR, LDA, ETC, LGBC, ADAC, GPC (rank by Recall)
- **Selected Models:** Rank 1 and Rank 2
- **Optimizers:** Makeup Artist Optimization Algorithm (MAOA) and Spotted Deer Optimization Algorithm (SDOA)
- **Convergence:** Based on Accuracy; log hyperparameters for all iterations and search space
- **Metrics:** Accuracy, Precision, Recall, F1-Score, Kappa, Class-Wise Error, MCC, AUC, Brier Score, Run Time
- **Post-Processing:** McNemar Test, SHAP sensitivity with dependence plots, Entropy-based uncertainty analysis
