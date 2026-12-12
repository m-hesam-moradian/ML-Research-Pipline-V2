# Corrections and reasons
- Replace the illustrative breast cancer loader with the supplied industrial workbook. The original label legend determines the failure class.
- Replace bounds-midpoint baselines with defaults. Compare all models using identical development folds. Retain full row-level predictions, probabilities, fold metrics, runtimes and fitted pipelines.
- Use failure F1 for selection in place of accuracy. The current two model families already reach its upper limit. Check label provenance before further comparison.
- Do not carry forward simplified search implementations, mismatched spreadsheet parameters, unreproducible tests or a preselected ensemble. No previous experiment scores enter this analysis.
- Separate future FAST sensitivity indices from ANOVA statistics. Report ROC from continuous scores. Neither final inference nor sensitivity results are claimed at this checkpoint.
