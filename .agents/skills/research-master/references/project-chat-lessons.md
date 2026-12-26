# Evidence from project examples

Line numbers refer to Chat History.txt under each folder in task/input and outputs at revision 0e21d42. These examples document the situations in which a rule applies.

| Source | Owner's decision or concern | Acceptance evidence |
|---|---|---|
| 820, line 54 | Resume unfinished work, save five-fold runs to Excel and wait for review before analysis. | Inventory requested versus completed runs and hand over the populated workbook. |
| 1060, lines 147, 174 and 243 | Diagnose a missing benchmark result, include named methods and identify requested rows. | Each nominated method has a result or failure reason. Benchmark membership and formatting match the request. |
| 1060, lines 386–395, 515–553 | Split before preprocessing and honor the narrowed model list. | Check raw partition IDs and enumerate the active pairs before training. The finished workbook keeps diagnostic CV sheets alongside the selected baseline and hybrid sheets. |
| 1060, lines 573, 871–986 | Resume locally, compare hybrids with baselines, fix empty workbook blocks, supply a full rerun and explain target scaling. | Validate each block after saving. Derive performance comparisons and the writer's explanation from the recorded fits. |
| 1090, lines 132, 152 and 197 | Clean up the diagram, explain grouped folds, make the first split visible, tune on a smaller training pool, refit on full development and save incrementally. | Verify sample and full-population manifests, workbook sections, per-run saves and logs. The raw workbook has train/val/test sheets. The finished workbook has separate split, subsample and holdout sections. |
| 1090, lines 934 and 1038–1081; 1060, lines 1379 and 1469 | Match the supplied style, reproduce and extend exhibits, start revision tables with dataset statistics and provide plotting CSVs. | Compare the revision guide with the old paper and sample. Rebuild numerical plots and tables from their identified data files. |

## Source limits and decisions for the owner

- The 1060 and 921 and 1034 transcript copies are byte-identical. The conversation covers multiple datasets. The latter folder supplies distinct finished workbooks for 921 and 1034. Its duplicate chat provides no independent evidence of a separate owner decision.
- Screening and final evaluation need a scope decision. The 1090 chat reports benchmark scores on the same seed later called a locked holdout (lines 55–81 and 115). Decide whether future outcome-based screening uses development data only or receives a separate independent evaluation set. Record any historical exposure.
- The 1060 user asked for MAPE convergence after optimization, while the history was reported as validation RMSE (lines 1255 onward and 1465). Ask whether a new optimization run is wanted when the approved objective changes. Keep the existing curve labeled with its actual metric.
- The prompt's score band and the requirement to retain genuine baseline performance still need an owner decision about when score thresholds trigger review or a new regularization trial. Use observed scores for reporting.
