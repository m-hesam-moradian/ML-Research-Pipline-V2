# Penmanshiel power estimation

## Completed methods

The dataset contains 177,609 observations from 14 turbines. The target is normalized power (`power_pu`). The numeric modeling sheet contains `wind_speed`, `wind_speed_std`, and `ambient_temp` alongside the target. Raw power, operating regime, rotor responses, duplicate scaled inputs, and identifiers are excluded from the models. The task estimates power from weather measured in the same interval.

The outer split keeps all turbine records at each timestamp together. It reserves the latest 17,766 rows for testing and the preceding 17,751 rows for validation. The first 142,092 rows form the original training pool. The two outer evaluation sets are used for scoring after model settings are fixed.

We sampled approximately 10% of the training pool using stratified random sampling of timestamp clusters without replacement. The strata combined calendar month with the across-turbine mean wind speed at each timestamp, using bands below 4, 4 to below 8, 8 to below 12, and 12 or above. We allocated timestamp quotas proportionally using largest-remainder rounding and drew clusters with seed 42. Every turbine record at a sampled timestamp was included. This selected 1,558 of 15,581 training timestamps and 14,317 of 142,092 rows (10.08%).

We compared means, standard deviations, quantiles, empirical distribution distances, and month and turbine shares. The target was used for this audit. Its mean shifted by 0.012 training-pool standard deviations and its Kolmogorov–Smirnov distance was 0.0114. The largest differences in month and turbine shares were 0.27 and 0.08 percentage points, respectively. One June timestamp in the highest wind-speed band received a quota of zero. See the `Sampling_Report` sheet in [Data.xlsx](Data.xlsx).

Five expanding chronological folds were formed inside the sampled training set. Each scoring block follows its training block, with training timestamps within ten minutes of the scoring block excluded. The five `Fold*_Test` sheets are inner scoring folds. The fold workbook also contains `Full_Train_Data` (142,092 rows), `Train_Data` (14,317 sampled rows), `Validation_Data` (17,751 rows), and `Test_Data` (17,766 rows). The last two sheets contain the reserved outer sets. We calculated variance inflation factors from the predictors in each fold’s training block only, using an intercept in each auxiliary regression. VIF ranged from 1.0204 to 3.7586. All three predictors were retained. See [Fold_Data.xlsx](Fold_Data.xlsx) and the `VIF_Report` sheet in [Data.xlsx](Data.xlsx).

## Single-model development results

SGB, DTR, and LGBR used the same five chronological fold pairs within each training pool. Every fold used a fresh estimator, three weather predictors, and `power_pu` as the target. Each model used the fixed hyperparameters below for both the sampled and full-pool runs and for the refit on all 142,092 training rows. Both sets of fold scores describe development performance.

| Model | Sampled mean R² | Full-pool mean R² | Single-model hyperparameters |
| --- | ---: | ---: | --- |
| SGB | 0.85937 | 0.87208 | `n_estimators` = 20, `max_depth` = 1, `learning_rate` = 0.1 |
| DTR | 0.86228 | 0.87427 | `max_depth` = 2, `min_samples_leaf` = 0.12, `ccp_alpha` = 0.0 |
| LGBR | 0.85955 | 0.87207 | `n_estimators` = 20, `max_depth` = 1, `learning_rate` = 0.1 |

The `SGB`, `DTR`, and `LGBR` sheets show the sampled fold results. They include per-fold metrics, arithmetic means across folds, and metrics from pooled scoring predictions. The earlier full-pool fold metrics are in a separate CSV. [Data.xlsx](Data.xlsx) · [Full-pool development metrics](full_pool_cv_metrics.csv) · [Single-model scripts](../codes/penmanshiel-single)

Run `fit.py` once per model with `SGB`, `DTR`, or `LGBR`, the fold workbook, and a shared work directory. To reproduce the full-pool development folds, pass the original CSV in place of the fold workbook, use a separate work directory, and pass `--full-plan` with the directory created by `prepare_data.py`. Run `export_report.py` with the main workbook, fold workbook, sampled work directory, and a new output path. Add `--full-source` for the CSV and `--full-work` for the full-pool development work directory. The model runs used scikit-learn 1.8.0 and LightGBM 4.6.0.

To rebuild the expanded fold workbook, run `add_main_split.py` with the ten-sheet workbook from `install_sampled_folds.py`, the sampled and full-pool work directories, and an output path. [Workbook script](../codes/penmanshiel-initial/add_main_split.py)

## Baseline holdout results

Each fixed baseline was fitted once on `Full_Train_Data` and scored on `Validation_Data` and `Test_Data`. The `SGB_Full`, `DTR_Full`, and `LGBR_Full` sheets use the optimizer report layout. They list observed and predicted values, partition and row identifiers, and complete metrics on 142,092 Train rows, 17,751 Validation rows, and 17,766 Test rows. Each sheet also lists its three hyperparameters, test REC curve, and test relative errors. Use `report_full_run.py` with the results workbook, fold workbook, and a separate output path to reproduce these three tabs. [Full-run report script](../codes/penmanshiel-single/report_full_run.py)

| Model | Validation R² | Validation RMSE | Validation MAE | Test R² | Test RMSE | Test MAE |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| SGB | 0.89009 | 0.09599 | 0.06644 | 0.74548 | 0.17893 | 0.14300 |
| DTR | 0.93491 | 0.07387 | 0.05980 | 0.90760 | 0.10781 | 0.09317 |
| LGBR | 0.88985 | 0.09610 | 0.06644 | 0.74449 | 0.17927 | 0.14309 |

## Verified optimizer results

The six notebooks use FOA and OOA with SGB, DTR, and LGBR. Each starts by reproducing the sampled baseline on the five fixed chronological folds. A run uses 200 iterations with 25 proposals per iteration after the baseline evaluation. Candidate settings are compared by mean fold R². The winner is fitted on `Full_Train_Data` and scored on the same validation and test rows as the baselines. Each notebook exports its own model sheet with the winning parameters, fold scores, convergence, predictions, and regression metrics.

| Model | FOA | OOA |
| --- | --- | --- |
| SGB | [SGB + FOA](../codes/penmanshiel-sgb-foa/sgb%2Bfoa.ipynb) | [SGB + OOA](../codes/penmanshiel-sgb-ooa/sgb%2Booa.ipynb) |
| DTR | [DTR + FOA](../codes/penmanshiel-dtr-foa/dtr%2Bfoa.ipynb) | [DTR + OOA](../codes/penmanshiel-dtr-ooa/dtr%2Booa.ipynb) |
| LGBR | [LGBR + FOA](../codes/penmanshiel-lgbr-foa/lgbr%2Bfoa.ipynb) | [LGBR + OOA](../codes/penmanshiel-lgbr-ooa/lgbr%2Booa.ipynb) |

All six optimizer worksheets were imported. Each convergence history contains 200 iterations and starts at the reported sampled baseline for its model. We reproduced the five fold scores at the winning settings, refitted the selected models on the full training pool, and matched their predictions, row order, and regression metrics to the uploaded reports.

| Model | Mean fold R² | Validation R² | Validation RMSE | Validation MAE | Test R² | Test RMSE | Test MAE |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| SGB + FOA | 0.98977 | 0.98956 | 0.02959 | 0.01792 | 0.98859 | 0.03789 | 0.02737 |
| SGB + OOA | 0.98961 | 0.98960 | 0.02953 | 0.01788 | 0.98583 | 0.04222 | 0.02774 |
| DTR + FOA | 0.98125 | 0.98831 | 0.03131 | 0.02029 | 0.98609 | 0.04183 | 0.03227 |
| DTR + OOA | 0.98117 | 0.98809 | 0.03160 | 0.02070 | 0.98604 | 0.04191 | 0.03241 |
| LGBR + FOA | 0.98720 | 0.98883 | 0.03060 | 0.01821 | 0.98779 | 0.03919 | 0.02856 |
| LGBR + OOA | 0.98726 | 0.98863 | 0.03088 | 0.01824 | 0.98808 | 0.03872 | 0.02807 |

The `Model_Comparison` sheet places the three baselines and six optimizer variants on the same validation and test rows. The residual figure shows the optimizer with the highest validation R² in each model family. Test residuals are predicted power minus observed power. For these three models, mean test residuals range from −0.02241 to −0.01820 p.u. [Data.xlsx](Data.xlsx) · [Convergence](figures/Optimizer_Convergence.svg) · [Test residuals](figures/Test_Residuals.png) · [Current flowchart](Flowchart.svg)

## Best-model metric figures

We selected one model per family by validation R². The selected models were **SGB + OOA**, **DTR + FOA**, and **LGBR + FOA**. The two figures show R², RMSE, and MAE on the 17,751 validation rows and 17,766 test rows, respectively. Matching scales allow comparisons across sets. Both error metrics use per-unit power. [Validation figure](figures/Best_Models_Validation_Metrics.svg) · [Test figure](figures/Best_Models_Test_Metrics.svg) · [Figure script](../codes/penmanshiel-analysis/plot_best_model_metrics.py)

The figures folder contains CSV inputs for each chart, including exact histogram edges and paired interval limits. The guide describes how to import the values into Origin and how to regenerate the published layouts with Python. [Figure reproduction guide](figures/README.md)

## Paired statistical comparison

We compared all nine models on matched rows, using validation and test as separate holdouts. We generated 10,000 circular moving-block bootstrap replicates within each set. Each draw keeps all observations at a timestamp together and uses the same timestamps for every model. We used 12-hour blocks for the main estimates and checked 6-hour and 24-hour blocks. Each holdout spans about ten days, and the intervals describe uncertainty for the fixed fitted models over these periods.

The workbook gives pointwise 95% bootstrap intervals for individual R², MAE, and RMSE scores. It also gives approximate simultaneous 95% intervals and adjusted p-values for the 72 pairwise MAE and RMSE contrasts within each holdout. The simultaneous intervals use the maximum standardized bootstrap deviation. Positive MAE reductions below favor the optimized model. [Data.xlsx](Data.xlsx) · [Analysis script](../codes/penmanshiel-analysis/compare_paired_errors.py)

| Optimized model | Validation MAE reduction and 95% interval | Test MAE reduction and 95% interval |
| --- | ---: | ---: |
| SGB + OOA | 0.04855 [0.02474, 0.07236] | 0.11526 [0.06831, 0.16221] |
| DTR + FOA | 0.03951 [0.03468, 0.04434] | 0.06090 [0.04487, 0.07693] |
| LGBR + FOA | 0.04823 [0.02487, 0.07159] | 0.11453 [0.06787, 0.16118] |

All six optimized variants had lower MAE and RMSE than their corresponding baselines on both sets across all three block lengths. Pairwise rankings among the three selected optimized models were unresolved once all three block lengths were considered. For example, SGB + OOA reduced test MAE relative to DTR + FOA by 0.00453 p.u. The 12-hour interval for the reduction was [0.00041, 0.00864]. The 24-hour interval was [−0.00015, 0.00921]. [Paired error figure](figures/Paired_Error_Differences.svg)

### Supplementary Wilcoxon signed-rank tests

We computed each model’s MAE and RMSE within complete, non-overlapping timestamp blocks and tested the paired block differences. All turbines at a timestamp stayed in the same block. Each holdout supplied nine complete 24-hour blocks and 19 complete 12-hour blocks. The tests omit the partial block at the end of each holdout, use two-sided exact sign-rank probabilities after dropping zero differences, and apply Holm adjustment across 72 contrasts per holdout and block length. Dependence can remain between adjacent blocks, so these results supplement the moving-block bootstrap.

The 24-hour tests left all contrasts unresolved after adjustment. At 12 hours, every optimizer variant had lower MAE and RMSE than its own baseline on both holdouts with adjusted p < 0.05. Differences among the three validation-selected variants remained unresolved at both block lengths. The workbook contains `Validation_Wilcoxon` and `Test_Wilcoxon`. [Data.xlsx](Data.xlsx) · [Wilcoxon script](../codes/penmanshiel-analysis/wilcoxon_blocked.py)

## Residual and power distributions

We plotted SGB + OOA, DTR + FOA, and LGBR + FOA on separate validation and test figures. Each figure includes observed-versus-predicted scatter with an equality line, signed residual scatter, residual histograms, and overlaid observed and predicted power distributions. Each set uses all its observations. Corresponding panels share limits and bin edges across both figures. The residual histograms use a logarithmic count axis to show the tails. [Validation diagnostics](figures/Validation_Residuals_and_Distributions.svg) · [Test diagnostics](figures/Test_Residuals_and_Distributions.svg) · [Plot script](../codes/penmanshiel-analysis/plot_residual_diagnostics.py)

## FAST and ANOVA sensitivity analysis

We refitted the three validation-selected models on all 142,092 training rows using their verified hyperparameters. Both analyses vary the three predictors independently over the central 90% of their empirical training distributions. The training bounds were 2.00–12.06 for `wind_speed`, 0.25–1.72 for `wind_speed_std`, and 3.49–15.35 for `ambient_temp`, in the dataset’s recorded units. Wind speed and wind speed variability had a training Spearman correlation of 0.794. The sensitivities describe the fitted models under this independent-input design, which can include combinations uncommon in the observed weather data.

Extended FAST used SALib 1.5.2, six harmonics, and eight random phases with 4,097 points per predictor per phase. It estimated the first-order index (S1) and the total-order index (ST). A 2,049-point check retained the ranking of wind speed as the dominant predictor for every model. Factorial ANOVA crossed 13 equal-probability midpoint levels per predictor for 2,197 combinations. The variance partition reports model main effects and interactions. A nine-level grid provided the resolution check. The factorial analysis uses fixed model predictions as its response, and its sums of squares describe variation over the design.

| Model | Wind speed eFAST S1 | Wind speed eFAST ST | Wind speed ANOVA main effect | All ANOVA interactions |
| --- | ---: | ---: | ---: | ---: |
| SGB + OOA | 99.09% | 99.83% | 99.77% | 0.1018% |
| DTR + FOA | 99.10% | 99.95% | 99.99% | 0.0078% |
| LGBR + FOA | 99.06% | 99.82% | 99.74% | 0.1151% |

`FAST_Sensitivity` contains first- and total-order indices, the phase results, and the input bounds. `ANOVA_Sensitivity` contains the factorial levels, sums of squares, and main and interaction shares. [Data.xlsx](Data.xlsx) · [Sensitivity figure](figures/Sensitivity_FAST_ANOVA.svg) · [Analysis script](../codes/penmanshiel-analysis/run_sensitivity.py)

## Error frequency by holdout

The `Validation_Error_Frequency` and `Test_Error_Frequency` worksheets give counts and percentages for eight signed-error intervals and four absolute-error intervals, with the same boundaries for every model. Signed error is predicted minus observed power. Each percentage uses the full row count of its holdout. The report also summarizes absolute errors below 0.02 and 0.05 p.u. and at or above 0.10 p.u.

| Model | Validation absolute error < 0.05 p.u. | Test absolute error < 0.05 p.u. |
| --- | ---: | ---: |
| SGB + OOA | 16,047 (90.40%) | 14,744 (82.99%) |
| DTR + FOA | 15,524 (87.45%) | 13,070 (73.57%) |
| LGBR + FOA | 16,021 (90.25%) | 14,437 (81.26%) |

[Data.xlsx](Data.xlsx) · [Error frequency figure](figures/Error_Frequencies.svg) · [Analysis script](../codes/penmanshiel-analysis/error_frequencies.py)

## Writer’s guide for the final package

The English Word report brings together the completed workflow, data and methods, model performance, convergence, paired comparisons, residual diagnostics, error frequencies, and sensitivity results. Use the workbook for exact values, per-row predictions, expanded regression metrics, and verification details. The initial project scripts reproduce the split, timestamp sampling, fold construction, VIF, and workbook export. [Word report](Penmanshiel_Writer_Report.docx) · [Flowchart](Flowchart.svg) · [Initial project scripts](../codes/penmanshiel-initial)

## Method references

- Cochran, W. G. (1977). *Sampling Techniques* (3rd ed.). Wiley. See stratified and cluster sampling.
- Roberts et al. (2017). Cross-validation strategies for data with temporal, spatial, hierarchical, or phylogenetic structure. *Ecography*, 40(8), 913–929. [DOI](https://doi.org/10.1111/ecog.02881)
- Saltelli, A., Tarantola, S., and Chan, K. P.-S. (1999). A quantitative model-independent method for global sensitivity analysis of model output. *Technometrics*, 41(1), 39–56. [DOI](https://doi.org/10.1080/00401706.1999.10485594)
