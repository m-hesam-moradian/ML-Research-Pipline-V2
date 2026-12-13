# Penmanshiel power estimation

## Completed methods

The dataset contains 177,609 observations from 14 turbines. The target is normalized power (`power_pu`). The numeric modeling sheet contains `wind_speed`, `wind_speed_std`, and `ambient_temp` alongside the target. Raw power, operating regime, rotor responses, duplicate scaled inputs, and identifiers are excluded from the models. The task estimates power from weather measured in the same interval.

The outer split keeps all turbine records at each timestamp together. It reserves the latest 17,766 rows for testing and the preceding 17,751 rows for validation. The first 142,092 rows form the original training pool. Both outer evaluation sets are reserved for later scoring.

We sampled approximately 10% of the training pool using stratified random sampling of timestamp clusters without replacement. The strata combined calendar month with the across-turbine mean wind speed at each timestamp, using bands below 4, 4 to below 8, 8 to below 12, and 12 or above. We allocated timestamp quotas proportionally using largest-remainder rounding and drew clusters with seed 42. Every turbine record at a sampled timestamp was included. This selected 1,558 of 15,581 training timestamps and 14,317 of 142,092 rows (10.08%).

We compared means, standard deviations, quantiles, empirical distribution distances, and month and turbine shares. The target was used for this audit. Its mean shifted by 0.012 training-pool standard deviations and its Kolmogorov–Smirnov distance was 0.0114. The largest differences in month and turbine shares were 0.27 and 0.08 percentage points, respectively. One June timestamp in the highest wind-speed band received a quota of zero. See the `Sampling_Report` sheet in [Data.xlsx](Data.xlsx).

Five expanding chronological folds were formed inside the sampled training set. Each scoring block follows its training block, with training timestamps within ten minutes of the scoring block excluded. The five `Fold*_Test` sheets are inner scoring folds. The fold workbook also contains `Full_Train_Data` (142,092 rows), `Train_Data` (14,317 sampled rows), `Validation_Data` (17,751 rows), and `Test_Data` (17,766 rows). The last two sheets contain the reserved outer sets. We calculated variance inflation factors from the predictors in each fold’s training block only, using an intercept in each auxiliary regression. VIF ranged from 1.0204 to 3.7586. All three predictors were retained. See [Fold_Data.xlsx](Fold_Data.xlsx) and the `VIF_Report` sheet in [Data.xlsx](Data.xlsx).

## Single-model development results

SGB, DTR, and LGBR used the same five chronological fold pairs within each training pool. Every fold used a fresh estimator, three weather predictors, and `power_pu` as the target. The full-pool run reused the model settings from the sampled run and the original full-pool fold assignments. Each model was then refitted on all 142,092 training rows. Both runs describe development performance. The outer validation and test sets remain reserved.

| Model | Sampled mean R² | Full-pool mean R² | Hyperparameters for optimization |
| --- | ---: | ---: | --- |
| SGB | 0.85937 | 0.87208 | `n_estimators` = 20, `max_depth` = 1, `learning_rate` = 0.1 |
| DTR | 0.86228 | 0.87427 | `max_depth` = 2, `min_samples_leaf` = 0.12, `ccp_alpha` = 0.0 |
| LGBR | 0.85955 | 0.87207 | `n_estimators` = 20, `max_depth` = 1, `learning_rate` = 0.1 |

The model sheets show all metrics from the repository regression exporter for each training and scoring block, the arithmetic means across folds, and metrics computed on the pooled held-out predictions. Sheets ending in `_Full` contain the full-pool runs, including the separately labeled in-sample refit metrics. The three hyperparameters per model are listed alongside the held-out actual and predicted values, relative errors, and REC curves. [Data.xlsx](Data.xlsx) · [Single-model scripts](../codes/penmanshiel-single)

Run `fit.py` once per model with `SGB`, `DTR`, or `LGBR`, the fold workbook, and a shared work directory. To reproduce the full-pool run, pass the original CSV in place of the fold workbook, use a separate work directory, and pass `--full-plan` with the directory created by `prepare_data.py`. Run `export_report.py` with the main workbook, fold workbook, sampled work directory, and a new output path. Add `--full-source` for the CSV and `--full-work` for the full-pool work directory. The model runs used scikit-learn 1.8.0 and LightGBM 4.6.0.

To rebuild the expanded fold workbook, run `add_main_split.py` with the ten-sheet workbook from `install_sampled_folds.py`, the sampled and full-pool work directories, and an output path. [Workbook script](../codes/penmanshiel-initial/add_main_split.py)

## Writer’s guide for the final package

Use the [current flowchart](Flowchart.svg) to describe steps already completed. The [initial project scripts](../codes/penmanshiel-initial) record the outer split, timestamp sampling, fold and VIF calculations, and workbook export. Update the diagram and methods after optimizer runs. The finished package should include the report, input and processed data, exact scripts and dependencies, evaluation tables, figures, predictions, and verification notes. Include optimizer convergence and runtime once real runs exist. In the results section, distinguish inner fold means from the outer validation and test scores.

## Method references

- Cochran, W. G. (1977). *Sampling Techniques* (3rd ed.). Wiley. See stratified and cluster sampling.
- Roberts et al. (2017). Cross-validation strategies for data with temporal, spatial, hierarchical, or phylogenetic structure. *Ecography*, 40(8), 913–929. [DOI](https://doi.org/10.1111/ecog.02881)
