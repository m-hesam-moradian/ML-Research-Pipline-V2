# Penmanshiel power estimation

## Completed methods

The dataset contains 177,609 observations from 14 turbines. The target is normalized power (`power_pu`). The numeric modeling sheet contains `wind_speed`, `wind_speed_std`, and `ambient_temp` alongside the target. Raw power, operating regime, rotor responses, duplicate scaled inputs, and identifiers are excluded from the models. The task estimates power from weather measured in the same interval.

The outer split keeps all turbine records at each timestamp together. It reserves the latest 17,766 rows for testing and the preceding 17,751 rows for validation. The first 142,092 rows form the original training pool. Both outer evaluation sets are reserved for later scoring.

We sampled approximately 10% of the training pool using stratified random sampling of timestamp clusters without replacement. The strata combined calendar month with the across-turbine mean wind speed at each timestamp, using bands below 4, 4 to below 8, 8 to below 12, and 12 or above. We allocated timestamp quotas proportionally using largest-remainder rounding and drew clusters with seed 42. Every turbine record at a sampled timestamp was included. This selected 1,558 of 15,581 training timestamps and 14,317 of 142,092 rows (10.08%).

We compared means, standard deviations, quantiles, empirical distribution distances, and month and turbine shares. The target was used for this audit. Its mean shifted by 0.012 training-pool standard deviations and its Kolmogorov–Smirnov distance was 0.0114. The largest differences in month and turbine shares were 0.27 and 0.08 percentage points, respectively. One June timestamp in the highest wind-speed band received a quota of zero. See the `Sampling_Report` sheet in [Data.xlsx](Data.xlsx).

Five expanding chronological folds were formed inside the sampled training set. Each scoring block follows its training block, with training timestamps within ten minutes of the scoring block excluded. The paired `Test` sheets are inner scoring folds. The fold workbook contains five training sheets and five scoring sheets. We calculated variance inflation factors from the predictors in each fold’s training block only, using an intercept in each auxiliary regression. VIF ranged from 1.0204 to 3.7586. All three predictors were retained. See [Fold_Data.xlsx](Fold_Data.xlsx) and the `VIF_Report` sheet in [Data.xlsx](Data.xlsx).

## Baseline results

The fixed lower-capacity gradient boosting configuration uses 20 depth-1 trees, a learning rate of 0.1, and seed 42. Its mean held-out R² was 0.85937. Fold scores ranged from 0.74520 to 0.89840. Default gradient boosting with seed 42 achieved 0.98875 on the same folds. Report these as distinct configurations and use actual scores for optimizer comparisons. The full fold table is in `SGB_KFold_Report` in [Data.xlsx](Data.xlsx).

## Writer’s guide for the final package

Use the [current flowchart](Flowchart.svg) to describe steps already completed. The [project scripts](../codes/penmanshiel-initial) record the outer split, timestamp sampling, fold and VIF calculations, and workbook export. Update the diagram and methods after approved model and optimizer runs. The finished package should include the report, input and processed data, exact scripts and dependencies, evaluation tables, figures, predictions, and verification notes. Include optimizer convergence and runtime once real runs exist. In the results section, distinguish inner fold means from the outer validation and test scores.

## Method references

- Cochran, W. G. (1977). *Sampling Techniques* (3rd ed.). Wiley. See stratified and cluster sampling.
- Roberts et al. (2017). Cross-validation strategies for data with temporal, spatial, hierarchical, or phylogenetic structure. *Ecography*, 40(8), 913–929. [DOI](https://doi.org/10.1111/ecog.02881)
