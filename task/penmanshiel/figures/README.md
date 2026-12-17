# Figure data and reproduction

Each figure has a CSV with the same base name. PNG and SVG versions use the same data. Open CSVs as UTF-8 in Origin with the first row as column names. Preserve the order in which model names, bin labels, and partitions appear in each CSV.

| Figure | Plot data |
| --- | --- |
| `Best_Models_Validation_Metrics` and `Best_Models_Test_Metrics` | Plot one point or bar per model using the `r2`, `rmse`, and `mae` columns. |
| `Optimizer_Convergence` | Plot `iteration` against `best_mean_r2_so_far` as a post-step curve for each optimizer, grouped by model family. |
| `Paired_Error_Differences` | Group by `partition` and `metric`. Plot `difference` with limits `lower_95` and `upper_95`. For Origin error columns, use `difference - lower_95` and `upper_95 - difference`. |
| `Validation_Residuals_and_Distributions` and `Test_Residuals_and_Distributions` | Use `observed` and each model's `predicted` column for scatter plots. Calculate signed residuals as predicted minus observed. The matching `_Bins.csv` gives histogram counts and distribution percentages with the exact plotted edges. |
| `Test_Residuals` | Plot observed power against the signed residual and use the matching `_Bins.csv` for the histograms. The Python renderer uses a hexbin grid of 42 and logarithmic color normalization. |
| `Error_Frequencies` | Group the bars by `partition`, `error_type`, and `bin_index`. Plot `share` on a percentage axis. The first and last intervals can have infinite edges. |
| `Sensitivity_FAST_ANOVA` | Plot `efast_s1_pct` and `anova_main_effect_pct` together for each model and predictor. |
| `Flowchart_836` | The CSV contains the Graphviz source in line order. Use Graphviz to reproduce the workflow layout. |

For the exact figure layout, run the commands below from the extracted `836` directory with the packages in `requirements.txt`. Graphviz `dot` is needed for the optional flowchart flag. The regression figures use Matplotlib 3.10.8 and DejaVu Sans.

```sh
python task/codes/penmanshiel-analysis/figure_csv.py render output/Figures reproduced/Figures
python task/codes/penmanshiel-analysis/figure_csv.py render output/Figures reproduced/Figures --flowchart
```

The `export` command rebuilds the CSVs from the analysis tables in `output/` and the workflow source under `task/codes/penmanshiel-initial/`.

```sh
python task/codes/penmanshiel-analysis/figure_csv.py export output reproduced/Figure_Data --flowchart task/codes/penmanshiel-initial/flowchart.dot
```
