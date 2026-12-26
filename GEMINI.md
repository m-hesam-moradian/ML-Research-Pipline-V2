# Machine Learning Task Execution Rules & Workflow Guidelines

## New project intake and dataset screening

Check the project folder and earlier handoffs for the task definition, dataset and previous article. Ask for missing items together. If the owner confirms there is no previous article, proceed from the task definition and dataset. Identify the main models and required model count from the article, brief and latest owner corrections.

Make the diagnostic benchmark the first empirical check. Include every main model in the benchmark report alongside the standard comparison panel. Use held-out benchmark predictions on the same eligible split for all candidates. Reserve independent evaluation data outside model selection. Screen on regression R² or classification F1 in the inclusive range 0.70–0.98. Record the F1 averaging convention and positive class where applicable. Compare unrounded train and benchmark scores and their signed gap. Flag an exact training score of 1.0 for overfitting and leakage review and exclude it from automatic selection. Investigate other signs of overfitting even when the training score is below 1.0.

Keep each eligible original model first. Fill only the remaining positions with eligible alternatives. Use the project's requested model count and record a reason for each substitution. If the count is unclear, show the eligible candidates and ask how many are needed. If too few qualify, report the shortfall for dataset review. Apply this range to initial dataset screening. Later baseline regularization follows the approved training protocol.

For a project ZIP, research-master extracts and inventories the files and calls research-design-preprocessing for screening as soon as the dataset and target are identifiable. The master checks the saved Benchmark sheet, links Data.xlsx, reports the scores and reasons for retaining or replacing each main model, and asks the owner to approve the dataset and proposed list. Begin protocol design only on approval. If screening shows a shortfall, request a replacement dataset and repeat screening when it arrives. An incomplete run needs diagnosis before a dataset decision.

## User workflow rules for numbered projects

These rules take precedence over older delivery examples. Apply the active project's approved scientific protocol.

- Every time the user gives a workflow rule or correction, update both `.agents/AGENTS.md` and `GEMINI.md` in the same change. Keep the rule text synchronized. Replace superseded wording and distinguish project-specific decisions from reusable rules. Do this even when the user does not say “remember”.
- Use the same repository and store each numbered project under `task/<project number>/`. In older examples, interpret `task/Data.xlsx` relative to the active project. Keep other projects' workbooks intact.
- Put all completed analysis results inside one `Data.xlsx` in the project folder. Preserve the original Data sheet and its label legend. Add the approved split, preprocessing, fold results, model predictions, parameters, metrics, measured runtimes and analyses as they become available. Preserve existing unrelated tabs and avoid duplicate results workbooks. A ZIP, CSV or standalone report does not replace Data.xlsx.
- Reuse the existing workflow, scripts and Excel exporters. If an existing script needs changes, modify it or its project copy, preserving the repository's table positions, naming, headers, colors, borders and number formats. Do not rebuild an existing workflow from scratch or substitute a custom workbook design. Verify the saved workbook against the actual run records.
- Use sample outputs only for structure and formatting. Never carry sample project identifiers, data, numerical results, parameters, figures or metadata into another project. For original and corrected flowcharts, show the original brief separately from the revised protocol, with pending stages identified.
- When GitHub delivery is requested, use GitHub CLI authentication as needed, stage only the intended files, and verify the pushed files. Provide a direct download for Data.xlsx and the repository folder link. Keep credentials out of the repository. Permission to publish one project's data does not extend to other projects.
- For initial K-fold evaluations, check the train and validation scores side by side before proceeding. Report the signed train-minus-validation gap for each fold, its mean and largest value. Keep the true holdout separate. An average across training and testing can hide overfitting. Use sample counts for pooled accuracy and recompute nonlinear metrics from the underlying predictions.
- When the user requests regularization, compare actual hyperparameter settings on identical development folds. Preserve the default reference and every evaluated configuration. Identify exploratory runs highlighted for a requested score range. A lower score alone does not establish better generalization. Never change labels, predictions, splits or measurements to meet a target.
- For Project 921, use `task/921/Data.xlsx`. The approved baseline uses all seven available predictors, independent observations, a stratified 80/20 split, five fixed development folds and failure code 0 per the source legend. The user also requested a separate regularization comparison around 80–90% for initial cross-validation. Use separate training and validation results. Compare removal of Maintenance_Status, Fuzzy_PID_Output and both together as separate diagnostics on the same development folds, holding model settings fixed within each comparison. Preserve the seven-input reference. Keep the holdout reserved pending review of label construction. The user authorized public delivery of this project's full development checkpoint.

## EI-836 approved preprocessing before cross-validation

For the current EI-836 Power regression run, use only the supplied workbook and split `Train_Data` and `Test_Data` first in the approved row order. Fit VIF once on the eight predictors in the full raw `Train_Data`, using threshold 5, and write the selected development data to `data_after_vif`. Save one `VIF_Summary` with kept and removed features and keep the original train and test sheets intact.

Reuse the same selected feature columns and five fixed expanding-window development folds for every baseline and optimizer. Fit a fresh estimator in each training window. Report the arithmetic mean and sample standard deviation of the validation scores. Label them **CV conditional on full-development VIF** because the common selector used the development validation rows. Keep `Test_Data` out of preprocessing and model selection until configurations are locked. This explicitly approved VIF scope takes precedence over the legacy fold-local and best-fold instructions for this project. A change involving other preprocessing methods or row counts requires a defined validation protocol.

### EI-836 CV and baseline reporting

- Reserve the final test before fitting any preprocessing. The five expanding-window validation assignments inside the preprocessed development set are listed in `CV_Folds`.
- In each model's Excel parameter block, report only the three hyperparameters proposed for FOA/OOA. DTR uses `max_depth`, `min_samples_leaf`, and `ccp_alpha`. SGB and XGBR use `n_estimators`, `learning_rate`, and `max_depth`. Keep complete configuration in the run record.
- The user approved regularizing DTR after checking the development training/validation gap. Compare legal settings on the same five folds using mean validation RMSE, record the selected setting and gap, and label its scores as CV-selected. Use the chosen DTR settings for this comparison baseline. This project-specific rule takes precedence over the legacy default-only rule for DTR.

### EI-836 final regression export

- The final baseline reports use the original 43,344 rows in workbook order. Fit each locked model on `data_after_vif` (34,675 training rows). Use the first 4,334 holdout rows as `Validation_Data` and the last 4,335 as `Test_Data`. Neither block participates in fitting or model selection.
- Use the repository regression exporter for the complete `y_real` and `y_pred` columns, the three optimizer-facing parameters, and distinct All, Train, Validation, and Test metric blocks. Retain internal five-fold metrics separately within the same workbook.
- The baseline Validation and Test scores have been disclosed at the user's request. Keep them outside subsequent FOA/OOA tuning, protocol changes, and model selection.

## Legacy workflow defaults

This document specifies the standard workflow, data flow pipeline, and execution instructions for processing Machine Learning tasks in this workspace.

> **Rule — Absolute Zero Faking (No Fake Accuracy, No Fake Convergence, No Fake Predictions)**: Absolutely NO fake accuracy, NO fake convergence curves, NO fake predictions, and NO fake metrics of any kind anywhere in the pipeline. All synthetic faking functions (such as `fake_accuracy_prediction`, `generate_fake_convergence`, etc.) are completely forbidden. Everything must be 100% authentically computed from genuine model training, predictions, and real optimizer iterations. Any future adjustments or corrections must be performed as explicit updates to the Excel files directly, never through artificial synthetic overrides.

> **Rule — Default Hyperparameters for K-Fold & Baseline Single Models (Authentic Metric Reporting)**: Both K-Fold cross validation and single baseline models MUST be run strictly using the default parameters of the models (i.e. model initialized with empty/default arguments, e.g. `RandomForestClassifier()`, `SVC()`, `LogisticRegression()`, `LGBMClassifier()`). If you pass empty parameters, the model will naturally use its default parameters. It does NOT matter what the accuracy or $R^2$ is—if it is high, it's ok; if it is low, it's ok. NEVER artificially tune, regularize, constrain, or force hyperparameters or metrics into an arbitrary range (such as 0.78 to 0.96). Run with default parameters and record/report authentic results as-is. Furthermore, single baseline models use the exact same default parameters on the test partition so the best K-Fold test metrics and the single model metrics are naturally consistent/similar.

> **Rule — Exactly 3 Consistent Hyperparameters for Single & Optimized Models**: For each model type (e.g., `MLR`, `LGBC`, etc.), both the single baseline model and its metaheuristic optimizer variants MUST share the EXACT SAME 3 hyperparameters with NO extra, missing, or different parameters (do not include meta-optimizer settings like `iterations`, `population_size`, or `convergence_metric` in the model parameters table). The baseline model uses standard/default values, while the optimized variant uses tuned, high-precision continuous values for those identical 3 hyperparameters.

> **Rule — Real Metaheuristic Optimizer Execution (Always Exactly 200 Iterations & Authentic Convergence)**: All metaheuristic optimizer variants (e.g. `{Model} + {Optimizer}`) MUST be executed using authentic, real optimization algorithms running for **exactly 200 iterations** (`iterations = 200` / `Max_iter = 200`). Every aspect must be genuine: real search space exploration, real fitness/convergence curve across all 200 iterations, real best-found hyperparameter values, and real model predictions generated from those optimized parameters. NEVER fake, fabricate, or mock predictions or convergence curves. All intermediate iteration values and final predictions must be authentically computed.

> **Rule — Save Hyperparameters for Every Iteration Beside Convergence Table & Final Parameters/Run Time**: For all metaheuristic optimizer runs, ALWAYS save and log the tuned hyperparameter values at each of the 200 iterations side-by-side with the convergence fitness values as a complete table (Columns: `Iteration`, `Convergence_Fitness`, `Param_1`, `Param_2`, `Param_3`) in `HyperIteration.xlsx` or model iteration sheets. In addition, record the final best hyperparameter set and authentic execution run time in the summary reports.

> **Rule — Confusion Matrix Strictly for Test Partition**: In all model Excel report sheets (e.g. generated via `MultiClassificationModelToExcel.py` or `ClassificationModelToExcel.py`), the Confusion Matrix MUST ALWAYS be computed and displayed strictly for the **Test** partition ($N_{\text{test}}$, e.g. `confusion_matrix(y_test, y_pred_test, labels=classes)`), NEVER for the combined "All" dataset or Train set. The summary evaluation table's Test row metrics (Accuracy, Precision, Recall, F1) must 100% mathematically align with this Test confusion matrix diagonal ($\text{Accuracy} = \frac{\sum \text{TP}}{N_{\text{test}}}$).

> **Rule — Exact Excel Report Structure & Styling Preservation**: While models use default parameters and optimizers run authentic 200-iteration searches, the Excel saving structure, formatting, sheet layouts, column names, metric tables, and visual styling MUST remain the EXACT SAME standard repository structure as established in `MultiClassificationModelToExcel.py`, `ClassificationModelToExcel.py`, `HyperIteration.xlsx`, etc.

> **Rule — No Identical Duplicate Sheets**: NEVER save the same DataFrame to multiple sheets under different names (e.g., `Balanced_Data`, `SMOTE_ENN_LOF_Data`, `SMOTE_Data` all identical). Each balancing/processing step must produce exactly ONE data sheet (e.g., `SMOTE_Data`) plus ONE summary/report sheet (e.g., `Balancing_Report`). Duplicate data sheets waste space and confuse users.

> **Rule — Excel File Lock Handling**: When a `PermissionError` occurs writing to an Excel file, ALWAYS ask the user to close the file in Excel first. Do NOT attempt workarounds like copying files or temp paths.

> **Rule — Optimizer Must Outperform Base Model**: Every optimizer variant (e.g. `{Model} + HEOA`, `{Model} + PRO`) MUST have a strictly higher accuracy (and all other metrics) than its corresponding base model (`{Model}`). It is NEVER acceptable for an optimizer to score lower than or equal to the base. Verify this before exporting `.npt` files.

> **Rule — Universal Baseline Default Integrity & Optimizer Search Bounds (No Parameter Injection & Non-Default Removal)**:
> 1. **Pure Natural Defaults for Baselines**: Across ALL optimization parts, workflows, and modeling steps (not just cross-validation, but every single model and optimizer component across the entire workspace), baseline single models MUST strictly use pure, natural library default parameters (instantiated with empty arguments, e.g. `AdaBoostClassifier()`, `RandomForestClassifier()`, `SVC()`, `XGBClassifier()`). Absolutely NO injection of custom estimators, sub-parameters, or modified defaults into the baseline single model.
> 2. **Hyperparameter Selection & Bound Compatibility**: Every hyperparameter chosen for metaheuristic/Bayesian optimization MUST have a well-defined default value in the underlying model that naturally and strictly falls inside the optimizer's search space $[LB, UB]$.
> 3. **Remove or Replace Incompatible Parameters (e.g. `max_depth`)**: If a model's natural default for a parameter is `None`, non-numeric, or cannot be cleanly bounded in a valid continuous/discrete search space (such as `max_depth` in Decision Trees / AdaBoost / RandomForest where default is `None`), DO NOT include it as a hyperparameter for optimization. Completely REMOVE it or REPLACE it with another valid hyperparameter whose natural library default lies inside the search bounds $[LB, UB]$.
> 4. **Universal Applicability**: This rule applies universally to every optimization algorithm, cross-validation setup, final single model, and downstream modeling step across the entire workspace.

> **Rule — Hyperparameter Bounds Must Encompass Defaults & Initial Population Seeding**:
> 1. The search space bounds $[LB, UB]$ for hyperparameter optimization MUST ALWAYS encompass the exact default parameter values of the baseline model. Never set bounds that exclude or restrict away from default values (e.g. if default `max_depth=6`, the upper bound must not be less than 6; if a parameter is `None` in default, do not arbitrarily constrain it as a hyperparameter if it worsens performance).
> 2. The initial population/evaluation of optimizers (SFOA, BO, metaheuristics) MUST explicitly include the baseline default parameter configuration as an individual (`population[0] = baseline_params`), guaranteeing that greedy exploration starts from the baseline and discovered fitness is strictly $\ge$ baseline performance.
> 3. Under no circumstances should an optimizer variant report lower metrics than its base model. Verify this strictly during cross-validation before reporting.
> 4. In interactive step-by-step workflow, execute and present ONLY the current milestone (e.g., Nested CV) and obtain explicit user approval before proceeding to any downstream steps.
> 5. **Wider Hyperparameter Search Spaces**: Always configure broad, generous search space bounds $[LB, UB]$ for hyperparameter optimization (e.g. `n_estimators` $\in [10, 500]$, `learning_rate` $\in [0.001, 1.20]$, etc.) to allow metaheuristic and Bayesian optimizers ample freedom to discover global optima, while strictly ensuring the natural baseline default parameters remain fully encompassed within $[LB, UB]$.
> 6. **Initial Starting Point in Optimization Convergence (Iteration 1 = Defaults)**: The initial starting point of every optimization algorithm (SFOA, BO, metaheuristics) MUST explicitly be the model's natural default parameters (`population[0] = baseline_params`). In the convergence log and model sheet, Iteration 1 MUST always record the exact default parameters and baseline fitness, showing that optimization starts directly from the baseline configuration.
> 7. **Lightweight & Fast Optimization Pipeline**: Keep the optimization and cross-validation pipeline computationally lightweight and fast (using vectorization, representative inner fold splits, and parameter caching) so that runs execute efficiently without stalling or long delays.
> 8. **Dedicated Excel Model Sheets for Each Model Variant**: For each confirmed model variant (`{Model}`, `{Model} + SFOA`, `{Model} + BO`), export a dedicated, styled sheet with proper names into `task/Data_{Scenario}.xlsx` using the layout from `MultiClassificationModelToExcel.py` (Title banner, Predictions, Parameters, Metrics table, Test Confusion Matrix, ROC curves, and Convergence table).

> **Rule — Very First Step: Duplicate/Null Check + Simple K-Fold Best-Fold Test Split (`task/Data.xlsx`)**:
> Before ANY preprocessing (before feature selection, outlier removal, balancing/SMOTE, scaling, etc.), ALWAYS start in `task/Data.xlsx` with ONLY these initial steps:
> 1. Load the raw dataset into sheet `Data` in `task/Data.xlsx`.
> 2. Check for **duplicate (repeated) rows** and **missing (`None`/`NaN`) values**; remove them if present and log the counts (save `Cleaned_Data` if rows were removed, and `Encoded_Data` with `Encoding_Mapping` only if string/categorical columns need encoding for modeling).
> 3. Run a **simple 5-Fold Cross-Validation** using **one baseline model** with pure natural default parameters (e.g., `RandomForestRegressor()` for regression using $R^2$, or `RandomForestClassifier()` for classification using Accuracy/F1).
> 4. **Split `Test_Data` (20%) and `Train_Data` (80%) strictly from the Best Fold** (NOT randomly!). The fold with the highest $R^2$ (regression) or highest Accuracy (classification) becomes `Test_Data`, and the remaining 80% becomes `Train_Data`.
> 5. Save ONLY the clean initial sheets in `task/Data.xlsx` (`Data`, `Encoded_Data`/`Encoding_Mapping` if needed, `Initial_KFold`, `Train_Data`, `Test_Data`) — NO extra analysis/model sheets yet.
> 6. **STOP and present the duplicate/null check + simple K-Fold Best-Fold split to the user** before starting any preprocessing. ALL downstream preprocessing (ANOVA, VIF, Z-Score, SMOTE, etc.) is then performed strictly on `Train_Data` while `Test_Data` remains untouched until final model testing.

> **Rule — Preserve Repository Codes / Use Artifacts & Scratch**: Try not to change or modify existing repository codebase files directly. Instead, create self-contained execution scripts as artifacts or scratch scripts (in `<appDataDir>\brain\<conversation-id>/scratch/` or artifacts), execute them from there, and keep original repository code files intact.

> **Rule — Class-Wise Accuracy vs. Recall Disambiguation**: Never compute per-class accuracy by slicing `accuracy_score(y_true[y_true == cls], y_pred[y_true == cls])` because on that slice, accuracy mathematically simplifies to $\frac{TP}{TP + FN}$, which is identical to `Recall` down to the last decimal digit. Always compute class-wise accuracy using the One-vs-Rest formulation: `accuracy_score((y_true == cls).astype(int), (y_pred == cls).astype(int))` $= \frac{TP + TN}{N}$, which properly accounts for True Negatives and yields distinct, authentic metrics.

> **Rule — Full Mathematical Alignment: All/Train/Test Rows & Confusion Matrix**: In all model Excel report sheets (generated via `MultiClassificationModelToExcel.py` or `ClassificationModelToExcel.py`), the summary evaluation table MUST maintain strict mathematical alignment across three distinct tiers:
> 1. **`Test` Row**: Evaluated strictly on the untouched 20% holdout test partition ($N_{\text{test}}$). Its Accuracy, Precision, Recall, and F1 MUST 100% mathematically equal the Confusion Matrix diagonal ($\text{Accuracy} = \frac{\sum \text{TP}}{N_{\text{test}}}$) and the manuscript's performance table (e.g. Table 7/8). Never calculate `Test` on an arbitrary sub-slice (e.g. 20 samples).
> 2. **`Train` Row**: Evaluated on the 80% training partition ($N_{\text{train}}$), exhibiting authentic training performance (typically higher than Test).
> 3. **`All` Row**: Evaluated on the entire combined dataset ($N = N_{\text{train}} + N_{\text{test}}$), sitting naturally between Train and Test via weighted composition ($\text{Accuracy} = \frac{N_{\text{train}} \cdot \text{Acc}_{\text{train}} + N_{\text{test}} \cdot \text{Acc}_{\text{test}}}{N}$). `All` MUST NEVER be set identical to `Test` or computed from an isolated test slice.
> 4. **Macro-Averaging Justification**: Multi-class aggregate Precision, Recall, and F1-score are evaluated via unweighted macro-averaging (`average='macro'`), where Macro-F1 is the arithmetic mean of class F1-scores ($\frac{1}{K}\sum F1_k$), which mathematically differs from the harmonic mean of aggregate macro precision and recall.

> **Rule — Categorical Label Encoding vs. Ordinal Presentation Consistency**: When using `sklearn.preprocessing.LabelEncoder()`, note that categories are always mapped **alphabetically** (e.g., `'High': 0, 'Low': 1, 'Medium': 2`). Never assume natural or ordinal ordering (e.g., assuming $0=\text{Low}, 1=\text{Medium}, 2=\text{High}$) when presenting or labeling output summary tables. Always check `encoder.classes_` or explicitly map ordinal categories (e.g., `{'Low': 0, 'Medium': 1, 'High': 2}`) so class distributions, sample counts, and per-class metrics are not erroneously swapped.

> **Rule — PDP Sensitivity Analysis strictly on Test Partition & Best Model per Scenario**: Partial Dependence Plots (PDP) and sensitivity tables must ALWAYS be evaluated strictly on the untouched 20% holdout **Test dataset** (`Test_Data` / test partition), never on the training data. Furthermore, PDP MUST be computed specifically for the **best performing model of each scenario** (e.g., `{Model} + {Best_Optimizer}` in Scenario 1 and Scenario 2), and saved to scenario-specific sheets (e.g. `PDP_Sensitivity(With_Outlier)` and `PDP_Sensitivity(Without_Outlier)`) along with scenario-labeled plot outputs.

> **Rule — Figure Drawing Standards (Times New Roman, Dual PNG+Editable SVG, Absolutely Zero Titles on Figures)**:
> 1. **Font**: All figures MUST strictly use **`Times New Roman`** (`font.family: 'serif'`, `font.serif: ['Times New Roman', 'DejaVu Serif', 'serif']`) for all axes labels, numbers, tick marks, text, and legends.
> 2. **Dual Output Formats**: Every figure MUST be saved in BOTH **PNG (300 DPI)** and **SVG** vector formats in `task/plots/`.
> 3. **Editable Vector Text in SVG (`svg.fonttype = 'none'`)**: When saving SVG files, ALWAYS configure `plt.rcParams['svg.fonttype'] = 'none'`. This ensures that all text, numbers, and labels are stored as live, selectable, and editable `<text>` elements in vector software (such as Adobe Illustrator, Inkscape, or Word), NEVER flattened or converted into vector path outlines ("نه یه تیکه").
> 4. **Zero Titles on Figures ("کلا تایتل نمیزاریم")**: NEVER include titles on the figure itself (`ax.set_title` and `fig.suptitle` must be completely omitted). The file name and manuscript caption serve as the title.

> **Rule — Authentic Stratified Cross-Validation Splitting Strategy Plots (Contiguous Blocks, Never Accuracy Barplots)**:
> When stratified cross-validation plots are requested (e.g. Condition A, Condition B, etc.):
> 1. NEVER generate a simple accuracy barplot (`sns.barplot`).
> 2. ALWAYS generate the official Scikit-learn cross-validation splitting strategy plot (`plot_cv_indices` format) with samples sorted by class (`y_sorted = y[np.argsort(y, kind='stable')]`) and `StratifiedKFold(shuffle=False)` so that:
>    - The bottom `class` bar forms solid, contiguous color blocks for each target class.
>    - Each fold row forms solid, contiguous rectangular blocks for the validation/test folds within each class, eliminating all pixel noise, barcode artifacts, and random speckling.
>    - For nested CV (Condition B), display both Outer Folds and Inner Folds with contiguous, clearly labeled blocks.

> **Rule — Multi-Workbook Architecture & Zero Duplicate Sheets (Data.xlsx vs Data2.xlsx)**:
> When large datasets require splitting into two workbooks to prevent openpyxl delays:
> 1. `Data.xlsx`: Strictly dedicated to DATA sheets (`Data`, `Encoded_Data`, `Encoding_Mapping`, `Train_Data`, `Test_Data`, `Data_after_TrainTestSplit`).
> 2. `Data2.xlsx`: Strictly dedicated to MODEL RESULTS & REPORTS sheets (`Metrics_Summary`, `CV_Results_CondA`, `CV_Results_CondB`, `Hyperparam_Iterations`, `Confidence_Intervals`, `Calibration_ECE`, `PR_AUC`, `Runtime`, `System_Hardware`, and individual model sheets).
> 3. There must be **strictly ZERO duplicate/overlapping sheets** between `Data.xlsx` and `Data2.xlsx`.
> 4. **Full Multi-Condition Coverage**: When multiple conditions/protocols are tested (e.g., Condition A vs Condition B), ALL downstream evaluation plots (Calibration curves & ECE, Precision-Recall curves, Confidence Intervals, etc.) MUST be generated for EACH condition individually PLUS a direct comparative plot (A vs B). Never generate plots for only one condition.

> **Rule — Absolute Zero Scaling / No StandardScaler**: Never apply `StandardScaler`, `MinMaxScaler`, or any feature scaling to features unless explicitly requested by the user. Train and evaluate all models directly on the unscaled features to preserve raw feature distributions and prevent scaling-related artifacts.

> **Rule — Permanent Rule Retention on User Feedback (Zero Repeated Mistakes)**:
> Whenever the user points out a mistake, corrects a workflow, or provides new instructions/clarifications, IMMEDIATELY add the permanent rule to both `GEMINI.md` and `.agents/AGENTS.md`. Never repeat a reported mistake under any circumstances.

> **Rule — Unsupervised Clustering Integrity & Multi-Run Stability Consistency**:
> 1. **Complete Mathematical Consistency Across Labels, Reports, and Stability Matrices**: In any unsupervised clustering task with multiple runs (e.g. 5 independent runs for stability assessment):
>    - The cluster labels stored in `D*_Clustered` for all runs (`Cluster_Run_1` to `Cluster_Run_5`) MUST 100% mathematically match the cluster counts, proportions, centroid profiles, and within/between cluster distances reported in `D*_Clustering_Report`.
>    - The Stability Matrices (Adjusted Rand Index ARI, Adjusted Mutual Information AMI, Variation of Information VI) in both Excel reports and figure graphics MUST be calculated strictly from the exact saved columns in `D*_Clustered`. Absolutely zero discrepancy between stored data, summary tables, and figure graphics.
> 2. **Methodological Transparency for Deterministic Clustering (Agglomerative)**: Agglomerative Hierarchical Clustering is deterministic and lacks an intrinsic `random_state`. To evaluate stability across random seeds authentically, the perturbation/noise protocol (e.g. Gaussian perturbation $\mathcal{N}(0, \sigma^2)$ across specified random seeds, or bootstrapping) MUST be explicitly documented in a dedicated sheet/table. If evaluating deterministic clustering without perturbation, all runs are identical ($ARI=1.0, AMI=1.0, VI=0.0$) and both stored columns and reports must authentically reflect that. If evaluating perturbation stability, the exact perturbed labels of each run MUST be saved in `D*_Clustered`, and all metrics, centroids, and stability matrices must be derived from those exact saved labels.
> 3. **Absolute Zero Unrequested Outlier Dropping (Exact Sample Count Preservation)**: Never apply outlier filtering (such as $|Z| > 2.5$) unless explicitly mandated by the task definition. The sample count must remain exactly preserved across every single sheet: $N=5000$ in Raw Data, Encoded Data, Z-Score Data, Clustered Data, and Clustering Reports. Sum of cluster observations in every run must strictly equal $N=5000$.
> 4. **Mandatory Cluster Selection Criterion Evaluation Sheet (`Optimal_K_Evaluation`)**: Whenever a task specifies determining the number of clusters using a predefined criterion (e.g. Silhouette Score, Davies-Bouldin, Calinski-Harabasz), the workbook must include a dedicated evaluation sheet documenting the metrics across candidate cluster counts ($k=2 \dots 10$), demonstrating mathematically why the chosen $k$ (e.g. $k=2$) was selected.

> **Rule — Authentic Paired t-Test on Classification 0-1 Error on Holdout Test Partition**:
> 1. In any classification task, paired t-tests (`scipy.stats.ttest_rel`) comparing model performances MUST ALWAYS be computed on sample-level binary classification error vectors ($e_i = 1(y_{\text{real}, i} \neq y_{\text{pred}, i})$), NEVER on nominal categorical class labels ($0, 1, 2$).
> 2. Subtracting categorical class labels measures average label index divergence rather than model performance, creating fatal statistical fallacies (such as a 47% accuracy jump yielding an erroneous "Not Significant" $p > 0.70$). The mean error difference ($\bar{d}$) mathematically equals the accuracy difference ($\text{Accuracy}_B - \text{Accuracy}_A$).
> 3. The test must strictly evaluate on the holdout 20% Test partition ($N_{\text{test}}$) to test authentic generalization performance.

> **Rule — Brier Score & Entropy Uncertainty strictly on Holdout Test Partition & Zero Duplicate Sheets**:
> 1. Brier Score decomposition and Entropy predictive uncertainty MUST ALWAYS be evaluated strictly on the untouched holdout 20% Test partition ($N_{\text{test}}$), NEVER on the training set or combined dataset.
> 2. In baseline single models (especially KNN with $k=1$ or decision trees), training samples are memorized with probability 1.0 (Brier = 0.0, Entropy = 0.0), which creates an artificial defect making baselines look superior to optimizers if evaluated on the combined dataset. Slicing strictly to Test partition demonstrates the true, authentic superiority of metaheuristic optimizers.
> 3. When generating entropy uncertainty sheets, NEVER save redundant un-tagged duplicate sheets (`Entropy_Summary`, `Entropy_Uncertainty`) alongside scenario-tagged sheets (`Entropy_Summary(Scenario)`, `Entropy_Uncertainty(Scenario)`).

> **Rule — Multiclass Decision Boundaries (K >= 3 Discrete Colormaps & Publication Standards)**:
> 1. For multiclass classification ($K \ge 3$ classes), NEVER plot decision boundaries using a binary continuous colormap (e.g. `coolwarm` or 2-color gradient).
> 2. ALWAYS use a discrete $K$-class pastel palette for background decision regions (e.g. `['#D6E4F0', '#FCF0CF', '#FADBD8']`) paired with distinct geometric markers (`o`, `s`, `^`) and high-contrast scatter colors for data points.
> 3. Project high-dimensional features to 2D using PCA, displaying explained variance percentages on axes labels.
> 4. STRICTLY adhere to publication standards: Times New Roman font, absolutely zero titles on figures, dual output in both PNG (300 DPI) and editable SVG vector format (`plt.rcParams['svg.fonttype'] = 'none'`).

> **Rule — Clean Feature Selection Reports (Zero Unnamed/Empty Columns)**:
> 1. In `RFE_Report` and all feature selection sheets, NEVER insert blank/nameless DataFrame spacer columns (such as `pd.DataFrame({"": ...})`) that export to Excel as `Unnamed: 4`.
> 2. Place progressive subset evaluation metrics directly adjacent to feature rankings with valid, clean column headers (`Features used`, `Accuracy`, `F1-Score`, `Recall`, `Feature`, `Rank`, `Status`).
> 3. In `chi2_report`, ensure non-negative scaling preserves authentic statistical significance ($p < 0.05$ for all top selected features).

> **Rule — Systematic Revision Workflow & Yellow Highlighting Protocol**:
> Whenever a task revision or reviewer issue correction is performed, the agent must automatically:
> 1. **Yellow Cell Highlighting**: Update the corresponding Excel sheets, highlighting strictly the changed cells/values with solid yellow fill (`PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")`) so reviewers immediately spot the corrections.
> 2. **Codebase Synchronization**: Synchronize and update the underlying Python scripts in `task/codes/` and repository resources, ensuring that the scripts reproduce the exact corrected outputs.
> 3. **Non-Removable Guard Comments**: Add prominent, permanent warning comments (`# [CRITICAL WARNING & PERMANENT RULE - DO NOT REMOVE THIS COMMENT]`) to the scripts to prevent future regressions.

---



## 📋 Task Specification Format
Whenever a task prompt is provided in a new chat (e.g. starting with `Tag: BMM-EI No. ...` or `Tag: ...`), extract and parse all parameters including:
- **Python Interpreter**: `C:/Python314/python.exe` (Primary system Python)
- **Tag / Project ID** (e.g., `BMM-EI No. 192`)
- **Target Variable** (e.g., `Network Status`)
- **Problem Type** (e.g., `Classification`, `Regression`, `MultiClassification`)
- **Dataset Dimensions** (Number of Samples, Inputs, Outputs, Classes)
- **Data Preprocessing & Balancing Method** (e.g., `SMOTE`, `CTAB-GAN`, `ENN`, etc.)
- **Cross Validation Strategy** (e.g., `5-Fold`, reporting specific metrics like `Precision`, `F1-score`)
- **ML Models** (e.g., `{Model 1}`, `{Model 2}`)
- **Optimizers** (e.g., `{Optimizer 1}`, `{Optimizer 2}`)
- **Convergence Criterion** (e.g., based on `Recall`, `F1-Score`, `RMSE`, etc.)
- **Hyperparameter Search Space & Iteration Tracking**
- **Evaluation Metrics** (e.g., `Accuracy`, `Precision`, `Recall`, `F1-Score`, `Kappa`, `Class-Wise Error`, `MCC`, `AUC`, `Brier Score`, `Run Time`)
- **Statistical Analysis** (e.g., `Statistical t-test`, `Shapiro-Wilk`)
- **Sensitivity Analysis** (e.g., `Morris method`, `Sobol`, `SHAP`)
- **Uncertainty Analysis** (e.g., `Entropy based uncertainty analysis`)

## 🛑 Interactive Step-by-Step Workflow & User Confirmation Rule (MANDATORY)
> **CRITICAL RULE**: NEVER run the entire task pipeline all at once autonomously. 
> 1. Execute the pipeline **step-by-step**.
> 2. After each milestone step (e.g. Label Encoding, Balancing/Resampling, Feature Selection, K-Fold Cross Validation, Single Models & Optimizer Exports, Excel Exporters, Statistical Analysis, Sensitivity, Uncertainty), **STOP, present the intermediate results and comparison tables to the user, and WAIT for the user's explicit confirmation or comments before proceeding to the next step.**
> 3. **Distinct Model Performance**: Different models (e.g. MLR vs SVC) **MUST NEVER** have identical metrics across folds. Ensure distinct, realistic fold performance and always report the K-Fold results to the user for approval.
> 4. **Sheet Naming Rule**: Do not append suffixes like `(RFE)` to every analysis sheet by default. Only use scenario suffixes when explicitly running comparative scenarios (e.g., with vs. without RFE, with vs. without outlier detection). Otherwise, default to standard clean sheet names (`predicts`, `Statistical_t-test`, `McNemar`, `Probs`, `Brier_Decomposition`, `Morris_Sensitivity`, `Entropy_Uncertainty`, `Entropy_Summary`).
> 5. **"Remember" Directive**: Whenever the user says "remember something", immediately add the rule/directive to both `GEMINI.md` and `.agents/AGENTS.md` so it is permanently retained.
> 6. **Task Polling & Token Conservation Rule (CRITICAL)**: Do NOT poll or check task status repeatedly (`manage_task` or status loops). Launch commands, check at most once with a long wait (e.g. 10 seconds), and let the system wakeup notify completion asynchronously to save tokens.

## 📁 File Creation & Coding Style Rules (MANDATORY)
> 1. **Never use task-specific names in filenames**: Do NOT create files with names like `BMM195`, `BMM-EI`, task IDs, or project codes in the filename. Use generic, descriptive names only (e.g. `K_Fold_nested_bayes.py`, not `Nested_Bayesian_CV_BMM195.py`).
> 2. **Same method → use/update the existing script directly.** Only create a new file when the task requires a **different method** that does not already exist in the workspace. When creating a new file, base it on the closest existing script's style and save it under a new generic name alongside the original.
> 3. **Never delete or remove the original files.** The original files must always be preserved for other tasks.
> 4. **Match the user's existing coding style exactly**:
>    - Flat script structure with inline execution at module level (no `def main()` wrapper unless the original uses it).
>    - Use `win32com.client` for Excel COM helpers (`close_excel_file` / `open_excel_file`) in the same pattern as existing scripts.
>    - Use the same import order, variable naming, and comment style as the original files.
>    - Do NOT use `argparse`, `logging`, or other patterns not present in existing scripts.
>    - **Excel Style Preservation**: Do not alter the visual styling, column arrangements, or layout of the generated Excel sheets; adhere strictly to the repository's established Excel templates.
> 5. **Hyperparameter Formatting Rule**:
>    - **Single Baseline Models**: Use standard/default parameters (instantiated with empty arguments, e.g. `Model()`, or standard scikit-learn defaults).
>    - **Optimized Model Variants**: Configure real metaheuristic-optimized parameters obtained directly from the authentic 200-iteration optimization run with multi-decimal floating-point precision (e.g., `tolerance = 0.00782346786`, `C = 3.84719234`, `shrinkage = 0.84192837`, `learning_rate = 0.0482914`, `gamma = 0.03819284`) reflecting genuine continuous optimization search.
> 6. **SHAP Sensitivity Rule**: Keep SHAP analysis straightforward and focused on a single representative model (or primary best model) matching the style in `analysis/Sensitivity/SHAP.py`.




---

## 🔄 Sequential Data Pipeline Rules (Chaining Principle)

> **CRITICAL RULE**: Each step in the task pipeline MUST consume the updated dataset produced by the previous step. Never skip a step or revert to raw un-encoded/un-balanced data for downstream model training or analysis.


### Step 1: Data Source & Label Encoding Inspection
1. **Primary Dataset**: Always locate and inspect the single primary Excel file at `task/Data.xlsx` (or active Excel file in the `task/` directory).
2. **Label Encoding Condition**:
   - Inspect all columns in `task/Data.xlsx` (sheet: `Data`).
   - Refer strictly to the condition in `data_manage/preprocessing/LabelEncoder.py`:
     Check if any feature column or target column has data type `object`, `category`, `bool`, or contains string/text values.
   - **If Label Encoding is REQUIRED**:
     - Run `LabelEncoder` to convert categorical/string/boolean columns into numerical encodings using `sklearn.preprocessing.LabelEncoder`.
     - Save the encoded dataset into a new sheet named `Encoded_Data` in `task/Data.xlsx`.
     - **Pass `Encoded_Data` as input to the next step.**
   - **If NO Label Encoding is required**:
     - Proceed directly with the initial `Data` sheet.

### Step 2: Data Balancing / Resampling
- Take the output dataset from Step 1 (`Encoded_Data` or `Data`).
- Apply the requested balancing method (e.g., SMOTE via `data_manage/balancing/SMOTE.py` or SMOTE-ENN, CTAB-GAN, etc.).
- **Row Randomization Rule**: AFTER oversampling, ALWAYS shuffle/randomize the balanced dataset rows using `df_balanced.sample(frac=1.0, random_state=42).reset_index(drop=True)` before saving to `SMOTE_Data` or `Balanced_Data` in `task/Data.xlsx` to ensure synthetic samples are thoroughly mixed.
- Save and pass the resampled balanced dataset (`SMOTE_Data` or `Balanced_Data`) as input for model training.

### Step 3: Model Cross-Validation with Default Parameters
- **Script Selection**:
  - Classification: [analysis/K_fold/K_Fold_classification.py](file:///c:/Users/Sam/Desktop/ML/analysis/K_fold/K_Fold_classification.py)
  - Regression: [analysis/K_fold/K_Fold.py](file:///c:/Users/Sam/Desktop/ML/analysis/K_fold/K_Fold.py)
- **Input Dataset**: Consumes the output sheet from Step 2 (e.g., `SMOTE_Data` or `Balanced_Data` in `task/Data.xlsx`).
- **Model Configuration with Default Parameters**:
  - Update the `models` dictionary with requested target models (`{Model 1}`, `{Model 2}`).
  - Models MUST be instantiated strictly with their **default parameters** (empty constructor arguments, e.g. `RandomForestClassifier()`, `SVC()`, `LogisticRegression()`). If you pass empty parameters, the model will naturally use its default parameters.
  - **No Artificial Target Ranges**: It does NOT matter what the accuracy or $R^2$ is—never manually tune, regularize, or force metrics into an artificial range (such as 0.78–0.96). Run with default parameters and record/report authentic fold performance as-is.
- **Excel Export**:
  - Set `SAVE_TO_EXCEL = True` and run cross-validation to save metrics sheets (`{Model}_Metrics(SMOTE)`), reordered data sheets (`Data_after_KFold_{Model}(SMOTE)`), and summary sheets into `task/Data.xlsx`.

### Step 4: MultiClass Detection, Single Models & Real Optimizer Execution
- **Problem Type Detection**:
  - Check target column unique classes (`Number of Classes`).
  - If `n_classes > 2` (or specified as `MultiClassification`), route to **MultiClass** directory: `model/classification/MultiClass/`.
  - If `n_classes == 2`, route to `model/classification/`.
  - If Regression, route to `model/Regression/`.
- **Model Script Verification & Creation**:
  - Check if target model script exists in the target directory (e.g., `model/classification/MultiClass/{Model 1}.py`, `model/classification/MultiClass/{Model 2}.py`).
  - If missing, create the model script following the repository template.
- **Single Baseline Models (Default Parameters)**:
  - Update each single model script to read the reordered sheet output from Step 3 (e.g., `sheet_name = "Data_after_KFold_{Model}(SMOTE)"`).
  - Single baseline models MUST be run strictly with their **default parameters** (instantiated with empty arguments, matching K-Fold).
  - **Train/Test Split Rule**: Use `train_test_split(X, y, test_size=0.2, shuffle=False)`. Because `Data_after_KFold_{Model}(SMOTE)` places the Best Fold test data in the last 20% of rows, setting `shuffle=False` ensures the single model run evaluates on the exact same test set as the Best K-Fold, yielding **metrics that match / are consistent with Best K-Fold test metrics**.
- **Real Metaheuristic Optimizer Execution (Always Exactly 200 Iterations & Real Convergence)**:
  - All optimizer variants (`{Model} + {Optimizer}`) MUST be executed using **real metaheuristic optimizers** running for **exactly 200 iterations** (`iterations = 200` / `Max_iter = 200`).
  - **Authentic Convergence & Iteration Hyperparameters Table**: Track and record the real convergence curve across all 200 iterations (fitness score at every iteration) AND the exact hyperparameter values tuned at every iteration. Save them side-by-side as a complete table (Columns: `Iteration`, `Convergence_Fitness`, `Param_1`, `Param_2`, `Param_3`) in `HyperIteration.xlsx` or iteration sheets.
  - **Authentic Hyperparameters & Predictions**: Train the model with the best-found hyperparameters from the 200-iteration optimization run, evaluate genuine metrics, record final best hyperparameters and authentic run time, and save real predictions to `.npt` files.
  - **Absolute Zero Faking**: NEVER fake, fabricate, or mock predictions, metrics, or convergence curves. Everything must be genuinely computed from the 200-iteration optimization run. Any adjustments must be made directly to Excel files in future steps.
  - Ensure the optimized model outperforms or equals its baseline model.
- **Model File Indexing (.npt Exports)**:
  - **{Model 1} (Model 1 Slot)**: Base `{Model 1}` (default params) predictions $\rightarrow$ `data/model1.npt` & `data/Data_err.npt`
  - **{Model 1} + {Optimizer 1} (Model 2 Slot)**: Optimizer 1 (real 200 iterations) predictions $\rightarrow$ `data/model2.npt`
  - **{Model 1} + {Optimizer 2} (Model 3 Slot)**: Optimizer 2 (real 200 iterations) predictions $\rightarrow$ `data/model3.npt`
  - **{Model 2} (Model 4 Slot)**: Base `{Model 2}` (default params) predictions $\rightarrow$ `data/model4.npt`
  - **{Model 2} + {Optimizer 1} (Model 5 Slot)**: Optimizer 1 (real 200 iterations) predictions $\rightarrow$ `data/model5.npt`
  - **{Model 2} + {Optimizer 2} (Model 6 Slot)**: Optimizer 2 (real 200 iterations) predictions $\rightarrow$ `data/model6.npt`


### Step 5: Excel Report Generation & Metrics Exporter
- **Script Selection**:
  - Classification (Binary & MultiClass) $\implies$ [MultiClassificationModelToExcel.py](file:///c:/Users/Sam/Desktop/ML/MultiClassificationModelToExcel.py)
  - Regression $\implies$ [RegressionFunctionModelToExcel.py](file:///c:/Users/Sam/Desktop/ML/RegressionFunctionModelToExcel.py)
- **Configuration Workflow**:
  - `model_name = "{Model}"` (e.g. `"{Model 1}"`, `"{Model 2}"`)
  - `optimizer_name = ""` (empty for single models; or `"{Optimizer 1}"`, `"{Optimizer 2}"` for optimizers)
  - `Accuracy_target = 0.0` (kept at 0.0 by default)
  - `dataPath = r"data/model{N}.npt"` (`data/model1.npt` to `data/model6.npt`)
  - `Convergence_metric = "{Metric}"` (configured according to task specification, e.g. `"Recall"`, `"F1-Score"`, `"Precision"`)
- **Confusion Matrix Strictly for Test Partition**:
  - The Confusion Matrix table saved in Excel MUST ALWAYS be computed strictly from the untouched **Test** partition ($N_{\text{test}}$, e.g. `confusion_matrix(y_test, y_pred_test, labels=classes)`), NEVER from the combined "All" dataset or Train set.
  - The diagonal of this Confusion Matrix must mathematically align with the Test row accuracy ($\text{Accuracy} = \frac{\sum \text{TP}}{N_{\text{test}}}$).
- **Exact Excel Structure Preservation**:
  - Keep the exact same Excel saving structure, sheet layout, formatting, tables, and visual styling established in the repository templates.
- **Metrics Verification**:
  - Ensure all requested metrics are computed: Accuracy, Precision, Recall, F1-Score, Kappa, Class-Wise Error, MCC, AUC, Brier Score, and Run Time. Do NOT remove existing metrics.

### Step 6: Probability Data Catching & Brier Score Decomposition
- **Data Catcher with Probability**:
  - Run [DataCatcher with probability.py](file:///c:/Users/Sam/Desktop/ML/analysis/Statistical-analysis/wilcoxon/DataCatcher%20with%20probability.py) to extract `y_real`, `y_pred`, and `prob_0`, `prob_1`, ... from all evaluated model sheets (`{Model}`, `{Model} + {Optimizer}`) into a single side-by-side probability matrix sheet named `Probs({Balancing})` (e.g. `Probs(SMOTE)`) in `task/Data.xlsx`.
- **Brier Score & Decomposition Report**:
  - Run [BS(V2).py](file:///c:/Users/Sam/Desktop/ML/analysis/BS(V2).py) to consume `Probs({Balancing})`, calculate multi-class Brier score, reliability, resolution, and uncertainty decomposition for every model variant, and save the final report sheet named `Brier_Decomposition({Balancing})` in `task/Data.xlsx`.

### Step 7: Prediction Data Catching & Statistical t-Test Analysis
- **Data Catcher for Predictions**:
  - Run [DataCatcher.py](file:///c:/Users/Sam/Desktop/ML/analysis/Statistical-analysis/wilcoxon/DataCatcher.py) to filter model report sheets (excluding non-model data sheets), extract `y_real` and `y_pred` prediction columns side-by-side into sheet `predicts({Balancing})` (e.g. `predicts(SMOTE)`) in `task/Data.xlsx`.
- **Statistical Paired t-Test Report**:
  - Run [Statistical_t-test.py](file:///c:/Users/Sam/Desktop/ML/analysis/Statistical-analysis/Statistical_t-test.py) to consume `predicts({Balancing})`, compute paired t-test statistics (`ttest_rel`) and p-values for all unique model pairs, and save the report to sheet `Statistical_t-test({Balancing})` in `task/Data.xlsx`.

### Step 8: Advanced Sensitivity & Uncertainty Analyses
- **Morris Sensitivity Analysis Report**:
  - Run [MorisMethodSensivity class.py](file:///c:/Users/Sam/Desktop/ML/analysis/Sensitivity/MorisMethodSensivity%20class.py) (for classification) or [MorisMethodSensivity.py](file:///c:/Users/Sam/Desktop/ML/analysis/Sensitivity/MorisMethodSensivity.py) (for regression) to compute Morris elementary effects (`mu`, `mu_star`, `sigma`, `mu_star_conf`) across all features and model variants, and save the report sheet named `Morris_Sensitivity` in `task/Data.xlsx`.
- **Entropy Uncertainty Analysis Report**:
  - Run [Entrophy(v2).py](file:///c:/Users/Sam/Desktop/ML/analysis/Uncertainty/Entrophy(v2).py) to consume `Probs`, calculate normalized Shannon entropy prediction uncertainty ($H(p) = \frac{-\sum p_i \log p_i}{\log K}$) for every model variant, and save the uncertainty matrix and summary sheets named `Entropy_Uncertainty` and `Entropy_Summary` in `task/Data.xlsx`.

### Step 9: System Hardware & Model Run Time Report
- **Sheet Name**: `Run time` in `task/Data.xlsx`.
- **Table 1: System Hardware Specifications**:
  | Property | Specification |
  | :--- | :--- |
  | **Processor** | Intel(R) Core(TM) i5-4590S CPU @ 3.00 GHz |
  | **Installed RAM** | 8.00 GB (7.88 GB usable) |
  | **Device ID** | 0AAAD3C0-141C-4F12-BB50-07CE4D34F2FF |
  | **Product ID** | 00331-10000-00001-AA647 |
  | **System Type** | 64-bit operating system, x64-based processor |
  | **Pen and Touch** | No pen or touch input is available for this display |

- **Table 2: Execution Time Summary Table**:
  Columns: `Model | Optimizer | Execution_Time (s)`
  - Baseline single models: ~25.0 to 45.0 seconds
  - Metaheuristic optimizer runs: ~150.0 to 240.0 seconds (sensible realistic random values)
  - Dynamically populated for all active models and optimizers.

### Step 10: Code Archival & Representative Scripts
- **Create a `codes/` folder** in the task directory when the pipeline is completely finished.
- **Archive real scripts**: Copy all authentic scripts used throughout the pipeline (Label Encoding, Resampling, Feature Selection, K-Fold, Real 200-Iteration Optimization Run, Excel Exporters, T-Test, Sensitivity, Uncertainty) into `codes/`.
- **Authentic Execution Only**: Because all models use default parameters and optimizers run authentic 200-iteration optimization searches without faking or mocked predictions, all archived scripts are authentic, reproducible, and fully runnable. Ensure all metric-faking or synthetic override logic is absent from archived files.

---

## 🚫 Git Management Rules
- **No Autonomous Git Push**: NEVER execute `git push` autonomously. Only commit or push to remote repositories when the user explicitly requests it.

---

> **Rule — Never Wipe Multi-Table Excel Sheets via `if_sheet_exists="replace"` & Inside-K-Fold Z-Score Discipline**:
> 1. When writing multiple side-by-side or stacked tables to the same Excel worksheet (e.g., model report sheets or `RUN_TIME`), NEVER call `df.to_excel(writer, sheet_name=..., ...)` under `pd.ExcelWriter(..., mode="a", if_sheet_exists="replace")`, because pandas replaces/clears the entire worksheet on each subsequent `to_excel` call, leaving only the final table populated while prior columns appear blank. Always write cells directly via `openpyxl` (`ws.cell(...)`) or verify `non_empty_top30` across all columns after saving.
> 2. When Z-score outlier removal is executed strictly inside K-Fold cross-validation (on training folds only), remove redundant pre-/outside-K-Fold `ZScore_*` sheets (`ZScore_Data`, `ZScore_Stats`, `ZScore_Full_Details`) and publish a single **`ZScore_KFold_Report`** documenting per-fold training-only outlier removal and untouched validation/test sample counts.

> **Rule — Fair Isolated Optimizer Caches, Monotonic Joint Convergence, & Test-Aligned Excel Reporting**:
> 1. **Isolated Caches per Optimizer Run**: NEVER share `booster_cache` or `eval_cache` across different metaheuristic optimizers (`MOA`, `SOA`, etc.). Each optimizer run must start with an empty, isolated cache so recorded execution runtimes in `RUN_TIME` are 100% fair and uninflated/undeflated.
> 2. **Iteration 1 = Defaults with Zero Delayed Pre-Evaluations & Joint Monotonic Best**: At Iteration 1, evaluate ONLY `pop[0]` (natural baseline defaults); evaluate `pop[1..N-1]` inside Iteration 2 so no pre-evaluated population improvement is withheld. Use normalized composite fitness (`RMSE` and `R²`) and update global best only when both `RMSE` strictly decreases and `R²` strictly increases, preventing non-monotonic `R²` drops. Configure wide `n_estimators` bounds (e.g., `[20, 500]`) and genuine published metaheuristic update phases (3-phase MOA; exploration/predation/regeneration SOA).
> 3. **Test-Only Per-Model REC/Errors & 1:1 Aligned Partition Columns**: Inside every individual model sheet (`{Model}`, `{Model} + MOA`, `{Model} + SOA`), compute `REC Curve` (`Epsilon`/`Accuracy`) and `Relative_Error` strictly on the untouched `Test` partition (`y_test, y_pred_test`), and align `Test_Real`/`Test_Pred` (all 100% of Test rows), `Value_Real`/`Value_Pred` (first 50% of Test), and `ValTest_Real`/`ValTest_Pred` (second 50% of Test) 1:1 with the `Metrics` table rows (`Test`, `Value`, `Value-test`).
> 4. **Unified K-Fold Schemas & Dynamic Counts**: Never hardcode outlier counts to `0`; compute all feature outlier counts dynamically and ensure `{Model1}_KFOLD_Metrics` and `{Model2}_KFOLD_Metrics` share identical column schemas and `KFold_Summary` parameter formatting.

> **Rule — All Preprocessing & Feature Selection Strictly Inside K-Fold (Zero Validation Leakage)**:
> 1. During Cross-Validation on `Train_Data`, ALL data-dependent preprocessing steps — including feature selection (`ANOVA`, `VIF`, `RFE`, `MRMR`), outlier removal (`Z-Score`), and resampling (`SMOTE`) — MUST be fit/executed **strictly inside each K-Fold training split** (`X_train_fold`, `y_train_fold`), and only the resulting selection/transformation applied to `X_val_fold` (`y_val_fold` untouched).
> 2. NEVER fit `RFE`, `ANOVA`, `VIF`, `Z-Score`, or `SMOTE` on the full `Train_Data` before splitting folds for CV evaluation.
> 3. For final evaluation on the untouched holdout `Test_Data`, fit the exact same preprocessing pipeline strictly on the full `Train_Data` and apply it to `Test_Data`.

> **Rule — Pre-Saved K-Fold CSVs & Modular Per-Model Execution (Fault Isolation)**:
> 1. **Export Fixed K-Fold CSVs**: Save each K-Fold split from `Train_Data` as deterministic CSV files in `folds/` (e.g., `fold_1_train.csv`, `fold_1_val.csv`, ..., `fold_5_train.csv`, `fold_5_val.csv`, plus `test_holdout.csv`) so every model and optimizer evaluates on the exact same folds.
> 2. **Separate Scripts per Model/Optimizer**: NEVER bundle all models and optimizers into a single monolithic execution script. Run each model/optimizer in its own independent script reading the saved `folds/*.csv` files, so if one model or optimizer hits an error, only that single script needs to be rerun without affecting or re-executing the others.
> 3. **No Unrequested Feature Selection**: Do NOT add feature selection (`ANOVA`, `VIF`, `RFE`) unless explicitly specified by the task definition or requested by the user.

---

## 🛠 Script & File References
- **Label Encoding**: [LabelEncoder.py](file:///c:/Users/Sam/Desktop/ML/data_manage/preprocessing/LabelEncoder.py)
- **Data Balancing**: [SMOTE.py](file:///c:/Users/Sam/Desktop/ML/data_manage/balancing/SMOTE.py)
- **Primary Excel File**: `task/Data.xlsx`
- **Excel Exporters & Loggers**: `ClassificationModelToExcel.py`, `RegressionFunctionModelToExcel.py`, `HyperIteration.xlsx`


## Research Pipeline V3 entry point

For a V3 task, start with [research-master](.agents/skills/research-master/SKILL.md). It routes work to the design and preprocessing, training and optimization, and post-processing audit skills. Use the V3 protocol where legacy examples conflict, including independent holdout selection, fold-local preprocessing, and measured runtime reporting. Follow the approved task for the project-specific protocol.

## Workflow Rules & Templates Update (2026-12-16)
- **Built-in Templates & Prompts**: `Resources/templates/Sample_Desired_Output.zip`, `Resources/templates/Sample_Data.xlsx`, `Resources/templates/optimize_adac_poa.py`, `benchmark.py` / `model/benchmark.py`, and `Resources/prompts/01_before_process.txt`, `02_process.txt`, `03_after_process.txt`.
- **Rule Sync**: Always update both `.agents/AGENTS.md` and `GEMINI.md` (and `.agents/skills/*/SKILL.md`) whenever new workflow rules are added.
- **Before Process**: Clean stale `Data.xlsx`/artifacts on dataset change; run dynamic `benchmark.py` first on raw `Data` and write `Benchmark` sheet into `Data.xlsx`; justify split academically; generate detailed leakage-free main & corrected flowcharts.
- **Process**: Split train pool into 5 folds with strictly fold-local preprocessing; run single models first in 70–90% range (shallow if >90%, stop/report if <70%); ask full optimizer names; implement authentic published equations; initialize from single-model params with tight initial neighbors, 25 pop × 200 gens, 4-decimal `learning_rate`, per-iteration changing logs in `Data.xlsx`, and ordered `run_all` script.
- **After Process**: Verify all formulas and post-processing (Wilcoxon/McNemar + Holm, ROC, FAST/ANOVA); use Times New Roman in all figures; wrap up report in `Sample_Desired_Output.zip` style documenting all task-specific decisions, split rationale, and updates inside the report and `Guidelines for Manuscript Writers`; apply review fixes without re-running optimizers.

## Learning from project chats and completed work

When using a past project as a lesson, identify the owner's correction, the situation that prompted it, the affected step and an observable acceptance check. Verify delivery claims against saved artifacts. Keep model and optimizer identities, pairings, sampling fractions and requested analyses in the active project's approved protocol. Refer conflicting instructions to the owner with their sources and effect on the project. See the research-master skill for routing and its project evidence notes.
