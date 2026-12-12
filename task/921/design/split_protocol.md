# Approved partition design
The user confirmed row independence and availability of all inputs. Stratification preserves support for both classes in the 800-row development pool and 200-row holdout. The dataset provides no time or equipment identifier for validation across devices or future periods. The study estimates performance on comparable independent records.

The stable row_id starts at 1 for the first observation. Seed 42 controls the outer stratified shuffle and five inner stratified folds. Each training subset has 640 observations, each validation subset 160. Fit the maintenance encoder on each training subset only. Use its learned categories unchanged on validation rows. No synthetic samples or scaling. Reserve the outer holdout until the final design is locked.
