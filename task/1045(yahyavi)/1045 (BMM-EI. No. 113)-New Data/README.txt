README — BMM113 | CAISO 2024 HOURLY CURTAILMENT DATASET
======================================================

1. PURPOSE AND DATA SOURCE
--------------------------
This dataset was prepared for binary classification of wind and/or solar
power curtailment occurrence within the California Independent System
Operator (CAISO) balancing area. The primary modeling dataset uses an
hourly temporal resolution. The observations originate from real CAISO
reports; no synthetic observations or target values were generated.

Data provider: California Independent System Operator (CAISO)
Dataset: Production and Curtailments Data — 2024
Original file: production-and-curtailments-data-2024.xlsx
Source page: https://www.caiso.com/library/production-curtailments-data
Source file: https://www.caiso.com/documents/production-and-curtailments-data-2024.xlsx
Prepared workbook: BMM113_CAISO_Hourly_Final.xlsx
Reproducibility script: BMM113_CAISO_Benchmark.py
Coverage: January 1–December 31, 2024 (CAISO local calendar time).

The original workbook contains three worksheets:

  Read_me      : description of the original CAISO data.
  Production   : 105,408 observations at five-minute intervals, with
                 electricity supply and demand variables.
  Curtailments : 51,857 records describing wind and/or solar curtailment
                 events, with the reason for curtailment.

According to the source documentation, all power measurements are in
megawatts (MW). The Curtailments worksheet lists intervals with observed
curtailment only. The reported curtailed quantities are not included in
the production quantities. CAISO provides the raw data as-is, rather
than as operational- or settlement-quality data.

2. RECONCILING THE ORIGINAL WORKSHEETS
-------------------------------------
The Production and Curtailments worksheets cannot be matched by row
number because they do not have the same number of records. Production
contains all reported five-minute periods, whereas Curtailments contains
only events, potentially with multiple records for a single period.

The following steps were applied:

a. A calendar day was extracted from the Date column in each worksheet.
   The time component already present within Date was not used as the
   matching key. Both worksheets were joined using the composite key:

       K = (calendar day, Hour, Interval)

   Hour is the original CAISO hour number (1–24). Interval is the
   five-minute position within the hour (1–12).

b. A unique interval-start timestamp was reconstructed as follows:

       Timestamp = Day + (Hour - 1) hours + 5*(Interval - 1) minutes

   For example, Hour = 11 and Interval = 1 correspond to 10:00;
   Hour = 11 and Interval = 11 correspond to 10:50 on the given day.
   All timestamps are treated as local market time, not UTC.

c. Missing Wind Curtailment or Solar Curtailment values in individual
   event rows were treated as zero for the unreported technology.
   Each event row had at least one reported quantity, and the reported
   quantities were nonnegative.

d. Multiple entries with the same composite key were aggregated by
   summation, separately for wind and solar. Both Local and System
   curtailment reasons were included, rather than counted as separate
   modeling samples.

       WindCurtailment(K)  = sum of wind curtailed MW for key K
       SolarCurtailment(K) = sum of solar curtailed MW for key K
       TotalCurtailment(K) = WindCurtailment(K) + SolarCurtailment(K)

   The 51,857 event records corresponded to 41,999 distinct keys.
   Therefore, 9,858 additional event rows were consolidated through
   the aggregation. Summation, rather than averaging, preserves the
   reported total curtailment associated with a given interval.

e. A left join was performed with Production as the primary table and
   the aggregated curtailment table as the secondary table. For each
   production interval without a matching event, the wind, solar and
   total curtailment amounts were set to zero. This is consistent with
   the source documentation that only observed curtailment intervals
   are listed in the Curtailments worksheet. No curtailment key remained
   unmatched against the usable Production table.

3. DAYLIGHT-SAVING TIME AND DATA QUALITY
---------------------------------------
A duplicate-key check identified 12 repeated five-minute keys on
November 3, 2024, associated with the autumn daylight-saving time
transition. These corresponded to 24 production rows representing
both instances of the repeated 01:00–01:55 local hour.

The composite key did not contain a DST fold identifier that could
unambiguously distinguish the two instances. Both instances of each
repeated key were therefore excluded, rather than selecting a record
arbitrarily or duplicating a curtailment label across the repeated hour.
No curtailment event key was lost through this exclusion.

After excluding these 24 records, 105,384 unique usable five-minute
production records remained. All eight selected physical predictors
were complete; no additional observations were removed due to missing
predictor values.

The spring daylight-saving transition also means that March 10, 2024,
02:00 is absent from the source local-time series. The final hourly
dataset has two absent nominal hourly timestamps:

  2024-03-10 02:00 — spring transition (not present in the source).
  2024-11-03 01:00 — ambiguous repeated hour (both instances excluded).

No interpolation or synthetic observations were used to fill these
time gaps.

4. CONSTRUCTION OF THE BINARY TARGET
------------------------------------
The original CAISO workbook does not supply a binary classification
label. A target was derived from the recorded physical curtailment
quantities and named "Curtailment Risk" in the modeling workbook.

For a five-minute interval i:

    C_i = WindCurtailment_i + SolarCurtailment_i    [MW]

    y_i = 1, if C_i > 0
    y_i = 0, if C_i = 0

Interpretation:
  Class 0 — No wind or solar curtailment was recorded in the interval.
  Class 1 — Positive wind and/or solar curtailment was recorded.

The target represents observed occurrence, not curtailment magnitude,
a continuous risk score, or an externally supplied risk probability.
The label is an empirical proxy for curtailment risk and should not be
presented as mathematically identical to a previous dataset's target.

5. CONVERSION FROM FIVE-MINUTE TO HOURLY RESOLUTION
--------------------------------------------------
The reconstructed interval-start timestamps were rounded down to the
beginning of their containing hour. Thus, for example, the intervals
10:00, 10:05, ..., 10:55 on the same calendar day form the hour labeled
10:00.

Only hours with all 12 distinct five-minute observations were retained.
After the preceding cleaning steps, there were no additional incomplete
hour groups requiring removal.

5.1. Physical input variables

Each physical variable is a power measurement in MW. The hourly value
was computed using the arithmetic mean of the 12 five-minute values:

    X_h = (1/12) * sum[i=1..12](X_h,i)

This formula was applied separately to Load, Solar, Wind, Renewables,
Nuclear, Large Hydro, Imports and Thermal. Equal-duration observations
justify the arithmetic mean. Hourly predictors retain their original
power unit (MW); the sums of the MW readings were not used as the hourly
power values.

5.2. Hourly classification target

An hour was labeled positive if at least one of its constituent
five-minute intervals had recorded positive curtailment:

    Y_h = max(y_h,1, y_h,2, ..., y_h,12)

Equivalently:

    Y_h = 1, if sum[i=1..12](C_h,i) > 0
    Y_h = 0, otherwise

Thus, an hour with a single five-minute curtailment event is assigned
Class 1, and an hour with no registered curtailment during any of its
12 intervals is assigned Class 0. The label is not averaged, rounded,
or determined by the majority of five-minute labels.

5.3. Hourly curtailment energy (audit only)

For checking the target independently, the wind and solar curtailed
energy amounts were calculated as:

    E_wind,h  = sum[i=1..12](WindCurtailment_h,i * 5/60)
    E_solar,h = sum[i=1..12](SolarCurtailment_h,i * 5/60)
    E_total,h = E_wind,h + E_solar,h

Each energy value is in MWh because a five-minute interval represents
1/12 of an hour. These audit quantities are not predictors.

Real example from the final workbook:
  2024-01-01 10:00 — wind energy curtailed = 0 MWh;
                    solar energy curtailed = 2.548777 MWh (rounded);
                    final hourly label = 1.

6. FINAL MODELING VARIABLES
---------------------------
The primary Data worksheet contains 8,782 hourly observations,
11 input features, one binary target and two metadata columns.

Physical predictors (hourly average MW):
  1. Load          — actual electricity demand.
  2. Solar         — actual solar electricity production.
  3. Wind          — actual wind electricity production.
  4. Renewables    — total renewable production, including solar, wind,
                     biomass, biogas, geothermal and small hydropower.
  5. Nuclear       — nuclear electricity production.
  6. Large Hydro   — large hydropower production.
  7. Imports       — net actual interchange into the CAISO area.
  8. Thermal       — thermal production excluding nuclear and geothermal.

Calendar predictors (derived from the hourly timestamp):
  9. Month         — 1 to 12.
 10. Day of Week   — Monday = 0, ..., Sunday = 6.
 11. Hour of Day   — 0 to 23, corresponding to the hour-start timestamp.

Output:
  Curtailment Risk — integer 0 or 1.

Metadata (NOT model inputs):
  Timestamp       — local date and hour at the beginning of each hour.
  Partition       — chronological Train/Test assignment.

The following source variables were intentionally excluded from the
model-ready input set:
  - Wind Curtailment, Solar Curtailment and their totals, because
    they directly determine the target.
  - Reason (Local/System), because it is available in the event
    worksheet and reveals occurrence-related information.
  - Net Load, Generation and Load Less (Generation+Imports), because
    they are derived from original supply and demand quantities and
    may introduce unnecessary redundancy.

Renewables includes Solar and Wind, so some remaining predictor
dependence is expected. VIF and feature-selection analyses may be
appropriate at the subsequent modeling stage; they were not used to
remove predictors when producing this initial dataset.

7. SAMPLE ACCOUNTING AND CLASS DISTRIBUTION
-------------------------------------------
Source Production rows                          105,408
Source Curtailments rows                         51,857
Distinct curtailment keys                        41,999
Additional curtailment rows consolidated           9,858
Ambiguous five-minute production rows removed         24
Rows removed due to missing selected predictors       0
Final usable five-minute rows                   105,384
  Class 0                                        63,385
  Class 1                                        41,999

Final hourly rows = 105,384 / 12 = 8,782

Hourly classes:
  Class 0 = 4,612 (52.52%)
  Class 1 = 4,170 (47.48%)
  Total   = 8,782 (100.00%)

2024 is a leap year: the nominal calendar grid contains 366 * 24 =
8,784 different hour labels. The absence of the spring-transition hour
and the removal of the ambiguous autumn-transition hour account for
the difference between the nominal grid and the 8,782 retained hours.

8. CHRONOLOGICAL TRAIN/TEST PARTITION
------------------------------------
The workbook includes a fixed chronological holdout to support a
time-ordered assessment and prevent future observations from being
used to train models evaluated on earlier periods.

  Train: 2024-01-01 00:00 through 2024-10-18 23:00
  Test : 2024-10-19 00:00 through 2024-12-31 23:00

  Partition       N       Class 0    Class 1
  Train          7,007      3,453      3,554
  Test           1,775      1,159        616
  Total          8,782      4,612      4,170

The split is approximately 80:20; the shared date boundary was used
to preserve comparability across temporal resolutions. There was no
random shuffling, oversampling or undersampling. For subsequent work,
scaling, feature selection, imputation if needed, hyperparameter
optimization and any resampling should be fitted exclusively on
training data (within training folds where cross-validation is used).

9. USE OF THE DATA AND PRELIMINARY ANALYSIS
------------------------------------------
Two preliminary modeling scenarios were evaluated:

  Same interval: Use the physical measurements of hour h, together
  with its calendar features, to classify the label of hour h.
  This is contemporaneous classification and is not an ex-ante
  prediction of future curtailment.

  Next interval: Use physical measurements from hour h-1 and
  calendar features of hour h to forecast its label Y_h. A lag is
  valid only when exactly one hour separates consecutive timestamps.
  The first record and records immediately following the two time
  gaps were excluded in this scenario, giving 8,779 eligible samples
  (7,005 training; 1,774 testing). No previous target label was used
  as a predictor. The Data worksheet itself contains the same-interval
  variables, not the lagged next-interval features.

Pearson correlation and mutual information were calculated on training
observations. Descriptive full-data Pearson correlations are also
reported separately. The preliminary benchmark consists of Dummy,
Logistic Regression (LR), Quadratic Discriminant Analysis (QDA),
Random Forest (RF) and Histogram-based Gradient Boosting (HistGB)
models. These results are suitability diagnostics, not optimized
final model results or independent external validation.

10. CONTENTS OF THE FINAL WORKBOOK
----------------------------------
  Data                 — primary hourly modeling dataset.
  README               — summary of the source and processing protocol.
  Class_Distribution   — class counts by resolution, scenario and split.
  Pearson              — predictor–target correlations.
  Mutual_Information   — mutual information of individual predictors.
  Correlation_Matrices — training-set correlation matrices.
  Benchmark            — preliminary train/test performance metrics.
  Data_Quality         — source record reconciliation and quality checks.
  Hourly_Target_Audit  — hourly curtailed energy and corresponding target.

Only the 11 predictors and the Curtailment Risk label from Data should
be used as modeling variables. Timestamp and Partition identify
temporal order and splitting. The Hourly_Target_Audit sheet is provided
solely for traceability and target verification, not feature generation.

The documented transformation can be reproduced with:

    python BMM113_CAISO_Benchmark.py production-and-curtailments-data-2024.xlsx output_directory

The script reads the source data and produces results.json containing
the datasets, audit information, association statistics and benchmark
results. It does not directly export the formatted Excel workbook.


