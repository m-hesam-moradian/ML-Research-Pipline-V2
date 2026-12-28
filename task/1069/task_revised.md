# Revised Leakage-Free Task Protocol (`Project 1069`)

- **Dataset:** Real UAVIDS-2025 CSV (`122,171` rows × `23` columns, `0` missing, `0` exact duplicates)
- **Target:** `Qos Status` (5-class MultiClass: `Normal Traffic`, `Blackhole Attack`, `Wormhole Attack`, `Sybil Attack`, `Flooding Attack`)
- **Excluded Columns (`4`):** `FlowID` (unique row ID), `SrcAddr` & `DstAddr` (IP/topology metadata; ~29–31% class-exclusive IPs), `Protocol` (constant `'UDP'`)
- **Predictors (`18` numeric):** `FlowDuration/s`, `SrcPort`, `DstPort`, `TxPackets`, `RxPackets`, `LostPackets`, `TxBytes`, `RxBytes`, `TxPacketRate/s`, `RxPacketRate/s`, `TxByteRate/s`, `RxByteRate/s`, `MeanDelay/s`, `MeanJitter/s`, `Throughput/Kbps`, `MeanPacketSize`, `PacketDropRate`, `AverageHopCount`
- **Outer Split (Locked First):** Stratified 80/20 holdout on `Qos Status` (`seed=42`):
  - Full Development / Train Pool (80%): `97,736` rows
  - Locked Holdout Test Set (20%): `24,435` rows (strictly untouched until Step 5 single-pass evaluation)
- **Heavy-Dataset Tuning Subsample (`N_dev > 30,000`):** 10% Stratified Tuning Subsample (`9,774` rows) drawn strictly inside the `97,736`-row dev pool for 5-fold CV and metaheuristic optimization, followed by one-time refit on 100% of the `97,736`-row dev pool in Step 5
- **Preprocessing Scope:** Strictly **fold-local** inside each training fold (no global oversampling or global VIF before splitting). Since all 18 predictors are numeric, standard SMOTE (not SMOTE-ENC) is documented if balancing is evaluated; note classes are nearly balanced (`16.1%–21.4%`).
- **Active Models (Step 1 Approved):** `MLR` and `ADAC` (original-first eligible pair; `ETC` disqualified at `Train F1 = 1.0`, `LGBC` unavailable because `lightgbm` is not installed, `GPC` infeasible at `O(N³)` scale). *(Owner may also expand to 6-model CV pool `[MLR, ADAC, LDA, SGB, HGBC, GBC]` before Step 3.)*
- **Optimizers:** Makeup Artist Optimization Algorithm (`MAOA`) and Spotted Deer Optimization Algorithm (`SDOA`), authentic `N=25, T=200` iterations, valid bounded integer/continuous hyperparameters only
- **Metrics & Post-Processing:** Accuracy, Macro Precision, Macro Recall, Macro F1, Kappa, Class-Wise Error, MCC, OvR AUC, Brier Score, measured Run Time, McNemar Test, SHAP sensitivity + dependence plots, Entropy-based uncertainty analysis
