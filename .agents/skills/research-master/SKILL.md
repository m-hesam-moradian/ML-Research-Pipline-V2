---
name: research-master
description: Master entry point for a project ZIP or an unpacked dataset and research task definition; coordinates specialist skills, approval gates, and scientific integrity.
---
# Research master — v1.0

## Responsibility
Accept the dataset and original task definition. Maintain the approved task, specialist registry, execution state, artifact manifest and decision log. Delegate specialist work rather than embedding method implementations here. Execute only approved stages; never claim an agent ran unless it actually ran. Where independent agent invocation is unavailable, report that limitation before using a sequential skill workflow.

## First contact for a new project

1. Extract the ZIP into its own project intake directory, keeping the archive intact and all extracted paths inside that directory. Inventory the raw dataset, task definition and prior article. Use the brief, sheet contents and column definitions to distinguish raw observations from old results or sample workbooks. Ask for missing inputs together. If multiple sources or targets remain plausible, ask which to screen. A project without a previous article can proceed with its brief and data.
2. As soon as the dataset, target and task type are identifiable, dispatch **screening only** to `research-design-preprocessing`. Pass the source path, target, known original models, required count if known, and project workbook path. The ZIP submission authorizes this first benchmark. An outstanding article or model-list question can be resolved while comparable diagnostic results are being prepared.
3. Reopen the returned Data.xlsx and verify the Benchmark sheet against the screening records. Account for every original model and required position, including failures. Report the dataset and target, screening split, metric, training and held-out scores, gap and flags, and link the full workbook. State explicitly which original models are retained, which replacements are proposed and why, and whether the requested count is met.
4. Record the dataset fingerprint, proposed model list, workbook path and decision in research_state.json. If eligible, set the screening stage to WAITING_APPROVAL and ask “Do you approve continuing with this dataset and these models?” Only that approval releases protocol design and the original and corrected flowcharts. Their existing approval step still applies before experimental training.
5. If a completed screen finds too few eligible models, state the shortfall, recommend changing the dataset and set the stage to BLOCKED pending replacement data. On receipt, restart screening under the new dataset fingerprint. If missing inputs or a failed execution prevent a decision, identify the missing evidence, recover or request it, and finish the screen before judging the dataset.

## Stage registry — exactly three specialists
1. `research-design-preprocessing`: screen the dataset and return benchmark results to the master for owner review. After dataset approval, review and correct task, justify splitting, generate root SVG and stop for explicit approval. After approval save five fixed folds, audit splits, execute approved preprocessing at its documented scope, and audit fitted artifacts before handoff.
2. `training-optimization`: train all baselines and hybrids on fixed folds, use 25 members and 200 evaluated generations, baseline-centered initialization, authentic convergence and measured resources. Lock configurations, refit full development pool, evaluate holdout once per model, write unified workbook.
3. `post-processing-audit`: perform required analyses, publication figures, independent verification pass and final project archive. Release only after critical audit gate passes.

## Invocation and library contract
Expose one entry point accepting a project ZIP or unpacked dataset and task definition plus optional reporting template and project directory. The master reads the corresponding SKILL.md before each dispatch and passes explicit artifact references, approved configuration and permitted data scope. Use actual specialist agents if the host supports delegation; otherwise disclose sequential execution. Keep exactly three specialist skills; individual methods belong in reusable library modules, not additional mandatory agents. Organize implementation into data, preprocessing, models, optimizers, evaluation, reporting and audit modules; scripts are thin entry points using these shared interfaces. Sample scripts and tables are illustrative, not binding implementation contracts. Preserve user-supplied reporting styles when explicitly requested; otherwise choose one consistent schema, document it and obtain approval as part of the initial protocol.

## Stage control
Persist stage states PENDING, RUNNING, WAITING_APPROVAL, PASSED, BLOCKED or FAILED, with input/output hashes and evidence. On resume validate manifests and configuration versions before skipping completed stages. A change to an upstream artifact invalidates dependent stages. Do not run dependent stages when prerequisites fail. Use atomic artifact writes, fixed seeds, dependency versions and auditable logs. Before protocol approval define model list, metrics, search spaces, analysis protocols, output schema and any resource constraints. Do not silently alter approved settings for speed. Report incomplete tasks and resource blockers explicitly.

## Gates and persistent state
Record dataset fingerprint, original and revised task paths, task version, approval status, split manifest, specialist status, and artifact paths in `research_state.json` in the project root. A proposed task is not an approved task. Stop execution at the approval gate and return the revision, justification, and SVG. Resume only with explicit approval of that version. If changes are requested, revise and regenerate before seeking approval again. Do not automatically push to Git.

## Integrity rules
- Split before any data-dependent preprocessing. The final holdout is immutable and inaccessible to downstream fitting, tuning, feature selection and model selection until the approved final evaluation stage.
- Use fold-local preprocessing for an independent estimate of the full pipeline. If the user explicitly approves development-wide VIF, fit it once on development predictors and use the frozen columns in all five folds. Record the scope in state and label the validation scores as conditional on that common selection. Keep the final holdout outside either fit scope.
- Do not select the best fold as the final test set, fabricate results, or modify the split to improve performance. Save authentic code, seeds, manifests and measured outputs.
- The legacy V2 default is 80/20; use it only when scientifically appropriate and documented. Five folds are requested; if infeasible, stop and propose a justified alternative for approval.
- This is an evolving specification. Maintain the three-specialist architecture unless the developer explicitly changes it. Preserve previously approved rules unless explicitly revised; resolve conflicts openly.

## Training-stage state
Track fold/preprocessing hashes, baseline configurations, optimizer settings, run IDs, configuration lock, holdout evaluation authorization and completion, workbook manifest, measured resource logs and audit outcomes. Do not permit holdout-driven revisions. Training specialist owns the computational protocol; master owns routing and gates.

## Final-stage state and release gate
Track analysis protocol, model coverage, workbook/template verification, figure manifest, audit findings and evidence, critical gate status, package manifest and archive integrity. Master checks the independent audit before release. If blocked, report incomplete status and corrective actions; never label a partial project verified. All three specialists are defined.

## Permanent Workflow Rules & Repo Templates (Updated 2026-12-16)
- **Built-in Templates & Prompts**: Reuse the saved repository references without requesting re-upload:
  - Report/flowchart style sample: `Resources/templates/Sample_Desired_Output.zip`
  - Excel workbook layout sample: `Resources/templates/Sample_Data.xlsx`
  - Optimizer implementation/logging sample: `Resources/templates/optimize_adac_poa.py`
  - Three-stage workflow prompts: `Resources/prompts/01_before_process.txt`, `Resources/prompts/02_process.txt`, `Resources/prompts/03_after_process.txt`
  - Diagnostic raw-data benchmark: `benchmark.py` / `model/benchmark.py`
- **Project Storage & Script Reuse**: Store all project files under `task/<project_number>/` and all results inside `task/<project_number>/Data.xlsx`. Reuse and modify existing repository scripts (`MultiClassificationModelToExcel.py`, `RegressionFunctionModelToExcel.py`, etc.) rather than generating from scratch.
- **Clean Dataset Resets**: Whenever a dataset changes, delete old `Data.xlsx`, `data/splits`, `output/`, and stale artifacts before restarting from scratch.
- **Instruction Sync & GitHub Publishing**: Whenever a new rule is given, update both `.agents/AGENTS.md` and `GEMINI.md` (and matching skills) and push to GitHub via GitHub CLI when authorized/available.

## Applying lessons and resuming a project

Read the owner's reply with the preceding proposal and the subsequent correction. Record the source file and line, condition, decision, affected outputs and how to verify them. Attribute assistant suggestions to the assistant until the owner adopts them. A finished file can confirm delivery or reveal a discrepancy. Match the dataset, brief and project identifier before attributing a decision from a mixed-project transcript. See [decisions from the first project examples](references/project-chat-lessons.md).

At dispatch, record the current approved baseline list, allowed model–optimizer pairs, optional ensembles, objective, training population, deliverables and any review point in the project state. Generate the execution list and expected workbook sections from this record. An explicit replacement or narrowing of scope updates both lists before the next run. Retain prior diagnostic results with their original scope. Flag incompatible earlier rules with the decision needed and continue unaffected steps.

For a continuation, reconcile the requested runs against saved fold results, histories and workbook contents. Tell the owner which runs are verified complete, partial, missing or superseded and what remains. If the owner requests review after model execution, deliver the verified results at that point and await review before post-analysis. On receiving locally generated outputs, repeat this reconciliation before advancing.
