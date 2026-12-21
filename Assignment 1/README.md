# Assignment 1 — Leakage-Free Data Preparation and MLP-Based Intrusion Detection

The six numbered notebooks are the main workflow. Each notebook runs in a fresh kernel and reads the preceding tasks' saved outputs. All paths are relative to this folder or to the project root.

## Setup

Use the eight CSV files in the course's CIC-IDS2017 MachineLearningCSV archive. Verify the downloaded ZIP against the supplied MD5 digest and extract the CSVs directly into `Assignment 1/CSVs/`. Keep the data local. The notebooks expect the original filenames.

From the repository root, use the existing virtual environment or create one with the tested Python version. These shell commands assume macOS or Linux.

```bash
python3.15 -m venv .venv
source .venv/bin/activate
python -m pip install -r "Assignment 1/requirements.txt"
python -m ipykernel install --prefix "$VIRTUAL_ENV" --name python3
cd "Assignment 1"
jupyter lab
```

The recorded environment used Python 3.15.2 on Apple Silicon with macOS 27.0.1. PyTorch selected MPS for Task 4. Allow about 28 minutes for a sequential run on this machine based on the sum of the recorded notebook wall times. The MLP notebook accounted for roughly 20 minutes. Some tasks ran concurrently during verification, so the observed timings include resource contention. NumPy, scikit-learn and PyTorch use seed 42. The MLP also uses seeds 43 and 44. Hardware and parallel execution can affect timings and numerical results.

## Run order

| Task | Notebook | What to inspect |
|---|---|---|
| 1 | [Data audit](task1.ipynb) | Eight source files, label counts, duplicates, conflicts, bad measurements and [audit table](results/task1/audit_table.csv) |
| 2 | [Cleaning and splits](task2.ipynb) | Feature removal, deduplication, label-stratified 70/15/15 split, train-only preprocessing and [manifest](results/task2/manifest.json) |
| 3 | [Classical baselines](task3.ipynb) | Logistic regression and histogram gradient boosting tuned by validation average precision, then refitted on all training rows |
| 4 | [MLP](task4.ipynb) | Weighted loss, early stopping, [validation runs](results/task4/validation_runs.csv), learning curves and checkpoint |
| 5 | [Evaluation and errors](task5.ipynb) | Frozen thresholds, [model comparison](results/task5/comparison.csv), confusion matrix, attack counts and ten error examples |
| 6 | [Leakage experiment](task6.ipynb) | Raw duplicate overlap and [naive versus clean comparison](results/task6/clean_vs_naive.csv) using the same boosting settings |

To reproduce the full run, execute the following command from this directory with the virtual environment active. It replaces saved notebook outputs and generated results. For analysis of the existing run, read the saved tables and predictions instead of repeatedly scoring test rows.

```bash
jupyter nbconvert --execute --to notebook --inplace --ExecutePreprocessor.timeout=1800 task1.ipynb task2.ipynb task3.ipynb task4.ipynb task5.ipynb task6.ipynb
```

## Interpretation and reproducibility

- Task 2 preserves original source row IDs as the cleaned table's index. Apply the arrays in `results/task2/split_indices.npz` with `iloc`. Distinct cleaned flows can coincide after float32 transforms. Task 5 reports a separate sensitivity check.
- Task 3 selects hyperparameters on a stratified 200,000-row training sample using validation average precision. The final boosting estimator uses the chosen iteration count without a second internal split.
- Task 4 chooses the loss by mean validation average precision across three seeds. Seed 42 is fixed in advance for the final comparison. The decision rule sets a maximum validation false positive rate of 0.1%.
- Task 5 scores each model once per execution. During verification it ran concurrently with later seed repetitions after the seed 42 checkpoint matched the previously selected weights exactly. The final selected checkpoint and predictions were verified afterward. Earlier exploratory work already used these test rows. Describe this limitation in the report. Use validation results for tuning.
- Task 6 intentionally retains duplicates and fits the scaler on all rows. Its metrics are only evidence of how the evaluation changes. The naive and cleaned test populations differ.
- The [report](report/) and [optional experiments](experiments/) are separate from the six-step run. The optional experiments are not required to regenerate the main results. Archived runs contain older measurements.
- For submission, exclude raw data, exported data arrays, row-level predictions and local archives. Check the assignment rules on AI permission and disclosure. Verify the report against the latest notebook outputs and include individual contributions and screenshots with execution counters.
