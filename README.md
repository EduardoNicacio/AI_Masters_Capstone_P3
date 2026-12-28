# Predicting High Incomes from 1994 Census Records — Udacity AI Masters Capstone, Project 3

## Project Description

This project builds and evaluates a supervised binary classification model that predicts whether an adult's annual income exceeds $50,000 from 1994 US Census attributes. The repository contains a single executed Jupyter notebook (`modeling.ipynb`) with data screening, a leak-free scikit-learn preprocessing and modeling pipeline, stratified cross-validation, a small grid search, a single test-set evaluation, permutation importance, and a fairness audit by sex and race, plus a written report exported as a PDF (`module_summary.pdf`).

The report is built from the untouched APA 7 Word template committed at `report/template/apa-7-template-word-doc.docx`. The approach builds on the Finding Donors project from the earlier Introduction to Machine Learning course (same census income task); the notebook, pipeline, and report were written from scratch, and the report discloses this.

## Dataset

- **Name:** Adult (Census Income), UCI Machine Learning Repository
- **Source:** <https://archive.ics.uci.edu/dataset/2/adult>
- **Authors:** Barry Becker and Ronny Kohavi (1996)
- **Licence:** CC BY 4.0
- **DOI:** <https://doi.org/10.24432/C5XW20>
- **Local file:** `adult.csv` in the repository root, 48,842 rows x 15 columns (14 features + income target), combined from the UCI `adult.data` and `adult.test` files so that a single stratified 80/20 split serves every step. Missing categorical values are kept as `?`; nothing is imputed on disk.
- **SHA-256:** `6f8f2babc5ee744afd03f6d978d8d6b3e3b0aae240d931c4976a9cce7af0d347`
- `scripts/fetch_data.py` downloads the UCI archive (`data/raw/adult.zip`, git-ignored) and rebuilds `adult.csv` byte for byte; `adult.csv` itself is committed.

## Repository Contents

- `modeling.ipynb` — executed notebook, 10 numbered sections from problem statement to summary.
- `module_summary.pdf` — written report exported from Microsoft Word (APA 7 format).
- `report/module_summary.docx` — the report source document produced by `report/build_report.py`.
- `report/build_report.py` — builds the DOCX from the APA template without hand-setting fonts, sizes, margins or spacing.
- `report/italicize_symbols.py` — italicizes statistical symbols (`n`, *SD*) in the built DOCX (APA 7).
- `report/template/apa-7-template-word-doc.docx` — untouched APA 7 template.
- `adult.csv` — the dataset used by the notebook.
- `scripts/fetch_data.py` — downloads and rebuilds `adult.csv` from UCI.
- `figures/` — six notebook figures (`figure_1.png` to `figure_6.png`, with in-image titles) and six title-free copies for the report (`figure_1a.png` to `figure_6a.png`), all at 300 dpi.
- `requirements.txt` — pinned Python dependencies (`pip freeze`).
- `notes.md` — environment, dataset integrity, sources checked, verification evidence, rubric audit.
- `docs/` — project overview, environment setup, instructions, and rubric.

## Setup

Requires Python 3.13 (tested on 3.13.17).

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

## How to Run

**(a) Run the notebook** (about two minutes on the reference machine):

```powershell
python -m nbconvert --to notebook --execute --inplace modeling.ipynb
```

Or open it interactively with `jupyter notebook modeling.ipynb`.

**(b) Rebuild the dataset** (optional; needs internet access):

```powershell
python scripts/fetch_data.py
```

**(c) Regenerate the report**:

```powershell
python report/build_report.py
python report/italicize_symbols.py
```

Then open `report/module_summary.docx` in Microsoft Word and export it to PDF as `module_summary.pdf` (the committed PDF was produced that way).

`requirements.txt` was generated with `pip freeze` run through `cmd /c` (for example, `cmd /c ".venv\Scripts\python -m pip freeze > requirements.txt"`), because plain `>` redirection in PowerShell writes UTF-16 text. `pywinpty` is pinned with `; sys_platform == "win32"` because it is Windows-only.

## Results in Brief

- **Task:** supervised binary classification (income above $50,000 vs. at or below $50,000); 48,790 rows after removing 52 exact duplicates; 10 model features (sex and race held aside for the fairness audit).
- **Model selection (5-fold stratified CV on the 39,032-row training set):** gradient boosting reached mean average precision **0.8115** (SD 0.0100), ahead of logistic regression (0.7337) and the dummy baseline (0.2394); ROC-AUC 0.9198. The tuned model (learning rate 0.1, depth 3, 200 trees) reached cross-validated average precision **0.8196**.
- **Test set (9,758 rows, threshold fixed at 0.5):** average precision **0.8318**, ROC-AUC **0.9286**, precision **0.7914**, recall **0.6481**, F1 **0.7126**, accuracy **0.8749**; confusion matrix TN 7,023 / FP 399 / FN 822 / TP 1,514.
- **Permutation importance (test set, drop in average precision):** capital-gain (0.2260), marital-status (0.1471), education-num (0.0708), age (0.0493), capital-loss (0.0420) lead; native-country (0.0007) and relationship (0.0052) add almost nothing.
- **Fairness audit (threshold 0.5):** recall is 0.5352 for women (n = 3,326) vs. 0.6703 for men (n = 6,432), and 0.5310 for Black (n = 916) vs. 0.6538 for White (n = 8,353) test records; three race groups have fewer than 500 test records and are flagged as uncertain. Removing sex and race from the inputs did not remove these gaps, so the model should not be described as fair.

## Data Licence

The UCI Adult dataset is distributed under CC BY 4.0 (Becker & Kohavi, 1996). Cite it as: Becker, B., & Kohavi, R. (1996). *Adult* [Data set]. UCI Machine Learning Repository. <https://doi.org/10.24432/C5XW20>
