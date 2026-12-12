# PFA Production Cut Analysis

This repository contains the Python analysis for the MFE411TC Production Cut case. The study predicts the binary PFA foreign-material defect outcome from grinding and airflow process parameters, compares models under stratified and production-order validation, and identifies the factors that most strongly affect predictive performance.

## Data handling

The supplied `Cut.csv` is confidential. It is intentionally excluded from this repository and from every generated output. Run the code with access to the original file, and do not upload the data or identifiable source records to GitHub.

The script writes only aggregate diagnostics, metrics, figures, and row indices used for evaluation. No source feature observations are exported.

## Environment

Python 3.12 is recommended.

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

On Windows PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Run

```bash
python src/production_cut_analysis.py --data /path/to/Cut.csv --output results
```

Use `python src/production_cut_analysis.py --help` for command-line details.

## Method summary

1. Audit missing values, duplicate rows, duplicate features, constant features, and highly correlated inputs.
2. Remove exact duplicate observations before model evaluation.
3. Retain the first column from each pair of exactly duplicated process features.
4. Compare a prior baseline, L2 logistic regression, random forest, and histogram gradient boosting.
5. Report stratified holdout, production-order temporal holdout, and ten-block cross-validation separately.
6. Use permutation importance for model-agnostic feature ranking and grouped permutation for coupled process variables.
7. Summarize the joint risk associated with the two grinding-disc use thresholds.

## Interpretation limits

The case CSV does not contain a timestamp, machine identifier, operator identifier, or product identifier. Production order is inferred from row order because the disc-use counters change systemically through the file. Random holdout scores therefore describe interpolation among closely related production states and are not evidence of reliable future-period forecasting.

The wear counters can encode production time as well as physical wear. Their predictive importance supports targeted monitoring, but the observational data alone does not prove that changing a counter threshold causes a specific reduction in defects.

## Principal outputs

- `data_audit.json`: source structure, de-duplication, and data-quality checks.
- `metrics.csv`: model metrics for all validation designs.
- `feature_importance_individual.csv`: permutation importance for each feature.
- `feature_importance_grouped.csv`: importance for coupled process-variable groups.
- `risk_groups.csv`: defect rate and Wilson interval by the four counter-threshold groups.
- `counter_rule_performance.csv`: confusion-matrix metrics for simple threshold rules.
- `figures/`: publication-ready diagnostic figures.

## Document builders

The report builder consumes the analysis outputs and the official Word template:

```powershell
python scripts/build_report.py `
  --template /path/to/MFE411TC_Coursework_ReportFormat.docx `
  --results ../results `
  --output ../report/MFE411TC_Case2_Production_Cut_Report.docx
```

Export the final DOCX to PDF with Microsoft Word after replacing the identity and GitHub placeholders.

The presentation builder requires the installed Codex presentation skill and runtime Node.js packages:

```powershell
$env:PRESENTATION_SKILL_DIR = "/path/to/presentations/skill"
$env:RUNTIME_PYTHON = "/path/to/python"
node scripts/build_presentation.mjs
```

The generated speaker script targets approximately five minutes. The student must record the final narration personally.
