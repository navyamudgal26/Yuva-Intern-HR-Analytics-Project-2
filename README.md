# Week 3 – HR Data Statistical Analysis

## Project overview
This project applies descriptive and inferential statistics to the Week 1 cleaned simulated HR dataset (300 employee records). It explores employee performance, satisfaction, attendance, tenure, salary, overtime, department and employment status.

## Files
- `hr_cleaned_dataset.csv` – cleaned Week 1 dataset used for analysis.
- `analyze_hr.py` – complete reproducible Python analysis script.
- `Week3_HR_Statistical_Analysis_Report.docx` – final Word report with methodology, charts, statistical tests, findings, recommendations and limitations.
- `HR_Statistical_Analysis_Outputs.xlsx` – analyzed data and raw statistical outputs in separate sheets.
- `outputs/` – generated visualizations.
- `analysis_summary.json` – key numeric test results.

## Run the project
Install Python 3.10+ and dependencies:

```bash
pip install pandas numpy matplotlib scipy openpyxl python-docx
```

Run:

```bash
python analyze_hr.py
```

The script reads `hr_cleaned_dataset.csv` from the same folder and regenerates the Word report, Excel workbook and charts.

## Statistical methods
- Descriptive statistics: mean, median, standard deviation, variance, quartiles and IQR.
- Pearson correlation tests between performance and selected HR variables.
- Welch independent-samples t-test for performance by overtime status.
- One-way ANOVA for performance across departments.
- Chi-square test of independence for employment status and overtime.
- 1.5 × IQR screening for potential outliers.

## Important note
The dataset is synthetic and is intended only for educational analysis. Results are not evidence about a real employer or workforce and must not be used to make actual employment decisions. Correlation does not imply causation.
