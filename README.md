# HR Statistical Analysis & Trend Identification (Week 2)

A reproducible statistical analysis pipeline exploring employee compensation, performance, engagement, overtime burnout, and workforce attrition using a cleaned HR analytics dataset ($N = 1,470$).

## Repository Structure

```
├── data/
│   └── hr_analytics_week1_cleaned.csv        # Week 1 cleaned HR dataset (1,470 rows x 24 columns)
├── scripts/
│   ├── 01_generate_dataset.py                # Deterministic dataset generation (SEED=42)
│   ├── 02_statistical_analysis.py            # Descriptive, inferential, regression & anomaly pipeline
│   ├── 03_build_word_report.py               # Automated Word (.docx) report builder
│   └── 04_build_notebook.py                  # Jupyter Notebook (.ipynb) generator
├── notebooks/
│   └── Week2_HR_Statistical_Analysis.ipynb   # Interactive analysis notebook
├── outputs/
│   ├── charts/                               # 6 publication-grade 300 DPI PNG visualizations
│   ├── Week2_HR_Statistical_Analysis_Report.docx  # Formal Word report deliverable
│   ├── Week2_HR_Analysis_Outputs.xlsx        # Multi-sheet Excel workbook (raw stats & summaries)
│   ├── analysis_summary.json                 # Exact programmatic statistical outputs
│   └── Submission_Description.txt            # 200+ word evaluation summary
├── requirements.txt
└── README.md
```

## Quick Start

```bash
pip install -r requirements.txt
python scripts/01_generate_dataset.py
python scripts/02_statistical_analysis.py
python scripts/03_build_word_report.py
python scripts/04_build_notebook.py
```

## Statistical Methods Covered

- **Descriptive & Distribution Profiling**: Mean, 5% Trimmed Mean, Median, Mode, SD, Variance, IQR, MAD, Coefficient of Variation, Skewness, Excess Kurtosis, Shapiro-Wilk & D'Agostino-Pearson normality tests, IQR & Z-score outlier counts.
- **Visual Trend Analysis**: Multi-panel histograms/KDEs, box & split-violin plots, Spearman correlation heatmap, scatter plots with linear/quadratic regression fits, attrition rate bar charts with 95% Wilson CIs, and anomaly diagnostic quadrants.
- **Inferential Hypothesis Testing**:
  - Pearson $r$ (with 95% Fisher-$z$ CIs) & Spearman $\rho$ correlation analysis
  - Welch's $t$-test & Mann-Whitney $U$ test (with Shapiro-Wilk & Levene assumption checks, Cohen's $d$, rank-biserial $r$)
  - Pearson $\chi^2$ & Fisher's Exact Test with Odds Ratios and Cramér's $V$
  - Kruskal-Wallis $H$-test, One-way ANOVA, & Holm-Bonferroni post-hoc pairwise tests
  - Multiple Linear Regression (OLS) with standardized $\beta$ and VIF diagnostics
  - Binary Logistic Regression (MLE + 5-fold stratified CV ROC-AUC)
