"""
04_build_notebook.py
--------------------
Builds a reproducible, well-documented Jupyter Notebook
(`notebooks/Week2_HR_Statistical_Analysis.ipynb`) mirroring the Week 2
HR Statistical Analysis & Trend Identification pipeline.
"""

import json
from pathlib import Path


def md_cell(text: str) -> dict:
    return {
        "cell_type": "markdown",
        "metadata": {},
        "source": [line + "\n" for line in text.rstrip().splitlines()],
    }


def code_cell(code: str) -> dict:
    return {
        "cell_type": "code",
        "execution_count": None,
        "metadata": {},
        "outputs": [],
        "source": [line + "\n" for line in code.rstrip().splitlines()],
    }


def main() -> None:
    cells = [
        md_cell(
            """# Week 2: HR Statistical Analysis & Trend Identification
**Objective:** Conduct descriptive, visual, inferential, and anomaly-detection statistical analyses on the Week 1 cleaned HR dataset ($N = 1,470$) to uncover key workforce trends and actionable retention/performance insights."""
        ),
        code_cell(
            """import sys
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from scipy import stats

ROOT = Path.cwd().parent if Path.cwd().name == 'notebooks' else Path.cwd()
sys.path.insert(0, str(ROOT / 'scripts'))

df = pd.read_csv(ROOT / 'data' / 'hr_analytics_week1_cleaned.csv')
print(f"Dataset shape: {df.shape} | Missing values: {df.isna().sum().sum()}")
df.head()"""
        ),
        md_cell(
            """## 1. Descriptive Statistics & Normality Testing
We compute parametric (Mean, SD, 95% CI) and robust non-parametric (Median, IQR, 5% Trimmed Mean, MAD) measures along with Skewness, Excess Kurtosis, Shapiro-Wilk, and D'Agostino-Pearson normality tests."""
        ),
        code_cell(
            """from importlib import import_module
analysis = import_module('02_statistical_analysis')

desc_df = analysis.compute_descriptive_stats(df)
desc_df[['Metric', 'N', 'Mean', 'SD', 'Median', 'IQR', 'Skewness', 'Shapiro_p', 'Normal_at_0.05', 'IQR_Outliers_Count']]"""
        ),
        md_cell(
            """## 2. Grouped Descriptive Summaries
Comparing workforce composition, attrition rates (with 95% Wilson CIs), compensation, performance, and absenteeism across Department, Attrition, OverTime, Gender, and JobLevel."""
        ),
        code_cell(
            """grouped_df = analysis.compute_grouped_summaries(df)
grouped_df"""
        ),
        md_cell(
            """## 3. Correlation Analysis (Pearson r & Spearman rho)
Evaluating linear and monotonic associations between Employee Performance, Monthly Income, Attrition, and HR predictors."""
        ),
        code_cell(
            """pearson_mat, spearman_mat, corr_focus = analysis.run_correlation_analysis(df)
corr_focus[corr_focus['Target'] == 'PerformanceScore'].sort_values('Spearman_rho', key=abs, ascending=False)"""
        ),
        md_cell(
            """## 4. Inferential Hypothesis Tests, OLS & Logistic Regression
Running assumption checks (Shapiro-Wilk, Levene), Welch's t-test, Mann-Whitney U, Chi-Square & Fisher's Exact, Kruskal-Wallis with Holm-Bonferroni post-hoc tests, OLS Multiple Linear Regression, and Logistic Regression."""
        ),
        code_cell(
            """hyp_df, reg_df, posthoc_df = analysis.run_hypothesis_tests(df)
hyp_df[['Hypothesis_ID', 'Primary_Test', 'Test_Statistic', 'p_value', 'Effect_Size', 'Significant_0.05']]"""
        ),
        code_cell(
            """reg_df"""
        ),
        md_cell(
            """## 5. Anomaly Detection & Visualizations
Flagging within-level salary upper outliers, absenteeism burnout spikes, and high-performer under-compensation flight risks."""
        ),
        code_cell(
            """anomalies_df, anomaly_summary = analysis.detect_anomalies(df)
print(anomaly_summary)
anomalies_df.head(15)"""
        ),
    ]

    nb = {
        "cells": cells,
        "metadata": {
            "kernelspec": {
                "display_name": "Python 3",
                "language": "python",
                "name": "python3",
            },
            "language_info": {
                "name": "python",
                "version": "3.11.9",
            },
        },
        "nbformat": 4,
        "nbformat_minor": 5,
    }

    root = Path(__file__).resolve().parent.parent
    nb_dir = root / "notebooks"
    nb_dir.mkdir(parents=True, exist_ok=True)
    out_path = nb_dir / "Week2_HR_Statistical_Analysis.ipynb"
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(nb, f, indent=2)
    print(f"Notebook created at: {out_path}")


if __name__ == "__main__":
    main()
