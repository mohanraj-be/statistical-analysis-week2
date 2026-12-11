"""
02_statistical_analysis.py
--------------------------
Performs comprehensive descriptive, exploratory, inferential, and anomaly-detection
statistical analysis on the Week 1 cleaned HR dataset.

Outputs:
  - outputs/charts/fig1_distributions_normality.png
  - outputs/charts/fig2_boxplots_group_comparisons.png
  - outputs/charts/fig3_correlation_heatmaps.png
  - outputs/charts/fig4_scatter_regressions.png
  - outputs/charts/fig5_attrition_trends_ci.png
  - outputs/charts/fig6_anomalies_diagnostics.png
  - outputs/Week2_HR_Analysis_Outputs.xlsx
  - outputs/analysis_summary.json
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import matplotlib.pyplot as plt
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from scipy import optimize, stats
import seaborn as sns
from sklearn.metrics import roc_auc_score, roc_curve
from sklearn.model_selection import StratifiedKFold
from sklearn.linear_model import LogisticRegression

# Global visual styling
sns.set_theme(style="whitegrid", context="notebook", font_scale=1.0)
PALETTE = {
    "primary": "#1B365D",
    "secondary": "#2E86AB",
    "accent": "#E07A5F",
    "danger": "#C1292E",
    "success": "#2A9D8F",
    "neutral": "#6C757D",
    "light_bg": "#F8F9FA",
}

NUMERIC_COLS = [
    "Age",
    "JobLevel",
    "EducationLevel",
    "TotalWorkingYears",
    "YearsAtCompany",
    "YearsInCurrentRole",
    "YearsSinceLastPromotion",
    "MonthlyIncome",
    "PercentSalaryHike",
    "PerformanceScore",
    "EngagementScore",
    "JobSatisfaction",
    "WorkLifeBalance",
    "TrainingHoursLastYear",
    "AvgMonthlyOvertimeHours",
    "AbsenteeismDays",
    "DistanceFromHomeKm",
]


def fisher_ci(r: float, n: int, alpha: float = 0.05) -> tuple[float, float]:
    """Compute 95% confidence interval for Pearson r via Fisher z-transformation."""
    if abs(r) >= 0.9999 or n <= 3:
        return (r, r)
    z = np.arctanh(r)
    se = 1.0 / np.sqrt(n - 3)
    z_crit = stats.norm.ppf(1.0 - alpha / 2.0)
    return float(np.tanh(z - z_crit * se)), float(np.tanh(z + z_crit * se))


def wilson_ci(k: int, n: int, alpha: float = 0.05) -> tuple[float, float]:
    """Compute Wilson score 95% confidence interval for a binomial proportion."""
    if n == 0:
        return (0.0, 0.0)
    z = stats.norm.ppf(1.0 - alpha / 2.0)
    p = k / n
    denom = 1.0 + z**2 / n
    center = (p + z**2 / (2.0 * n)) / denom
    half = (z * np.sqrt((p * (1.0 - p) + z**2 / (4.0 * n)) / n)) / denom
    return float(max(0.0, center - half)), float(min(1.0, center + half))


def cohens_d(x1: np.ndarray, x2: np.ndarray) -> float:
    """Compute Cohen's d using pooled standard deviation."""
    n1, n2 = len(x1), len(x2)
    s1, s2 = np.var(x1, ddof=1), np.var(x2, ddof=1)
    pooled_sd = np.sqrt(((n1 - 1) * s1 + (n2 - 1) * s2) / (n1 + n2 - 2))
    return float((np.mean(x1) - np.mean(x2)) / pooled_sd) if pooled_sd > 0 else 0.0


def rank_biserial_from_u(u_stat: float, n1: int, n2: int) -> float:
    """Compute rank-biserial correlation effect size from Mann-Whitney U."""
    return float(1.0 - (2.0 * u_stat) / (n1 * n2))


def holm_bonferroni(p_values: list[float]) -> list[float]:
    """Adjust p-values using Holm-Bonferroni step-down procedure."""
    m = len(p_values)
    indexed = sorted(enumerate(p_values), key=lambda x: x[1])
    adjusted = [0.0] * m
    running_max = 0.0
    for rank, (orig_idx, p) in enumerate(indexed):
        adj = min(1.0, p * (m - rank))
        running_max = max(running_max, adj)
        adjusted[orig_idx] = running_max
    return adjusted


def compute_descriptive_stats(df: pd.DataFrame) -> pd.DataFrame:
    """Compute comprehensive descriptive, distribution, normality, and outlier stats."""
    rows = []
    for col in NUMERIC_COLS:
        s = df[col].dropna().to_numpy(dtype=float)
        n = len(s)
        mean = float(np.mean(s))
        sd = float(np.std(s, ddof=1))
        var = float(np.var(s, ddof=1))
        se = sd / np.sqrt(n)
        t_crit = stats.t.ppf(0.975, df=n - 1)
        ci_low, ci_high = mean - t_crit * se, mean + t_crit * se
        trim_mean = float(stats.trim_mean(s, 0.05))
        median = float(np.median(s))
        mode_res = stats.mode(s, keepdims=True)
        mode_val = float(mode_res.mode[0])
        q10, q25, q75, q90 = np.percentile(s, [10, 25, 75, 90])
        iqr = float(q75 - q25)
        mad = float(stats.median_abs_deviation(s, scale="normal"))
        cv_pct = float((sd / mean) * 100.0) if mean != 0 else np.nan
        skew = float(stats.skew(s, bias=False))
        kurt = float(stats.kurtosis(s, bias=False))

        sw_stat, sw_p = stats.shapiro(s)
        dag_stat, dag_p = stats.normaltest(s)
        is_normal = "Yes (p>=0.05)" if sw_p >= 0.05 else "No (p<0.05)"

        iqr_low, iqr_high = q25 - 1.5 * iqr, q75 + 1.5 * iqr
        iqr_outliers = int(np.sum((s < iqr_low) | (s > iqr_high)))
        z_scores = (s - mean) / sd if sd > 0 else np.zeros_like(s)
        z_outliers = int(np.sum(np.abs(z_scores) > 3.0))

        rows.append(
            {
                "Metric": col,
                "N": n,
                "Mean": round(mean, 3),
                "SD": round(sd, 3),
                "Variance": round(var, 3),
                "SE": round(se, 4),
                "CI_95_Low": round(ci_low, 3),
                "CI_95_High": round(ci_high, 3),
                "Trimmed_Mean_5pct": round(trim_mean, 3),
                "Median": round(median, 3),
                "Mode": round(mode_val, 3),
                "Min": round(float(np.min(s)), 3),
                "P10": round(float(q10), 3),
                "Q1_P25": round(float(q25), 3),
                "Q3_P75": round(float(q75), 3),
                "P90": round(float(q90), 3),
                "Max": round(float(np.max(s)), 3),
                "Range": round(float(np.max(s) - np.min(s)), 3),
                "IQR": round(iqr, 3),
                "MAD_Scaled": round(mad, 3),
                "CV_Pct": round(cv_pct, 2),
                "Skewness": round(skew, 3),
                "Excess_Kurtosis": round(kurt, 3),
                "Shapiro_W": round(float(sw_stat), 4),
                "Shapiro_p": float(sw_p),
                "DAgostino_K2": round(float(dag_stat), 3),
                "DAgostino_p": float(dag_p),
                "Normal_at_0.05": is_normal,
                "IQR_Outliers_Count": iqr_outliers,
                "IQR_Outliers_Pct": round(100.0 * iqr_outliers / n, 2),
                "Z_Outliers_gt3_Count": z_outliers,
            }
        )
    return pd.DataFrame(rows)


def compute_grouped_summaries(df: pd.DataFrame) -> pd.DataFrame:
    """Compute grouped descriptive statistics by Department, Attrition, OverTime, and Gender."""
    frames = []
    group_specs = [
        ("Department", "Department"),
        ("Attrition", "Attrition"),
        ("OverTime", "OverTime"),
        ("Gender", "Gender"),
        ("JobLevel", "JobLevel"),
    ]
    for grp_name, col in group_specs:
        for level, sub in df.groupby(col, sort=True):
            n = len(sub)
            att_count = int((sub["Attrition"] == "Yes").sum())
            att_rate = att_count / n
            att_ci_l, att_ci_h = wilson_ci(att_count, n)
            frames.append(
                {
                    "Group_Variable": grp_name,
                    "Category": str(level),
                    "N": n,
                    "Share_Pct": round(100.0 * n / len(df), 2),
                    "Attrition_Count": att_count,
                    "Attrition_Rate_Pct": round(100.0 * att_rate, 2),
                    "Attrition_95CI_Low_Pct": round(100.0 * att_ci_l, 2),
                    "Attrition_95CI_High_Pct": round(100.0 * att_ci_h, 2),
                    "Income_Mean": round(float(sub["MonthlyIncome"].mean()), 2),
                    "Income_SD": round(float(sub["MonthlyIncome"].std(ddof=1)), 2),
                    "Income_Median": round(float(sub["MonthlyIncome"].median()), 2),
                    "Income_IQR": round(float(sub["MonthlyIncome"].quantile(0.75) - sub["MonthlyIncome"].quantile(0.25)), 2),
                    "Perf_Mean": round(float(sub["PerformanceScore"].mean()), 3),
                    "Perf_SD": round(float(sub["PerformanceScore"].std(ddof=1)), 3),
                    "Perf_Median": round(float(sub["PerformanceScore"].median()), 3),
                    "Engagement_Mean": round(float(sub["EngagementScore"].mean()), 3),
                    "Absenteeism_Mean": round(float(sub["AbsenteeismDays"].mean()), 2),
                    "Absenteeism_Median": round(float(sub["AbsenteeismDays"].median()), 2),
                    "Overtime_Hrs_Mean": round(float(sub["AvgMonthlyOvertimeHours"].mean()), 2),
                    "Tenure_Mean": round(float(sub["YearsAtCompany"].mean()), 2),
                }
            )
    return pd.DataFrame(frames)


def run_correlation_analysis(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Compute Pearson & Spearman correlation matrices and detailed Performance/Attrition pairs."""
    df_corr = df[NUMERIC_COLS].copy()
    df_corr["Attrition_Flag"] = (df["Attrition"] == "Yes").astype(int)
    df_corr["OverTime_Flag"] = (df["OverTime"] == "Yes").astype(int)

    pearson_mat = df_corr.corr(method="pearson").round(4)
    spearman_mat = df_corr.corr(method="spearman").round(4)

    n = len(df_corr)
    focus_rows = []
    targets = ["PerformanceScore", "MonthlyIncome", "Attrition_Flag"]
    for target in targets:
        for feat in df_corr.columns:
            if feat == target:
                continue
            x = df_corr[feat].to_numpy(dtype=float)
            y = df_corr[target].to_numpy(dtype=float)
            r, p_r = stats.pearsonr(x, y)
            rho, p_rho = stats.spearmanr(x, y)
            ci_l, ci_h = fisher_ci(float(r), n)
            abs_r = abs(float(rho))
            strength = (
                "Strong"
                if abs_r >= 0.50
                else ("Moderate" if abs_r >= 0.30 else ("Weak" if abs_r >= 0.10 else "Negligible"))
            )
            focus_rows.append(
                {
                    "Target": target,
                    "Predictor": feat,
                    "Pearson_r": round(float(r), 4),
                    "Pearson_95CI_Low": round(ci_l, 4),
                    "Pearson_95CI_High": round(ci_h, 4),
                    "Pearson_p": float(p_r),
                    "Spearman_rho": round(float(rho), 4),
                    "Spearman_p": float(p_rho),
                    "Strength_Tier": strength,
                    "Significant_0.05": "Yes" if p_rho < 0.05 else "No",
                }
            )
    focus_df = pd.DataFrame(focus_rows)
    return pearson_mat, spearman_mat, focus_df


def two_group_comparison(
    g1: np.ndarray,
    g2: np.ndarray,
    label1: str,
    label2: str,
    metric: str,
    hypothesis_id: str,
) -> dict[str, Any]:
    """Run assumption checks (Shapiro-Wilk, Levene) + Welch t-test + Mann-Whitney U."""
    _, sw1_p = stats.shapiro(g1[:5000])
    _, sw2_p = stats.shapiro(g2[:5000])
    lev_stat, lev_p = stats.levene(g1, g2, center="median")

    t_stat, t_p = stats.ttest_ind(g1, g2, equal_var=False)
    u_stat, u_p = stats.mannwhitneyu(g1, g2, alternative="two-sided")

    d = cohens_d(g1, g2)
    rb = rank_biserial_from_u(float(u_stat), len(g1), len(g2))

    # Recommended primary test based on normality
    both_normal = (sw1_p >= 0.05) and (sw2_p >= 0.05)
    primary_test = "Welch t-test" if both_normal else "Mann-Whitney U (with Welch t confirmation)"
    primary_p = float(t_p) if both_normal else float(u_p)

    return {
        "Hypothesis_ID": hypothesis_id,
        "Test_Category": "Two-Group Comparison",
        "Metric_or_Comparison": f"{metric} ({label1} vs {label2})",
        "N_Group1": len(g1),
        "N_Group2": len(g2),
        "Group1_Mean_Median": f"{np.mean(g1):.2f} / {np.median(g1):.2f}",
        "Group2_Mean_Median": f"{np.mean(g2):.2f} / {np.median(g2):.2f}",
        "Normality_Min_p": float(min(sw1_p, sw2_p)),
        "Levene_p": float(lev_p),
        "Primary_Test": primary_test,
        "Test_Statistic": f"U={u_stat:.1f} | t={t_stat:.3f}",
        "p_value": primary_p,
        "Secondary_p": float(t_p) if not both_normal else float(u_p),
        "Effect_Size": f"d={d:.3f} | r_rb={rb:.3f}",
        "Significant_0.05": "Reject H0" if primary_p < 0.05 else "Fail to Reject H0",
    }


def run_hypothesis_tests(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Execute all inferential hypothesis tests, OLS regression, and Logistic regression."""
    results: list[dict[str, Any]] = []

    # H2: Attrition (Yes vs No) across key HR metrics
    yes_mask = df["Attrition"] == "Yes"
    no_mask = ~yes_mask
    h2_metrics = [
        "MonthlyIncome",
        "Age",
        "YearsAtCompany",
        "JobSatisfaction",
        "WorkLifeBalance",
        "AbsenteeismDays",
        "DistanceFromHomeKm",
        "AvgMonthlyOvertimeHours",
        "PerformanceScore",
    ]
    for m in h2_metrics:
        results.append(
            two_group_comparison(
                df.loc[yes_mask, m].to_numpy(dtype=float),
                df.loc[no_mask, m].to_numpy(dtype=float),
                "Attrition=Yes",
                "Attrition=No",
                m,
                "H2_Attrition_Diff",
            )
        )

    # H3: OverTime vs Attrition (Chi-square & Fisher's Exact)
    ct_ot = pd.crosstab(df["OverTime"], df["Attrition"])
    # Ensure standard 2x2 order: No, Yes
    ct_ot = ct_ot.reindex(index=["No", "Yes"], columns=["No", "Yes"])
    chi2_ot, p_chi_ot, dof_ot, _ = stats.chi2_contingency(ct_ot, correction=False)
    odds_ratio_ot, p_fisher_ot = stats.fisher_exact(ct_ot.to_numpy())
    n_tot = len(df)
    cramers_v_ot = float(np.sqrt(chi2_ot / n_tot))
    # 95% CI for Odds Ratio (Woolf logit method)
    a, b = ct_ot.loc["Yes", "Yes"], ct_ot.loc["Yes", "No"]
    c, d_cnt = ct_ot.loc["No", "Yes"], ct_ot.loc["No", "No"]
    se_log_or = np.sqrt(1 / a + 1 / b + 1 / c + 1 / d_cnt)
    or_ci_low = float(np.exp(np.log(odds_ratio_ot) - 1.96 * se_log_or))
    or_ci_high = float(np.exp(np.log(odds_ratio_ot) + 1.96 * se_log_or))

    results.append(
        {
            "Hypothesis_ID": "H3_OverTime_Attrition",
            "Test_Category": "Categorical Independence",
            "Metric_or_Comparison": "OverTime (Yes/No) x Attrition (Yes/No)",
            "N_Group1": int(a + b),
            "N_Group2": int(c + d_cnt),
            "Group1_Mean_Median": f"OT=Yes Att: {100*a/(a+b):.2f}%",
            "Group2_Mean_Median": f"OT=No Att: {100*c/(c+d_cnt):.2f}%",
            "Normality_Min_p": np.nan,
            "Levene_p": np.nan,
            "Primary_Test": "Pearson Chi-Square & Fisher Exact",
            "Test_Statistic": f"chi2(df={dof_ot})={chi2_ot:.3f}",
            "p_value": float(p_chi_ot),
            "Secondary_p": float(p_fisher_ot),
            "Effect_Size": f"OR={odds_ratio_ot:.2f} (95%CI {or_ci_low:.2f}-{or_ci_high:.2f}) | V={cramers_v_ot:.3f}",
            "Significant_0.05": "Reject H0" if p_chi_ot < 0.05 else "Fail to Reject H0",
        }
    )

    # H4: Departmental differences (Kruskal-Wallis + One-way ANOVA + Chi-square)
    depts = sorted(df["Department"].unique())
    for metric in ["MonthlyIncome", "PerformanceScore", "EngagementScore", "AbsenteeismDays"]:
        groups = [df.loc[df["Department"] == d, metric].to_numpy(dtype=float) for d in depts]
        kw_h, kw_p = stats.kruskal(*groups)
        f_stat, f_p = stats.f_oneway(*groups)
        k_grp = len(groups)
        eps_sq = float((kw_h - k_grp + 1) / (len(df) - k_grp))
        results.append(
            {
                "Hypothesis_ID": "H4_Department_Diff",
                "Test_Category": "Multi-Group Comparison",
                "Metric_or_Comparison": f"{metric} across 4 Departments",
                "N_Group1": len(df),
                "N_Group2": k_grp,
                "Group1_Mean_Median": ", ".join(f"{d[:3]}:{np.median(g):.1f}" for d, g in zip(depts, groups)),
                "Group2_Mean_Median": ", ".join(f"{d[:3]}:{np.mean(g):.1f}" for d, g in zip(depts, groups)),
                "Normality_Min_p": np.nan,
                "Levene_p": float(stats.levene(*groups, center="median")[1]),
                "Primary_Test": "Kruskal-Wallis H (ANOVA F check)",
                "Test_Statistic": f"H={kw_h:.3f} | F={f_stat:.3f}",
                "p_value": float(kw_p),
                "Secondary_p": float(f_p),
                "Effect_Size": f"epsilon^2={eps_sq:.4f}",
                "Significant_0.05": "Reject H0" if kw_p < 0.05 else "Fail to Reject H0",
            }
        )

    # Department x Attrition Chi-Square
    ct_dept = pd.crosstab(df["Department"], df["Attrition"])
    chi2_d, p_chi_d, dof_d, _ = stats.chi2_contingency(ct_dept)
    cramers_v_d = float(np.sqrt(chi2_d / (len(df) * (min(ct_dept.shape) - 1))))
    results.append(
        {
            "Hypothesis_ID": "H4_Department_Attrition",
            "Test_Category": "Categorical Independence",
            "Metric_or_Comparison": "Department x Attrition",
            "N_Group1": len(df),
            "N_Group2": len(depts),
            "Group1_Mean_Median": "; ".join(
                f"{d}: {100*(df.loc[df['Department']==d, 'Attrition']=='Yes').mean():.1f}%" for d in depts
            ),
            "Group2_Mean_Median": "-",
            "Normality_Min_p": np.nan,
            "Levene_p": np.nan,
            "Primary_Test": "Pearson Chi-Square",
            "Test_Statistic": f"chi2(df={dof_d})={chi2_d:.3f}",
            "p_value": float(p_chi_d),
            "Secondary_p": np.nan,
            "Effect_Size": f"Cramer V={cramers_v_d:.3f}",
            "Significant_0.05": "Reject H0" if p_chi_d < 0.05 else "Fail to Reject H0",
        }
    )

    # H5: Gender Pay Equity (Overall + Sales JobLevel 3 check)
    results.append(
        two_group_comparison(
            df.loc[df["Gender"] == "Male", "MonthlyIncome"].to_numpy(dtype=float),
            df.loc[df["Gender"] == "Female", "MonthlyIncome"].to_numpy(dtype=float),
            "Male",
            "Female",
            "MonthlyIncome (Overall)",
            "H5_Gender_Pay_Overall",
        )
    )
    sales_l3 = df[(df["Department"] == "Sales") & (df["JobLevel"] == 3)]
    results.append(
        two_group_comparison(
            sales_l3.loc[sales_l3["Gender"] == "Male", "MonthlyIncome"].to_numpy(dtype=float),
            sales_l3.loc[sales_l3["Gender"] == "Female", "MonthlyIncome"].to_numpy(dtype=float),
            "Male (Sales L3)",
            "Female (Sales L3)",
            "MonthlyIncome (Sales Level 3)",
            "H5_Gender_Pay_SalesL3",
        )
    )

    # H6: OLS Multiple Linear Regression predicting PerformanceScore
    df_reg = df.copy()
    df_reg["Overtime_Excess_Hrs"] = np.maximum(0.0, df_reg["AvgMonthlyOvertimeHours"] - 22.0)
    ols_features = [
        "EngagementScore",
        "TrainingHoursLastYear",
        "JobLevel",
        "AvgMonthlyOvertimeHours",
        "Overtime_Excess_Hrs",
        "AbsenteeismDays",
        "YearsAtCompany",
    ]
    X_raw = df_reg[ols_features].to_numpy(dtype=float)
    y_perf = df_reg["PerformanceScore"].to_numpy(dtype=float)
    n_obs, p_feat = X_raw.shape
    X_design = np.column_stack([np.ones(n_obs), X_raw])
    beta_hat, _, _, _ = np.linalg.lstsq(X_design, y_perf, rcond=None)
    y_pred = X_design @ beta_hat
    resid = y_perf - y_pred
    rss = float(np.sum(resid**2))
    tss = float(np.sum((y_perf - np.mean(y_perf)) ** 2))
    r2 = 1.0 - rss / tss
    adj_r2 = 1.0 - (1.0 - r2) * (n_obs - 1) / (n_obs - p_feat - 1)
    rmse = float(np.sqrt(rss / (n_obs - p_feat - 1)))
    f_reg = ((tss - rss) / p_feat) / (rss / (n_obs - p_feat - 1))
    f_reg_p = float(stats.f.sf(f_reg, p_feat, n_obs - p_feat - 1))

    cov_beta = (rss / (n_obs - p_feat - 1)) * np.linalg.inv(X_design.T @ X_design)
    se_beta = np.sqrt(np.diag(cov_beta))
    t_vals = beta_hat / se_beta
    p_vals = 2.0 * stats.t.sf(np.abs(t_vals), df=n_obs - p_feat - 1)

    # Standardized beta & VIF
    sd_y = np.std(y_perf, ddof=1)
    sd_x = np.std(X_raw, axis=0, ddof=1)
    std_betas = [np.nan] + [float(beta_hat[i + 1] * sd_x[i] / sd_y) for i in range(p_feat)]

    vifs = [np.nan]
    for j in range(p_feat):
        x_j = X_raw[:, j]
        x_others = np.column_stack([np.ones(n_obs), np.delete(X_raw, j, axis=1)])
        b_j, _, _, _ = np.linalg.lstsq(x_others, x_j, rcond=None)
        r2_j = 1.0 - np.sum((x_j - x_others @ b_j) ** 2) / np.sum((x_j - np.mean(x_j)) ** 2)
        vifs.append(float(1.0 / max(1e-8, 1.0 - r2_j)))

    ols_rows = []
    names_ols = ["Intercept"] + ols_features
    for idx_name, nm in enumerate(names_ols):
        ols_rows.append(
            {
                "Model": "OLS_PerformanceScore",
                "Term": nm,
                "Estimate_B": round(float(beta_hat[idx_name]), 5),
                "SE": round(float(se_beta[idx_name]), 5),
                "Stat_t_or_z": round(float(t_vals[idx_name]), 3),
                "p_value": float(p_vals[idx_name]),
                "Std_Beta_or_OR": round(float(std_betas[idx_name]), 4) if not np.isnan(std_betas[idx_name]) else np.nan,
                "CI_95_Low": round(float(beta_hat[idx_name] - 1.96 * se_beta[idx_name]), 5),
                "CI_95_High": round(float(beta_hat[idx_name] + 1.96 * se_beta[idx_name]), 5),
                "VIF": round(float(vifs[idx_name]), 2) if not np.isnan(vifs[idx_name]) else np.nan,
                "Model_Fit_Summary": f"R2={r2:.4f}, Adj_R2={adj_r2:.4f}, RMSE={rmse:.4f}, F={f_reg:.2f} (p={f_reg_p:.2e})",
            }
        )

    # H7: Logistic Regression predicting Attrition (MLE for exact SEs & Wald p-values)
    df_log = df.copy()
    df_log["OverTime_Yes"] = (df_log["OverTime"] == "Yes").astype(float)
    df_log["Sales_Dept"] = (df_log["Department"] == "Sales").astype(float)
    lvl_med = df_log.groupby("JobLevel")["MonthlyIncome"].transform("median")
    df_log["Income_Rel_Level_10pct"] = (100.0 * (df_log["MonthlyIncome"] - lvl_med) / lvl_med) / 10.0
    log_features = [
        "OverTime_Yes",
        "JobSatisfaction",
        "WorkLifeBalance",
        "YearsAtCompany",
        "Income_Rel_Level_10pct",
        "DistanceFromHomeKm",
        "AbsenteeismDays",
        "Sales_Dept",
        "PerformanceScore",
    ]
    X_log_raw = df_log[log_features].to_numpy(dtype=float)
    y_att = (df_log["Attrition"] == "Yes").astype(float).to_numpy()
    X_log = np.column_stack([np.ones(len(df_log)), X_log_raw])

    def neg_log_lik(w: np.ndarray) -> float:
        z = np.clip(X_log @ w, -30.0, 30.0)
        p = 1.0 / (1.0 + np.exp(-z))
        p = np.clip(p, 1e-12, 1.0 - 1e-12)
        return float(-np.sum(y_att * np.log(p) + (1.0 - y_att) * np.log(1.0 - p)))

    def grad_nll(w: np.ndarray) -> np.ndarray:
        z = np.clip(X_log @ w, -30.0, 30.0)
        p = 1.0 / (1.0 + np.exp(-z))
        return X_log.T @ (p - y_att)

    opt = optimize.minimize(neg_log_lik, np.zeros(X_log.shape[1]), jac=grad_nll, method="BFGS")
    w_hat = opt.x
    z_hat = np.clip(X_log @ w_hat, -30.0, 30.0)
    p_hat = 1.0 / (1.0 + np.exp(-z_hat))
    W_diag = p_hat * (1.0 - p_hat)
    fisher_info = (X_log * W_diag[:, None]).T @ X_log
    cov_w = np.linalg.inv(fisher_info)
    se_w = np.sqrt(np.diag(cov_w))
    z_stats = w_hat / se_w
    p_logit = 2.0 * stats.norm.sf(np.abs(z_stats))

    ll_full = -neg_log_lik(w_hat)
    p_null = np.mean(y_att)
    ll_null = float(np.sum(y_att * np.log(p_null) + (1.0 - y_att) * np.log(1.0 - p_null)))
    mcfadden_r2 = 1.0 - (ll_full / ll_null)
    lr_chi2 = 2.0 * (ll_full - ll_null)
    lr_p = float(stats.chi2.sf(lr_chi2, df=len(log_features)))

    # 5-fold Stratified CV ROC-AUC
    cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
    aucs = []
    for train_idx, test_idx in cv.split(X_log_raw, y_att):
        clf = LogisticRegression(max_iter=2000, C=1e6)
        clf.fit(X_log_raw[train_idx], y_att[train_idx])
        probs = clf.predict_proba(X_log_raw[test_idx])[:, 1]
        aucs.append(roc_auc_score(y_att[test_idx], probs))
    mean_cv_auc = float(np.mean(aucs))
    in_sample_auc = float(roc_auc_score(y_att, p_hat))

    log_rows = []
    for idx_name, nm in enumerate(["Intercept"] + log_features):
        or_val = float(np.exp(w_hat[idx_name]))
        or_low = float(np.exp(w_hat[idx_name] - 1.96 * se_w[idx_name]))
        or_high = float(np.exp(w_hat[idx_name] + 1.96 * se_w[idx_name]))
        log_rows.append(
            {
                "Model": "Logistic_Attrition",
                "Term": nm,
                "Estimate_B": round(float(w_hat[idx_name]), 5),
                "SE": round(float(se_w[idx_name]), 5),
                "Stat_t_or_z": round(float(z_stats[idx_name]), 3),
                "p_value": float(p_logit[idx_name]),
                "Std_Beta_or_OR": round(or_val, 4),
                "CI_95_Low": round(or_low, 4),
                "CI_95_High": round(or_high, 4),
                "VIF": np.nan,
                "Model_Fit_Summary": f"McFadden_R2={mcfadden_r2:.4f}, LR_chi2={lr_chi2:.2f} (p={lr_p:.2e}), AUC={in_sample_auc:.3f}, 5fold_CV_AUC={mean_cv_auc:.3f}",
            }
        )

    reg_df = pd.DataFrame(ols_rows + log_rows)

    # Add summary rows for H6 & H7 into main hypothesis table
    results.append(
        {
            "Hypothesis_ID": "H6_OLS_Performance",
            "Test_Category": "Multiple Linear Regression",
            "Metric_or_Comparison": "PerformanceScore ~ Engagement + Training + JobLevel + OT + Burnout + Absence + Tenure",
            "N_Group1": n_obs,
            "N_Group2": p_feat,
            "Group1_Mean_Median": f"R2={r2:.4f}",
            "Group2_Mean_Median": f"Adj R2={adj_r2:.4f}",
            "Normality_Min_p": float(stats.shapiro(resid)[1]),
            "Levene_p": np.nan,
            "Primary_Test": "OLS F-test",
            "Test_Statistic": f"F({p_feat}, {n_obs - p_feat - 1})={f_reg:.2f}",
            "p_value": f_reg_p,
            "Secondary_p": np.nan,
            "Effect_Size": f"R2={r2:.4f} | RMSE={rmse:.3f}",
            "Significant_0.05": "Reject H0" if f_reg_p < 0.05 else "Fail to Reject H0",
        }
    )
    results.append(
        {
            "Hypothesis_ID": "H7_Logistic_Attrition",
            "Test_Category": "Logistic Regression",
            "Metric_or_Comparison": "Attrition ~ OverTime + JobSat + WLB + Tenure + Income + Dist + Absence + Sales + Perf",
            "N_Group1": int(np.sum(y_att)),
            "N_Group2": int(len(y_att) - np.sum(y_att)),
            "Group1_Mean_Median": f"In-sample AUC={in_sample_auc:.3f}",
            "Group2_Mean_Median": f"5-Fold CV AUC={mean_cv_auc:.3f}",
            "Normality_Min_p": np.nan,
            "Levene_p": np.nan,
            "Primary_Test": "Likelihood Ratio Chi-Square",
            "Test_Statistic": f"LR_chi2(df={len(log_features)})={lr_chi2:.2f}",
            "p_value": lr_p,
            "Secondary_p": np.nan,
            "Effect_Size": f"McFadden R2={mcfadden_r2:.4f} | CV AUC={mean_cv_auc:.3f}",
            "Significant_0.05": "Reject H0" if lr_p < 0.05 else "Fail to Reject H0",
        }
    )

    hyp_df = pd.DataFrame(results)

    # Pairwise post-hoc for Department MonthlyIncome & PerformanceScore (Holm-Bonferroni)
    posthoc_rows = []
    for metric in ["MonthlyIncome", "PerformanceScore"]:
        pairs = []
        raw_ps = []
        for i in range(len(depts)):
            for j in range(i + 1, len(depts)):
                d1, d2 = depts[i], depts[j]
                g1 = df.loc[df["Department"] == d1, metric].to_numpy(dtype=float)
                g2 = df.loc[df["Department"] == d2, metric].to_numpy(dtype=float)
                u_s, u_p = stats.mannwhitneyu(g1, g2, alternative="two-sided")
                pairs.append((d1, d2, float(np.median(g1)), float(np.median(g2)), float(u_s), float(u_p)))
                raw_ps.append(float(u_p))
        adj_ps = holm_bonferroni(raw_ps)
        for (d1, d2, m1, m2, u_s, raw_p), adj_p in zip(pairs, adj_ps):
            posthoc_rows.append(
                {
                    "Metric": metric,
                    "Dept_1": d1,
                    "Dept_2": d2,
                    "Median_1": round(m1, 2),
                    "Median_2": round(m2, 2),
                    "MannWhitney_U": round(u_s, 1),
                    "Raw_p": raw_p,
                    "Holm_Adjusted_p": adj_p,
                    "Significant_0.05": "Yes" if adj_p < 0.05 else "No",
                }
            )
    posthoc_df = pd.DataFrame(posthoc_rows)
    return hyp_df, reg_df, posthoc_df


def detect_anomalies(df: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Identify compensation outliers, absenteeism burnout spikes, and high-performer flight risks."""
    df_a = df.copy()
    level_medians = df_a.groupby("JobLevel")["MonthlyIncome"].transform("median")
    level_q1 = df_a.groupby("JobLevel")["MonthlyIncome"].transform(lambda s: s.quantile(0.25))
    level_q3 = df_a.groupby("JobLevel")["MonthlyIncome"].transform(lambda s: s.quantile(0.75))
    level_iqr = level_q3 - level_q1

    df_a["Level_Median_Income"] = level_medians
    df_a["Income_Rel_Level_Pct"] = np.round(100.0 * (df_a["MonthlyIncome"] - level_medians) / level_medians, 2)
    df_a["Salary_Outlier_High"] = df_a["MonthlyIncome"] > (level_q3 + 1.5 * level_iqr)

    abs_mean = float(df_a["AbsenteeismDays"].mean())
    abs_sd = float(df_a["AbsenteeismDays"].std(ddof=1))
    abs_fence = abs_mean + 3.0 * abs_sd
    df_a["Absenteeism_Spike"] = df_a["AbsenteeismDays"] > abs_fence

    df_a["HighPerf_Underpaid_Risk"] = (df_a["PerformanceScore"] >= 4.0) & (df_a["Income_Rel_Level_Pct"] <= -12.0)

    flagged = df_a[
        df_a["Salary_Outlier_High"] | df_a["Absenteeism_Spike"] | df_a["HighPerf_Underpaid_Risk"]
    ].copy()

    def build_flag_reason(row: pd.Series) -> str:
        reasons = []
        if row["Salary_Outlier_High"]:
            reasons.append("Within-Level Salary Upper Outlier (>Q3+1.5*IQR)")
        if row["Absenteeism_Spike"]:
            reasons.append(f"Absenteeism Burnout Spike (Z>3, >{abs_fence:.1f} days)")
        if row["HighPerf_Underpaid_Risk"]:
            reasons.append("High-Performer Under-Compensated Flight Risk")
        return "; ".join(reasons)

    flagged["Anomaly_Category"] = flagged.apply(build_flag_reason, axis=1)

    # Compute summary stats for each anomaly group
    hp_under_att = float((df_a.loc[df_a["HighPerf_Underpaid_Risk"], "Attrition"] == "Yes").mean())
    hp_fair_mask = (df_a["PerformanceScore"] >= 4.0) & (~df_a["HighPerf_Underpaid_Risk"])
    hp_fair_att = float((df_a.loc[hp_fair_mask, "Attrition"] == "Yes").mean())

    ot_gt22 = df_a[df_a["AvgMonthlyOvertimeHours"] > 22]
    ot_1_22 = df_a[(df_a["AvgMonthlyOvertimeHours"] > 0) & (df_a["AvgMonthlyOvertimeHours"] <= 22)]
    ot_0 = df_a[df_a["AvgMonthlyOvertimeHours"] == 0]

    anomaly_summary = {
        "salary_outliers_count": int(df_a["Salary_Outlier_High"].sum()),
        "absenteeism_fence_days": round(abs_fence, 2),
        "absenteeism_spikes_count": int(df_a["Absenteeism_Spike"].sum()),
        "absenteeism_spike_ot_mean": round(float(df_a.loc[df_a["Absenteeism_Spike"], "AvgMonthlyOvertimeHours"].mean()), 2),
        "absenteeism_normal_ot_mean": round(float(df_a.loc[~df_a["Absenteeism_Spike"], "AvgMonthlyOvertimeHours"].mean()), 2),
        "high_perf_underpaid_count": int(df_a["HighPerf_Underpaid_Risk"].sum()),
        "high_perf_underpaid_attrition_pct": round(100.0 * hp_under_att, 2),
        "high_perf_fairpaid_count": int(hp_fair_mask.sum()),
        "high_perf_fairpaid_attrition_pct": round(100.0 * hp_fair_att, 2),
        "ot_0_perf_mean": round(float(ot_0["PerformanceScore"].mean()), 3),
        "ot_1_22_perf_mean": round(float(ot_1_22["PerformanceScore"].mean()), 3),
        "ot_gt22_perf_mean": round(float(ot_gt22["PerformanceScore"].mean()), 3),
        "ot_gt22_attrition_pct": round(100.0 * (ot_gt22["Attrition"] == "Yes").mean(), 2),
        "ot_1_22_attrition_pct": round(100.0 * (ot_1_22["Attrition"] == "Yes").mean(), 2),
        "ot_0_attrition_pct": round(100.0 * (ot_0["Attrition"] == "Yes").mean(), 2),
    }

    cols_out = [
        "EmployeeID",
        "Department",
        "JobRole",
        "JobLevel",
        "MonthlyIncome",
        "Level_Median_Income",
        "Income_Rel_Level_Pct",
        "PerformanceScore",
        "AvgMonthlyOvertimeHours",
        "AbsenteeismDays",
        "WorkLifeBalance",
        "Attrition",
        "Anomaly_Category",
    ]
    return flagged[cols_out].sort_values(["Anomaly_Category", "MonthlyIncome"], ascending=[True, False]), anomaly_summary


def generate_charts(df: pd.DataFrame, charts_dir: Path, anomaly_summary: dict[str, Any]) -> None:
    """Create 6 publication-quality multi-panel charts for the report."""
    charts_dir.mkdir(parents=True, exist_ok=True)

    # 1. Distributions & Normality Panel
    fig, axes = plt.subplots(2, 2, figsize=(13, 9))
    dist_specs = [
        ("MonthlyIncome", "Monthly Income (USD) — Right-Skewed", PALETTE["primary"]),
        ("PerformanceScore", "Performance Score (1.0–5.0) — Near-Normal", PALETTE["success"]),
        ("YearsAtCompany", "Years at Company — Right-Skewed", PALETTE["secondary"]),
        ("AbsenteeismDays", "Absenteeism Days/Year — Right-Skewed + Tail Spikes", PALETTE["accent"]),
    ]
    for ax, (col, title, color) in zip(axes.flat, dist_specs):
        s = df[col].to_numpy(dtype=float)
        sns.histplot(s, bins=28, kde=True, stat="density", color=color, alpha=0.55, ax=ax, edgecolor="white")
        xs = np.linspace(s.min(), s.max(), 200)
        ax.plot(xs, stats.norm.pdf(xs, np.mean(s), np.std(s, ddof=1)), "k--", lw=1.4, label="Normal Fit")
        ax.axvline(np.mean(s), color="#C1292E", ls="-", lw=1.6, label=f"Mean: {np.mean(s):.2f}")
        ax.axvline(np.median(s), color="#1D3557", ls=":", lw=1.8, label=f"Median: {np.median(s):.2f}")
        skew_v = stats.skew(s, bias=False)
        sw_p = stats.shapiro(s)[1]
        ax.set_title(f"{title}\n(Skew={skew_v:.2f}, Shapiro p={sw_p:.2e})", fontsize=10.5, fontweight="bold")
        ax.set_xlabel(col)
        ax.legend(fontsize=8.5, frameon=True)
    fig.suptitle("Figure 1: Distribution Shape, Central Tendency & Normality Diagnostics (N = 1,470)", fontsize=13, fontweight="bold", y=0.99)
    fig.tight_layout()
    fig.savefig(charts_dir / "fig1_distributions_normality.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # 2. Box & Violin Plots (Group Comparisons)
    fig, axes = plt.subplots(1, 3, figsize=(15, 5.2))
    sns.boxplot(
        data=df,
        x="Department",
        y="MonthlyIncome",
        hue="Attrition",
        palette={"No": PALETTE["secondary"], "Yes": PALETTE["danger"]},
        ax=axes[0],
        fliersize=3.5,
    )
    axes[0].set_title("Monthly Income by Department & Attrition", fontweight="bold", fontsize=10.5)
    axes[0].tick_params(axis="x", rotation=18)
    axes[0].set_ylabel("Monthly Income (USD)")

    sns.violinplot(
        data=df,
        x="OverTime",
        y="PerformanceScore",
        hue="Attrition",
        split=True,
        inner="quartile",
        palette={"No": PALETTE["success"], "Yes": PALETTE["accent"]},
        ax=axes[1],
    )
    axes[1].set_title("Performance Distribution by OverTime & Attrition", fontweight="bold", fontsize=10.5)
    axes[1].set_ylabel("Performance Score (1.0–5.0)")

    sns.boxplot(
        data=df,
        x="JobSatisfaction",
        y="AbsenteeismDays",
        hue="OverTime",
        palette={"No": "#74C69D", "Yes": PALETTE["danger"]},
        ax=axes[2],
        fliersize=3.5,
    )
    axes[2].set_title("Absenteeism Days by Job Satisfaction & OverTime", fontweight="bold", fontsize=10.5)
    axes[2].set_xlabel("Job Satisfaction (1=Low to 4=Very High)")
    axes[2].set_ylabel("Absenteeism Days / Year")

    fig.suptitle("Figure 2: Variability, Dispersion & Group Comparisons Across Key HR Dimensions", fontsize=13, fontweight="bold", y=1.02)
    fig.tight_layout()
    fig.savefig(charts_dir / "fig2_boxplots_group_comparisons.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # 3. Correlation Heatmap (Spearman rho lower triangle)
    corr_cols = [
        "Age",
        "JobLevel",
        "TotalWorkingYears",
        "YearsAtCompany",
        "MonthlyIncome",
        "PercentSalaryHike",
        "PerformanceScore",
        "EngagementScore",
        "TrainingHoursLastYear",
        "AvgMonthlyOvertimeHours",
        "JobSatisfaction",
        "WorkLifeBalance",
        "AbsenteeismDays",
        "DistanceFromHomeKm",
    ]
    df_c = df[corr_cols].copy()
    df_c["Attrition_Flag"] = (df["Attrition"] == "Yes").astype(int)
    spear = df_c.corr(method="spearman")
    mask = np.triu(np.ones_like(spear, dtype=bool))
    fig, ax = plt.subplots(figsize=(12.5, 9.5))
    sns.heatmap(
        spear,
        mask=mask,
        annot=True,
        fmt=".2f",
        cmap="RdBu_r",
        center=0,
        vmin=-0.8,
        vmax=0.95,
        linewidths=0.5,
        cbar_kws={"label": "Spearman Rank Correlation (rho)"},
        ax=ax,
        annot_kws={"size": 8.5},
    )
    ax.set_title("Figure 3: Spearman Rank Correlation Matrix Across HR Metrics & Attrition (N = 1,470)", fontsize=12.5, fontweight="bold", pad=14)
    plt.xticks(rotation=35, ha="right")
    fig.tight_layout()
    fig.savefig(charts_dir / "fig3_correlation_heatmaps.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # 4. Scatter Plots & Regression Trends
    fig, axes = plt.subplots(2, 2, figsize=(13.5, 9.5))
    # 4a: Engagement vs PerformanceScore
    sns.regplot(
        data=df,
        x="EngagementScore",
        y="PerformanceScore",
        scatter_kws={"alpha": 0.35, "s": 22, "color": PALETTE["secondary"]},
        line_kws={"color": PALETTE["danger"], "lw": 2.2},
        ax=axes[0, 0],
    )
    r_ep, p_ep = stats.pearsonr(df["EngagementScore"], df["PerformanceScore"])
    axes[0, 0].set_title(f"Engagement vs. Performance (Pearson r={r_ep:.3f}, p={p_ep:.2e})", fontweight="bold", fontsize=10.5)

    # 4b: TrainingHours vs PerformanceScore (with LOWESS / quadratic trend)
    sns.regplot(
        data=df,
        x="TrainingHoursLastYear",
        y="PerformanceScore",
        order=2,
        scatter_kws={"alpha": 0.35, "s": 22, "color": PALETTE["success"]},
        line_kws={"color": PALETTE["primary"], "lw": 2.2},
        ax=axes[0, 1],
    )
    rho_tp, p_tp = stats.spearmanr(df["TrainingHoursLastYear"], df["PerformanceScore"])
    axes[0, 1].set_title(f"Training Hours vs. Performance (Spearman rho={rho_tp:.3f}, p={p_tp:.2e})", fontweight="bold", fontsize=10.5)

    # 4c: TotalWorkingYears vs MonthlyIncome colored by Attrition
    for att_val, clr, lbl in [("No", PALETTE["secondary"], "Retained"), ("Yes", PALETTE["danger"], "Attrited")]:
        sub = df[df["Attrition"] == att_val]
        axes[1, 0].scatter(sub["TotalWorkingYears"], sub["MonthlyIncome"], alpha=0.45, s=22, color=clr, label=lbl)
    sns.regplot(
        data=df,
        x="TotalWorkingYears",
        y="MonthlyIncome",
        scatter=False,
        line_kws={"color": "black", "lw": 2.0, "ls": "--"},
        ax=axes[1, 0],
    )
    rho_wi, p_wi = stats.spearmanr(df["TotalWorkingYears"], df["MonthlyIncome"])
    axes[1, 0].set_title(f"Experience vs. Monthly Income (Spearman rho={rho_wi:.3f}, p={p_wi:.2e})", fontweight="bold", fontsize=10.5)
    axes[1, 0].legend(frameon=True)

    # 4d: AvgMonthlyOvertimeHours vs PerformanceScore (Overtime Burnout Curve for OT > 0)
    ot_pos = df[df["AvgMonthlyOvertimeHours"] > 0]
    sns.regplot(
        data=ot_pos,
        x="AvgMonthlyOvertimeHours",
        y="PerformanceScore",
        order=2,
        scatter_kws={"alpha": 0.45, "s": 24, "color": PALETTE["accent"]},
        line_kws={"color": PALETTE["danger"], "lw": 2.3},
        ax=axes[1, 1],
    )
    axes[1, 1].axvline(22, color="black", ls="--", lw=1.4, label="Burnout Threshold (22 hrs/mo)")
    axes[1, 1].set_title("Overtime Hours vs. Performance (Inverted-U Burnout Beyond 22h)", fontweight="bold", fontsize=10.5)
    axes[1, 1].legend(frameon=True)

    fig.suptitle("Figure 4: Bivariate Scatter & Regression Relationships Driving Performance and Compensation", fontsize=13, fontweight="bold", y=0.99)
    fig.tight_layout()
    fig.savefig(charts_dir / "fig4_scatter_regressions.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # 5. Categorical & Tenure Attrition Trends with 95% Wilson CIs
    fig, axes = plt.subplots(1, 3, figsize=(15.5, 5.2))
    # 5a: Department
    dept_order = df.groupby("Department")["Attrition"].apply(lambda s: (s == "Yes").mean()).sort_values(ascending=False).index.tolist()
    _plot_rate_bar(df, "Department", dept_order, axes[0], "Attrition Rate by Department (95% CI)", PALETTE["primary"])

    # 5b: OverTime
    _plot_rate_bar(df, "OverTime", ["No", "Yes"], axes[1], "Attrition Rate by OverTime Status (OR=3.7+)", PALETTE["danger"])

    # 5c: Tenure Cohort
    df_t = df.copy()
    df_t["TenureCohort"] = pd.cut(
        df_t["YearsAtCompany"],
        bins=[-1, 1, 3, 6, 10, 50],
        labels=["0-1 yr", "2-3 yrs", "4-6 yrs", "7-10 yrs", "11+ yrs"],
    )
    _plot_rate_bar(df_t, "TenureCohort", ["0-1 yr", "2-3 yrs", "4-6 yrs", "7-10 yrs", "11+ yrs"], axes[2], "Attrition Rate by Tenure Cohort", PALETTE["secondary"])

    fig.suptitle("Figure 5: Workforce Attrition Trends Across Department, Overtime, and Tenure Cohorts", fontsize=13, fontweight="bold", y=1.02)
    fig.tight_layout()
    fig.savefig(charts_dir / "fig5_attrition_trends_ci.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # 6. Anomaly & Outlier Diagnostic Panel
    fig, axes = plt.subplots(1, 3, figsize=(15.5, 5.2))
    # 6a: Within-Level Salary Outliers
    df_p = df.copy()
    lvl_med = df_p.groupby("JobLevel")["MonthlyIncome"].transform("median")
    lvl_q1 = df_p.groupby("JobLevel")["MonthlyIncome"].transform(lambda s: s.quantile(0.25))
    lvl_q3 = df_p.groupby("JobLevel")["MonthlyIncome"].transform(lambda s: s.quantile(0.75))
    sal_out = df_p["MonthlyIncome"] > (lvl_q3 + 1.5 * (lvl_q3 - lvl_q1))
    axes[0].scatter(df_p.loc[~sal_out, "JobLevel"] + np.random.default_rng(1).uniform(-0.15, 0.15, (~sal_out).sum()),
                    df_p.loc[~sal_out, "MonthlyIncome"], alpha=0.35, s=18, color=PALETTE["secondary"], label="Normal Range")
    axes[0].scatter(df_p.loc[sal_out, "JobLevel"], df_p.loc[sal_out, "MonthlyIncome"],
                    color=PALETTE["danger"], s=55, edgecolor="black", zorder=5, label=f"Outliers (n={sal_out.sum()})")
    axes[0].set_title("Within-Level Salary Upper-Tail Anomalies", fontweight="bold", fontsize=10.5)
    axes[0].set_xlabel("Job Level (1–5)")
    axes[0].set_ylabel("Monthly Income (USD)")
    axes[0].legend(frameon=True)

    # 6b: High-Performer Under-Compensated Flight Risk Quadrant
    rel_pct = 100.0 * (df_p["MonthlyIncome"] - lvl_med) / lvl_med
    risk_mask = (df_p["PerformanceScore"] >= 4.0) & (rel_pct <= -12.0)
    axes[1].scatter(rel_pct[~risk_mask], df_p.loc[~risk_mask, "PerformanceScore"], alpha=0.30, s=18, color=PALETTE["neutral"], label="Other Employees")
    axes[1].scatter(rel_pct[risk_mask], df_p.loc[risk_mask, "PerformanceScore"], alpha=0.80, s=35, color=PALETTE["danger"],
                    label=f"Flight-Risk Quadrant (n={risk_mask.sum()}, Att={anomaly_summary['high_perf_underpaid_attrition_pct']:.1f}%)")
    axes[1].axvline(-12.0, color="black", ls="--", lw=1.2)
    axes[1].axhline(4.0, color="black", ls="--", lw=1.2)
    axes[1].set_title("High-Performer Compensation Compression Quadrant", fontweight="bold", fontsize=10.5)
    axes[1].set_xlabel("Relative Income vs. Job-Level Median (%)")
    axes[1].set_ylabel("Performance Score")
    axes[1].legend(fontsize=8.2, frameon=True, loc="lower right")

    # 6c: Absenteeism Spikes vs Overtime Hours
    abs_fence = anomaly_summary["absenteeism_fence_days"]
    abs_spike = df_p["AbsenteeismDays"] > abs_fence
    axes[2].scatter(df_p.loc[~abs_spike, "AvgMonthlyOvertimeHours"], df_p.loc[~abs_spike, "AbsenteeismDays"],
                    alpha=0.35, s=18, color=PALETTE["secondary"], label="Normal Absenteeism")
    axes[2].scatter(df_p.loc[abs_spike, "AvgMonthlyOvertimeHours"], df_p.loc[abs_spike, "AbsenteeismDays"],
                    color=PALETTE["danger"], s=50, edgecolor="black", label=f"Burnout Spikes (n={abs_spike.sum()})")
    axes[2].axhline(abs_fence, color="black", ls="--", lw=1.2, label=f"Z > 3.0 Threshold ({abs_fence:.1f}d)")
    axes[2].set_title("Absenteeism Spikes vs. Monthly Overtime Hours", fontweight="bold", fontsize=10.5)
    axes[2].set_xlabel("Avg Monthly Overtime Hours")
    axes[2].set_ylabel("Absenteeism Days / Year")
    axes[2].legend(fontsize=8.2, frameon=True)

    fig.suptitle("Figure 6: Statistical Anomaly Detection — Salary Outliers, Flight-Risk Quadrants & Burnout Spikes", fontsize=13, fontweight="bold", y=1.02)
    fig.tight_layout()
    fig.savefig(charts_dir / "fig6_anomalies_diagnostics.png", dpi=300, bbox_inches="tight")
    plt.close(fig)


def _plot_rate_bar(df: pd.DataFrame, col: str, order: list[str], ax: plt.Axes, title: str, color: str) -> None:
    rates, err_low, err_high, counts = [], [], [], []
    for cat in order:
        sub = df[df[col] == cat]
        n = len(sub)
        k = int((sub["Attrition"] == "Yes").sum())
        p = k / n if n > 0 else 0.0
        lo, hi = wilson_ci(k, n)
        rates.append(100.0 * p)
        err_low.append(100.0 * (p - lo))
        err_high.append(100.0 * (hi - p))
        counts.append(n)
    x = np.arange(len(order))
    bars = ax.bar(x, rates, yerr=[err_low, err_high], capsize=5, color=color, alpha=0.85, edgecolor="black", linewidth=0.7)
    for bar, r, n in zip(bars, rates, counts):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 1.8, f"{r:.1f}%\n(n={n})", ha="center", va="bottom", fontsize=8.5)
    ax.set_xticks(x)
    ax.set_xticklabels(order, rotation=15 if len(order) > 3 else 0)
    ax.set_ylim(0, max(rates) + 12)
    ax.set_ylabel("Attrition Rate (%)")
    ax.set_title(title, fontweight="bold", fontsize=10.5)


def export_styled_excel(
    out_path: Path,
    sheets: dict[str, pd.DataFrame],
) -> None:
    """Export multiple DataFrames to a professionally formatted Excel workbook."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        for sheet_name, df_sheet in sheets.items():
            safe_name = sheet_name[:31]
            df_sheet.to_excel(writer, sheet_name=safe_name, index=isinstance(df_sheet.index, pd.Index) and df_sheet.index.name is not None or sheet_name.startswith("Corr_"))

    wb = openpyxl.load_workbook(out_path)
    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    header_font = Font(name="Calibri", size=10.5, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    stripe_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9E2EC"),
        right=Side(style="thin", color="D9E2EC"),
        top=Side(style="thin", color="D9E2EC"),
        bottom=Side(style="thin", color="D9E2EC"),
    )

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        for col_idx in range(1, ws.max_column + 1):
            max_len = 0
            col_letter = get_column_letter(col_idx)
            for row_idx in range(1, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.border = thin_border
                if row_idx == 1:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.font = body_font
                    if row_idx % 2 == 0:
                        cell.fill = stripe_fill
                    if isinstance(cell.value, float) and (abs(cell.value) < 0.001 and cell.value != 0):
                        cell.number_format = "0.00E+00"
                val_str = str(cell.value) if cell.value is not None else ""
                max_len = max(max_len, len(val_str))
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 38)
        ws.row_dimensions[1].height = 26

    wb.save(out_path)


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    data_path = root / "data" / "hr_analytics_week1_cleaned.csv"
    out_dir = root / "outputs"
    charts_dir = out_dir / "charts"
    out_dir.mkdir(parents=True, exist_ok=True)

    df = pd.read_csv(data_path)

    desc_df = compute_descriptive_stats(df)
    grouped_df = compute_grouped_summaries(df)
    pearson_mat, spearman_mat, corr_focus_df = run_correlation_analysis(df)
    hyp_df, reg_df, posthoc_df = run_hypothesis_tests(df)
    anomalies_df, anomaly_summary = detect_anomalies(df)

    generate_charts(df, charts_dir, anomaly_summary)

    excel_path = out_dir / "Week2_HR_Analysis_Outputs.xlsx"
    export_styled_excel(
        excel_path,
        {
            "Descriptive_Stats": desc_df,
            "Grouped_Summaries": grouped_df,
            "Focus_Correlations": corr_focus_df,
            "Corr_Pearson": pearson_mat,
            "Corr_Spearman": spearman_mat,
            "Hypothesis_Tests": hyp_df,
            "Dept_PostHoc": posthoc_df,
            "Regression_Models": reg_df,
            "Anomalies_Detected": anomalies_df,
            "Raw_Dataset": df,
        },
    )

    summary = {
        "n_rows": int(len(df)),
        "n_cols": int(df.shape[1]),
        "missing_values": int(df.isna().sum().sum()),
        "attrition_count": int((df["Attrition"] == "Yes").sum()),
        "attrition_rate_pct": round(100.0 * (df["Attrition"] == "Yes").mean(), 2),
        "overtime_rate_pct": round(100.0 * (df["OverTime"] == "Yes").mean(), 2),
        "anomaly_summary": anomaly_summary,
        "descriptive": desc_df.to_dict(orient="records"),
        "grouped": grouped_df.to_dict(orient="records"),
        "focus_correlations": corr_focus_df.to_dict(orient="records"),
        "hypotheses": hyp_df.to_dict(orient="records"),
        "posthoc": posthoc_df.to_dict(orient="records"),
        "regression": reg_df.to_dict(orient="records"),
    }
    json_path = out_dir / "analysis_summary.json"
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(summary, f, indent=2)

    print(f"Analysis complete. Excel saved to: {excel_path}")
    print(f"Summary JSON saved to: {json_path}")
    print(f"Charts saved to: {charts_dir}")
    print(f"Total anomalies flagged: {len(anomalies_df)}")


if __name__ == "__main__":
    main()
