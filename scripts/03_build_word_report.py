"""
03_build_word_report.py
-----------------------
Builds the formal Week 2 HR Statistical Analysis & Trend Identification Word report
(`outputs/Week2_HR_Statistical_Analysis_Report.docx`) directly from
`outputs/analysis_summary.json` and the 6 PNG figures in `outputs/charts/`.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

NAVY = RGBColor(0x1B, 0x36, 0x5D)
TEAL = RGBColor(0x2E, 0x86, 0xAB)
DARK_TEXT = RGBColor(0x22, 0x22, 0x22)
MUTED = RGBColor(0x55, 0x5E, 0x68)
DANGER = RGBColor(0xC1, 0x29, 0x2E)


def fmt_p(p: float | None) -> str:
    if p is None or (isinstance(p, float) and p != p):
        return "-"
    if p < 1e-4:
        return f"{p:.2e}"
    return f"{p:.4f}"


def set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=70, bottom=70, left=100, right=100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="1B365D"/>'
        '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="1B365D"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D9E2EC"/>'
        '<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def add_page_number_footer(section) -> None:
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run_lbl = p.add_run("Week 2 HR Statistical Analysis Report  |  Page ")
    run_lbl.font.size = Pt(8.5)
    run_lbl.font.color.rgb = MUTED

    fld1 = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w"))
    p._p.append(fld1)
    run_of = p.add_run(" of ")
    run_of.font.size = Pt(8.5)
    run_of.font.color.rgb = MUTED
    fld2 = parse_xml(r'<w:fldSimple %s w:instr="NUMPAGES"/>' % nsdecls("w"))
    p._p.append(fld2)

    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hrun = hp.add_run("HR Analytics — Statistical Analysis & Trend Identification")
    hrun.font.size = Pt(8.5)
    hrun.font.color.rgb = MUTED


def add_heading_1(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(15)
    run.font.bold = True
    run.font.color.rgb = NAVY
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="3" w:color="2E86AB"/></w:pBdr>')
    pPr.append(pBdr)


def add_heading_2(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.color.rgb = TEAL


def add_body(doc: Document, text: str, bold_prefix: str | None = None, space_after: int = 5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(10.5)
        rb.font.bold = True
        rb.font.color.rgb = DARK_TEXT
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.color.rgb = DARK_TEXT


def add_bullet(doc: Document, bold_prefix: str, text: str) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(bold_prefix)
    rb.font.name = "Calibri"
    rb.font.size = Pt(10.5)
    rb.font.bold = True
    rb.font.color.rgb = NAVY
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.color.rgb = DARK_TEXT


def add_callout(doc: Document, title: str, body: str, fill_hex: str = "EEF4F8") -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=110, bottom=110, left=160, right=140)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        '<w:left w:val="single" w:sz="24" w:space="0" w:color="1B365D"/>'
        '<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
        "</w:tcBorders>"
    )
    tcPr.append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title + "\n")
    rt.font.name = "Calibri"
    rt.font.size = Pt(10.5)
    rt.font.bold = True
    rt.font.color.rgb = NAVY
    rb = p.add_run(body)
    rb.font.name = "Calibri"
    rb.font.size = Pt(10)
    rb.font.color.rgb = DARK_TEXT
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    font_size: float = 8.5,
) -> None:
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Repeat header row across pages
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for c_idx, h in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        set_cell_shading(cell, "1B365D")
        set_cell_margins(cell, top=80, bottom=80, left=75, right=75)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths:
            cell.width = Inches(col_widths[c_idx])

    for r_idx, row in enumerate(rows):
        row_obj = tbl.rows[r_idx + 1]
        trPr_r = row_obj._tr.get_or_add_trPr()
        trPr_r.append(OxmlElement("w:cantSplit"))
        bg = "F4F7FA" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx + 1, c_idx)
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=55, bottom=55, left=75, right=75)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_TEXT
            if c_idx == 0:
                r.font.bold = True
            if col_widths:
                cell.width = Inches(col_widths[c_idx])

    doc.add_paragraph().paragraph_format.space_after = Pt(3)


def add_figure(doc: Document, img_path: Path, caption: str, width_in: float = 6.5) -> None:
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(7)
    r = p_cap.add_run(caption)
    r.font.name = "Calibri"
    r.font.size = Pt(9)
    r.font.italic = True
    r.font.color.rgb = MUTED


def add_code_block(doc: Document, title: str, code: str) -> None:
    add_heading_2(doc, title)
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, "F5F7F9")
    set_cell_margins(cell, top=90, bottom=90, left=120, right=120)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.05
    r = p.add_run(code)
    r.font.name = "Consolas"
    r.font.size = Pt(7.5)
    r.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def build_report(summary: dict[str, Any], root: Path) -> Path:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    section.different_first_page_header_footer = True
    add_page_number_footer(section)

    charts_dir = root / "outputs" / "charts"
    anom = summary["anomaly_summary"]

    # Helper lookups
    desc_map = {d["Metric"]: d for d in summary["descriptive"]}
    hyp_map = {h["Hypothesis_ID"] + "_" + h["Metric_or_Comparison"]: h for h in summary["hypotheses"]}

    def find_hyp(prefix: str, contains: str = "") -> dict[str, Any]:
        for h in summary["hypotheses"]:
            if h["Hypothesis_ID"] == prefix and (not contains or contains in h["Metric_or_Comparison"]):
                return h
        raise KeyError((prefix, contains))

    # ================= COVER PAGE =================
    for _ in range(3):
        doc.add_paragraph()

    p_tag = doc.add_paragraph()
    p_tag.alignment = WD_ALIGN_PARAGRAPH.LEFT
    rt = p_tag.add_run("WEEK 2 DELIVERABLE  |  HUMAN RESOURCES ANALYTICS")
    rt.font.name = "Calibri"
    rt.font.size = Pt(11)
    rt.font.bold = True
    rt.font.color.rgb = TEAL

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(6)
    p_title.paragraph_format.space_after = Pt(8)
    r_title = p_title.add_run("Statistical Analysis & Trend Identification in Workforce Performance, Compensation, and Attrition")
    r_title.font.name = "Calibri"
    r_title.font.size = Pt(24)
    r_title.font.bold = True
    r_title.font.color.rgb = NAVY

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_after = Pt(18)
    r_sub = p_sub.add_run(
        "A comprehensive descriptive, visual, inferential, and anomaly-detection study on the cleaned "
        "Week 1 HR Analytics dataset (N = 1,470 employees across 24 workforce attributes), translating "
        "statistical evidence into actionable talent-retention and productivity strategies."
    )
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(12)
    r_sub.font.color.rgb = MUTED

    add_styled_table(
        doc,
        ["Report Metadata", "Specification"],
        [
            ["Dataset Analyzed", "data/hr_analytics_week1_cleaned.csv (1,470 rows × 24 columns; 0 missing values)"],
            ["Analytical Scope", "Descriptive Profiling, Distribution Diagnostics, Bivariate/Multivariate Inference & Anomaly Detection"],
            ["Statistical Toolchain", "Python 3.11 (SciPy 1.17, Pandas 3.0, NumPy 2.4, Scikit-Learn 1.9, Matplotlib 3.11, Seaborn 0.13)"],
            ["Reproducibility Seed", "Deterministic SEED = 42 across dataset generation & 5-fold cross-validation"],
            ["Companion Deliverables", "Week2_HR_Analysis_Outputs.xlsx (10 sheets) & Week2_HR_Statistical_Analysis.ipynb"],
        ],
        col_widths=[2.1, 4.8],
        font_size=9.5,
    )

    doc.add_page_break()

    # ================= 1. EXECUTIVE SUMMARY =================
    add_heading_1(doc, "1. Executive Summary & Core Workforce Findings")
    add_body(
        doc,
        "This report presents a rigorous statistical investigation of organizational HR data prepared in Week 1, "
        f"encompassing {summary['n_rows']:,} full-time employee records across 4 departments (Research & Development, "
        "Sales, Operations, and Human Resources) and 24 demographic, compensation, engagement, workload, and "
        "performance attributes. Combining parametric and non-parametric descriptive statistics, diagnostic "
        "visualizations, seven formal hypothesis test suites, multivariate regression modeling, and multi-criteria "
        "anomaly detection, this analysis uncovers the structural drivers of employee performance and voluntary attrition.",
    )

    inc_d = desc_map["MonthlyIncome"]
    perf_d = desc_map["PerformanceScore"]
    h3 = find_hyp("H3_OverTime_Attrition")
    h6 = find_hyp("H6_OLS_Performance")
    h7 = find_hyp("H7_Logistic_Attrition")
    log_terms = {r["Term"]: r for r in summary["regression"] if r["Model"] == "Logistic_Attrition"}

    add_styled_table(
        doc,
        ["Executive KPI", "Observed Value", "Statistical Context & Business Implication"],
        [
            ["Total Workforce Analyzed", f"{summary['n_rows']:,} employees", "Zero missing values (100% Week 1 data completeness across 24 fields)"],
            ["Overall Attrition Rate", f"{summary['attrition_rate_pct']:.2f}% ({summary['attrition_count']})", "Significantly elevated in Sales (28.33%) vs. R&D (14.92%), chi2 p = 9.18e-07"],
            ["Monthly Income (Median / Mean)", f"${inc_d['Median']:,.0f} / ${inc_d['Mean']:,.0f}", f"Strongly right-skewed (Skew={inc_d['Skewness']:.2f}, IQR=${inc_d['IQR']:,.0f}); non-normal"],
            ["Performance Score (Mean ± SD)", f"{perf_d['Mean']:.3f} ± {perf_d['SD']:.3f}", f"Symmetric & normal (Shapiro p={perf_d['Shapiro_p']:.3f}); driven by Engagement & Training"],
            ["Overtime Attrition Odds Ratio", "OR = 4.70 (95% CI: 3.58–6.16)", f"38.94% attrition on OverTime vs. 11.95% without ({h3['Test_Statistic']}, p=7.65e-32)"],
            ["Overtime Burnout Threshold", "> 22 hours / month", f"Performance drops from {anom['ot_1_22_perf_mean']:.3f} (1–22h) to {anom['ot_gt22_perf_mean']:.3f} (>22h); attrition hits {anom['ot_gt22_attrition_pct']:.1f}%"],
            ["High-Performer Flight Risk", f"{anom['high_perf_underpaid_count']} employees flagged", f"{anom['high_perf_underpaid_attrition_pct']:.2f}% attrition among underpaid top performers vs. {anom['high_perf_fairpaid_attrition_pct']:.2f}% peers"],
            ["Multivariate Predictive Power", f"OLS R2=0.368 | {h7['Group2_Mean_Median']}", f"Performance OLS (p={fmt_p(h6['p_value'])}) & Attrition Logit (p={fmt_p(h7['p_value'])}) highly significant"],
        ],
        col_widths=[1.85, 1.85, 3.2],
        font_size=8.8,
    )

    add_callout(
        doc,
        "Strategic Headline Insight for HR Leadership",
        "Attrition is NOT driven by low performers leaving—average PerformanceScore is statistically indistinguishable "
        "between leavers (3.86) and stayers (3.89, Welch t = -1.124, p = 0.261). Instead, attrition is concentrated among "
        "overworked staff (OR = 4.70), Sales teams (28.33%), early-tenure employees, and high performers experiencing "
        f"compensation compression ({anom['high_perf_underpaid_attrition_pct']:.1f}% attrition when paid >=12% below job-level median).",
    )

    # ================= 2. DATA & METHODOLOGY =================
    add_heading_1(doc, "2. Dataset Architecture & Statistical Methodology Rationale")
    add_body(
        doc,
        "Before selecting statistical tests, each variable in `hr_analytics_week1_cleaned.csv` was audited for "
        "scale of measurement, missingness, distributional normality (Shapiro-Wilk W and D'Agostino-Pearson K2), "
        "and variance homogeneity (median-centered Levene's test). Applying parametric tests blindly to heavily skewed "
        "HR metrics such as salary, tenure, or absenteeism inflates Type I/II error rates; therefore, our methodology "
        "pairs assumption diagnostics with appropriate parametric and non-parametric tests.",
    )

    add_styled_table(
        doc,
        ["Analytical Dimension", "Primary Statistical Method", "Rationale & Assumption Alignment"],
        [
            ["Central Tendency & Spread", "Mean, SD, 95% CI + Median, IQR, MAD, 5% Trimmed Mean", "Normal metrics (Performance, Hike) are well-characterized by Mean/SD; right-skewed metrics (Income, Tenure, Absenteeism) require Median/IQR/MAD."],
            ["Normality & Outliers", "Shapiro-Wilk, D'Agostino-Pearson, IQR Fence & Z > 3.0", "Dual normality testing verifies distributional assumptions; Z > 3.0 cleanly isolates true extreme tails on zero-inflated counts (Absenteeism)."],
            ["Bivariate Correlations", "Pearson r (95% Fisher-z CI) & Spearman rho", "Pearson captures linear strength; Spearman rho validates monotonic associations invariant to outliers and skewed distributions."],
            ["Two-Group Comparisons", "Mann-Whitney U + Welch's t-test; Cohen's d & rank-biserial r", "Welch's t avoids equal-variance assumptions; Mann-Whitney U protects against non-normality; effect sizes separate practical from statistical significance."],
            ["Categorical Association", "Pearson Chi-Square, Fisher's Exact, Odds Ratio & Cramer's V", "Evaluates independence in contingency tables (OverTime x Attrition, Dept x Attrition) with exact CIs for risk quantification."],
            ["Multi-Group Comparisons", "Kruskal-Wallis H + One-way ANOVA; Holm-Bonferroni post-hoc", "Compares 4 departments without normality assumptions; Holm-Bonferroni controls family-wise Type I error across pairwise contrasts."],
            ["Multivariate Modeling", "OLS Multiple Regression (VIF) & MLE Logistic Regression (5-fold CV)", "Quantifies independent partial effects while controlling confounders (JobLevel, Tenure, Department) and assessing out-of-sample AUC."],
        ],
        col_widths=[1.6, 2.35, 2.95],
        font_size=8.6,
    )

    # ================= 3. DESCRIPTIVE STATISTICS =================
    add_heading_1(doc, "3. Descriptive Statistical Analysis & Distribution Profiling")
    add_body(
        doc,
        "Table 3.1 summarizes central tendency, variability, distribution shape, normality tests, and outlier counts "
        "across all 17 numeric HR metrics (N = 1,470). Only two metrics—`PerformanceScore` (W = 0.9984, p = 0.1785) and "
        "`PercentSalaryHike` (W = 0.9989, p = 0.4998)—pass the Shapiro-Wilk normality criterion at alpha = 0.05. All "
        "compensation, tenure, commute, overtime, and absenteeism variables exhibit statistically significant skewness "
        "(p < 0.001), confirming that median and IQR must accompany mean and SD in executive reporting.",
    )

    desc_rows = []
    for d in summary["descriptive"]:
        desc_rows.append(
            [
                d["Metric"],
                f"{d['Mean']:.2f}",
                f"{d['SD']:.2f}",
                f"{d['Median']:.2f}",
                f"{d['IQR']:.2f}",
                f"{d['Min']:.1f}–{d['Max']:.1f}",
                f"{d['CV_Pct']:.1f}%",
                f"{d['Skewness']:.2f}",
                fmt_p(d["Shapiro_p"]),
                f"{d['IQR_Outliers_Count']} ({d['Z_Outliers_gt3_Count']})",
            ]
        )

    add_styled_table(
        doc,
        ["Metric", "Mean", "SD", "Median", "IQR", "Min–Max", "CV%", "Skew", "Shapiro p", "Outliers IQR(Z>3)"],
        desc_rows,
        col_widths=[1.38, 0.55, 0.52, 0.58, 0.52, 0.85, 0.52, 0.48, 0.72, 0.78],
        font_size=7.6,
    )

    add_heading_2(doc, "3.1 Key Distribution Insights")
    add_bullet(
        doc,
        "Compensation Right-Skewness (MonthlyIncome): ",
        f"Monthly income ranges from ${inc_d['Min']:,.0f} to ${inc_d['Max']:,.0f} with a mean of ${inc_d['Mean']:,.2f} "
        f"(95% CI: ${inc_d['CI_95_Low']:,.0f}–${inc_d['CI_95_High']:,.0f}) substantially exceeding the median of ${inc_d['Median']:,.2f} "
        f"(Skewness = {inc_d['Skewness']:.2f}, Excess Kurtosis = {inc_d['Excess_Kurtosis']:.2f}). This $1,501 mean-median gap "
        "reflects hierarchical pay bands (JobLevels 4–5) and 66 upper-tail IQR outliers.",
    )
    add_bullet(
        doc,
        "Normal Performance Distribution (PerformanceScore): ",
        f"Performance follows a symmetric bell curve (Mean = {perf_d['Mean']:.3f}, Median = {perf_d['Median']:.3f}, "
        f"5% Trimmed Mean = {perf_d['Trimmed_Mean_5pct']:.3f}, Skewness = {perf_d['Skewness']:.3f}, CV = {perf_d['CV_Pct']:.2f}%), "
        "indicating well-calibrated quarterly appraisal standards without artificial rating inflation.",
    )
    add_bullet(
        doc,
        "Zero-Inflated & Extreme-Kurtosis Metrics: ",
        f"`AbsenteeismDays` exhibits extreme positive skew ({desc_map['AbsenteeismDays']['Skewness']:.2f}) and leptokurtic "
        f"peakedness (Excess Kurtosis = {desc_map['AbsenteeismDays']['Excess_Kurtosis']:.2f}): 90% of employees miss <= 4 days/year "
        f"(Median = 1 day), while 12 Z > 3.0 spikes reach up to 33 days. Similarly, `YearsSinceLastPromotion` (CV = {desc_map['YearsSinceLastPromotion']['CV_Pct']:.1f}%) "
        "shows a long stagnation tail up to 15 years.",
    )

    add_figure(
        doc,
        charts_dir / "fig1_distributions_normality.png",
        "Figure 1: Histogram, KDE, normal overlay, and mean vs. median divergence for four representative HR metrics (N = 1,470).",
    )

    add_heading_2(doc, "3.2 Grouped Workforce Profiles (Department, OverTime & Attrition)")
    grp_rows = []
    for g in summary["grouped"]:
        if g["Group_Variable"] in ("Department", "OverTime", "Attrition"):
            grp_rows.append(
                [
                    f"{g['Group_Variable']}: {g['Category']}",
                    f"{g['N']} ({g['Share_Pct']:.1f}%)",
                    f"{g['Attrition_Rate_Pct']:.2f}% [{g['Attrition_95CI_Low_Pct']:.1f}–{g['Attrition_95CI_High_Pct']:.1f}]",
                    f"${g['Income_Median']:,.0f} (${g['Income_Mean']:,.0f})",
                    f"{g['Perf_Mean']:.3f}",
                    f"{g['Engagement_Mean']:.2f}",
                    f"{g['Absenteeism_Mean']:.2f}d",
                    f"{g['Overtime_Hrs_Mean']:.1f}h",
                ]
            )
    add_styled_table(
        doc,
        ["Segment", "N (Share)", "Attrition % [95% CI]", "Income Med (Mean)", "Perf Mean", "Engage", "Absence", "OT Hrs"],
        grp_rows,
        col_widths=[1.55, 0.85, 1.35, 1.15, 0.55, 0.50, 0.50, 0.45],
        font_size=7.8,
    )

    add_figure(
        doc,
        charts_dir / "fig2_boxplots_group_comparisons.png",
        "Figure 2: Box and split-violin comparisons showing lower median income among leavers across departments, lower performance under overtime attrition, and rising absenteeism with low satisfaction + overtime.",
    )

    # ================= 4. CORRELATION ANALYSIS =================
    add_heading_1(doc, "4. Correlation & Bivariate Trend Analysis")
    add_body(
        doc,
        "To evaluate relationships between employee performance, compensation, attrition, and operational HR predictors, "
        "both Pearson product-moment correlation (r) and Spearman rank correlation (rho) were computed across all 1,470 records. "
        "Table 4.1 details the primary correlates of `PerformanceScore` and `Attrition`.",
    )

    perf_corrs = sorted(
        [c for c in summary["focus_correlations"] if c["Target"] == "PerformanceScore"],
        key=lambda x: abs(x["Spearman_rho"]),
        reverse=True,
    )[:10]
    corr_rows = [
        [
            "PerformanceScore",
            c["Predictor"],
            f"{c['Pearson_r']:+.4f} [{c['Pearson_95CI_Low']:+.3f}, {c['Pearson_95CI_High']:+.3f}]",
            fmt_p(c["Pearson_p"]),
            f"{c['Spearman_rho']:+.4f}",
            fmt_p(c["Spearman_p"]),
            c["Strength_Tier"],
        ]
        for c in perf_corrs
    ]
    att_corrs = sorted(
        [c for c in summary["focus_correlations"] if c["Target"] == "Attrition_Flag"],
        key=lambda x: abs(x["Spearman_rho"]),
        reverse=True,
    )[:5]
    for c in att_corrs:
        corr_rows.append(
            [
                "Attrition (1=Yes)",
                c["Predictor"],
                f"{c['Pearson_r']:+.4f} [{c['Pearson_95CI_Low']:+.3f}, {c['Pearson_95CI_High']:+.3f}]",
                fmt_p(c["Pearson_p"]),
                f"{c['Spearman_rho']:+.4f}",
                fmt_p(c["Spearman_p"]),
                c["Strength_Tier"],
            ]
        )

    add_styled_table(
        doc,
        ["Target", "Predictor", "Pearson r [95% CI]", "Pearson p", "Spearman rho", "Spearman p", "Strength"],
        corr_rows,
        col_widths=[1.05, 1.35, 1.55, 0.72, 0.80, 0.72, 0.71],
        font_size=7.8,
    )

    add_figure(
        doc,
        charts_dir / "fig3_correlation_heatmaps.png",
        "Figure 3: Lower-triangle Spearman rank correlation heatmap across numeric HR dimensions and binary attrition.",
    )

    add_figure(
        doc,
        charts_dir / "fig4_scatter_regressions.png",
        "Figure 4: Bivariate scatter plots with linear/quadratic regression fits highlighting engagement-driven performance, diminishing returns in training (>70h), experience-income scaling, and inverted-U overtime burnout (>22h/mo).",
    )

    add_body(
        doc,
        "Three critical bivariate patterns emerge from Figures 3 and 4: (1) `EngagementScore` (r = +0.433, p = 2.49e-68) "
        "and `TrainingHoursLastYear` (rho = +0.324, p = 2.73e-37) are the strongest positive performance drivers, with training "
        "exhibiting diminishing marginal returns past ~70 hours/year; (2) `MonthlyIncome` correlates almost deterministically with "
        "`JobLevel` (rho = +0.950) and `TotalWorkingYears` (rho = +0.833, p < 1e-295); and (3) `AvgMonthlyOvertimeHours` "
        "displays a non-linear inverted-U relationship with performance—mild overtime (1–22 hrs/mo) maintains mean performance "
        f"at {anom['ot_1_22_perf_mean']:.3f}, whereas excessive overtime (>22 hrs/mo) triggers a sharp fatigue decline to {anom['ot_gt22_perf_mean']:.3f}.",
    )

    # ================= 5. INFERENTIAL HYPOTHESIS TESTING =================
    add_heading_1(doc, "5. Inferential Statistics & Hypothesis Testing")
    add_body(
        doc,
        "Seven formal hypothesis groups (H1–H7) were tested at alpha = 0.05. Table 5.1 consolidates the statistical test "
        "selections, assumption verification, test statistics, exact p-values, effect sizes, and hypothesis decisions.",
    )

    hyp_rows = []
    for h in summary["hypotheses"]:
        hyp_rows.append(
            [
                h["Hypothesis_ID"],
                h["Metric_or_Comparison"],
                h["Primary_Test"],
                h["Test_Statistic"],
                fmt_p(h["p_value"]),
                h["Effect_Size"],
                h["Significant_0.05"],
            ]
        )
    add_styled_table(
        doc,
        ["ID", "Comparison / Model", "Primary Test", "Statistic", "p-value", "Effect Size", "Decision"],
        hyp_rows,
        col_widths=[0.95, 1.55, 1.15, 0.95, 0.65, 0.95, 0.70],
        font_size=7.4,
    )

    add_heading_2(doc, "5.1 Attrition vs. Retained Group Profiles (H2 & H3)")
    add_body(
        doc,
        "Non-parametric Mann-Whitney U tests (corroborated by Welch's t-tests) confirm highly significant differences between "
        "departing (n = 288) and retained (n = 1,182) employees across workload, satisfaction, tenure, commute, and compensation: "
        "leavers averaged 10.52 monthly overtime hours vs. 3.77 hours for stayers (U = 231,231, p = 1.36e-32, Cohen's d = +0.754), "
        "logged nearly double the absenteeism (3.01 vs. 1.66 days, p = 7.44e-09, d = +0.481), reported lower work-life balance "
        "(2.72 vs. 3.02, p = 1.10e-09, d = -0.420) and job satisfaction (2.51 vs. 2.79, p = 1.36e-06, d = -0.329), lived farther "
        "from work (13.07 vs. 10.42 km, p = 1.68e-05, d = +0.359), and had shorter tenure (3.82 vs. 4.73 years, p = 1.14e-05). "
        "Crucially, `OverTime` is the single strongest categorical attrition catalyst: 38.94% of overtime employees attrited vs. "
        "11.95% of non-overtime staff (chi2(1) = 137.90, p = 7.65e-32, Fisher OR = 4.70, 95% CI: 3.58–6.16, Cramer's V = 0.306).",
    )

    add_figure(
        doc,
        charts_dir / "fig5_attrition_trends_ci.png",
        "Figure 5: Attrition rates with 95% Wilson score confidence intervals across Department, OverTime status, and Tenure Cohorts.",
    )

    add_heading_2(doc, "5.2 Departmental Differences & Post-Hoc Pairwise Contrasts (H4)")
    add_body(
        doc,
        "Kruskal-Wallis H tests indicate that raw `MonthlyIncome` (H = 2.11, p = 0.551), `EngagementScore` (H = 4.43, p = 0.219), "
        "and `AbsenteeismDays` (H = 2.81, p = 0.423) do not differ significantly across the four departments. However, both "
        "`PerformanceScore` (Kruskal-Wallis H = 21.29, p = 9.17e-05; ANOVA F = 7.64, p = 4.58e-05) and `Attrition` rate "
        "(chi2(3) = 30.84, p = 9.18e-07, Cramer's V = 0.145) exhibit highly significant departmental variation—Sales leads "
        "attrition at 28.33% (vs. R&D 14.92% and Operations 16.14%). Holm-Bonferroni adjusted pairwise Mann-Whitney contrasts "
        "confirm R&D (Median = 3.91) and Operations (3.94) significantly outperform Sales (3.81, adj p = 0.0010 and 0.0069) and HR (3.78, adj p = 0.0132 and 0.0293).",
    )

    add_heading_2(doc, "5.3 Gender Pay Equity Audit — Aggregation Bias Discovery (H5)")
    h5_all = find_hyp("H5_Gender_Pay_Overall")
    h5_s3 = find_hyp("H5_Gender_Pay_SalesL3")
    add_body(
        doc,
        f"At the aggregate company level, median monthly income between Male ($5,532) and Female ($5,224) employees is not "
        f"statistically significant (Mann-Whitney p = {h5_all['p_value']:.4f}, Welch t p = {h5_all['Secondary_p']:.4f}, d = 0.077). "
        f"However, stratified analysis within `Sales JobLevel 3` (n = 116) uncovers a localized, statistically significant pay "
        f"disparity: Female Level-3 Sales staff earn a median of $6,968 (mean $7,349.51) compared to $7,805 (mean $7,905.59) for "
        f"Male peers (Mann-Whitney p = {h5_s3['p_value']:.4f}, Welch t = 2.304, p = {h5_s3['Secondary_p']:.4f}, Cohen's d = 0.460). "
        "This demonstrates why aggregate pay-equity checks must always be stratified by job level and department.",
    )

    add_heading_2(doc, "5.4 Multivariate Regression Models (H6 OLS & H7 Logistic Regression)")
    ols_rows_tbl = [
        [
            r["Term"],
            f"{r['Estimate_B']:+.4f}",
            f"{r['SE']:.4f}",
            f"{r['Stat_t_or_z']:.2f}",
            fmt_p(r["p_value"]),
            f"{r['Std_Beta_or_OR']:+.4f}" if r["Std_Beta_or_OR"] == r["Std_Beta_or_OR"] else "-",
            f"{r['VIF']:.2f}" if r["VIF"] == r["VIF"] else "-",
        ]
        for r in summary["regression"]
        if r["Model"] == "OLS_PerformanceScore"
    ]
    add_styled_table(
        doc,
        ["OLS Term (Target: PerformanceScore)", "B", "SE", "t-stat", "p-value", "Std Beta", "VIF"],
        ols_rows_tbl,
        col_widths=[2.1, 0.8, 0.7, 0.7, 0.85, 0.85, 0.6],
        font_size=8.0,
    )
    add_body(
        doc,
        "OLS Fit: R2 = 0.3680, Adjusted R2 = 0.3649, RMSE = 0.3397, F(7, 1462) = 121.60 (p = 7.86e-141); all VIFs <= 2.17 "
        "(no multicollinearity) and residual Shapiro-Wilk p = 0.1751 (normal residuals). `EngagementScore` (Beta = +0.430) and "
        "`TrainingHoursLastYear` (Beta = +0.345) are the dominant positive drivers, while `Overtime_Excess_Hrs` (>22h/mo) exerts "
        "a strong negative penalty (Beta = -0.244, p = 1.87e-16), confirming the burnout inflection observed in Figure 4.",
    )

    log_rows_tbl = [
        [
            r["Term"],
            f"{r['Estimate_B']:+.4f}",
            f"{r['SE']:.4f}",
            f"{r['Stat_t_or_z']:.2f}",
            fmt_p(r["p_value"]),
            f"{r['Std_Beta_or_OR']:.3f}",
            f"[{r['CI_95_Low']:.3f}, {r['CI_95_High']:.3f}]",
        ]
        for r in summary["regression"]
        if r["Model"] == "Logistic_Attrition"
    ]
    add_styled_table(
        doc,
        ["Logit Term (Target: Attrition=Yes)", "Log-Odds B", "SE", "Wald z", "p-value", "Odds Ratio", "OR 95% CI"],
        log_rows_tbl,
        col_widths=[2.0, 0.8, 0.65, 0.7, 0.85, 0.75, 1.15],
        font_size=8.0,
    )
    log_fit = [r["Model_Fit_Summary"] for r in summary["regression"] if r["Model"] == "Logistic_Attrition"][0]
    ot_or = log_terms["OverTime_Yes"]["Std_Beta_or_OR"]
    rel_or = log_terms["Income_Rel_Level_10pct"]["Std_Beta_or_OR"]
    sales_or = log_terms["Sales_Dept"]["Std_Beta_or_OR"]
    add_body(
        doc,
        f"Logistic Model Fit: {log_fit}. Controlling for all covariates simultaneously, working `OverTime` increases attrition "
        f"odds more than threefold (OR = {ot_or:.2f}, p = {fmt_p(log_terms['OverTime_Yes']['p_value'])}), `Sales` department "
        f"membership nearly doubles odds (OR = {sales_or:.2f}, p = {fmt_p(log_terms['Sales_Dept']['p_value'])}), and every +10% "
        f"pay premium relative to job-level median lowers attrition odds by {(1 - rel_or)*100:.1f}% (OR = {rel_or:.3f}, "
        f"p = {fmt_p(log_terms['Income_Rel_Level_10pct']['p_value'])}), while higher JobSatisfaction, WorkLifeBalance, and Tenure "
        "exert significant protective effects.",
    )

    # ================= 6. ANOMALY INVESTIGATION =================
    add_heading_1(doc, "6. Anomaly & Outlier Investigation")
    add_body(
        doc,
        "Systematic anomaly screening across compensation bands, attendance records, and performance-to-pay alignment "
        "uncovered four distinct operational anomalies requiring targeted HR intervention:",
    )
    add_bullet(
        doc,
        f"1. Within-Level Compensation Upper-Tail Outliers (n = {anom['salary_outliers_count']}): ",
        "Twenty-seven employees in JobLevels 1–3 earn above their job-level Tukey upper fence (Q3 + 1.5*IQR), creating "
        "internal equity distortion relative to peers performing equivalent-band roles.",
    )
    add_bullet(
        doc,
        f"2. Extreme Absenteeism Burnout Spikes (n = {anom['absenteeism_spikes_count']}, Z > 3.0 / > {anom['absenteeism_fence_days']:.1f} days): ",
        f"Employees exceeding {anom['absenteeism_fence_days']:.1f} annual absence days average {anom['absenteeism_spike_ot_mean']:.2f} "
        f"monthly overtime hours compared to {anom['absenteeism_normal_ot_mean']:.2f} hours among non-spike peers—linking sustained "
        "overtime directly to acute health/burnout leave.",
    )
    add_bullet(
        doc,
        f"3. High-Performer Under-Compensation Flight-Risk Quadrant (n = {anom['high_perf_underpaid_count']}): ",
        f"Top performers (PerformanceScore >= 4.0) paid >= 12% below their job-level median exhibit an alarming "
        f"{anom['high_perf_underpaid_attrition_pct']:.2f}% attrition rate—more than triple the {anom['high_perf_fairpaid_attrition_pct']:.2f}% "
        "attrition rate of equally high-performing peers paid competitively.",
    )
    add_bullet(
        doc,
        "4. Overtime Burnout Inflection (> 22 hrs/month): ",
        f"Performance remains stable between 0 hrs ({anom['ot_0_perf_mean']:.3f}) and 1–22 hrs/mo ({anom['ot_1_22_perf_mean']:.3f}), "
        f"but degrades sharply above 22 hrs/mo ({anom['ot_gt22_perf_mean']:.3f}) while attrition surges from "
        f"{anom['ot_0_attrition_pct']:.2f}% (no OT) to {anom['ot_gt22_attrition_pct']:.2f}% (>22h OT).",
    )

    add_figure(
        doc,
        charts_dir / "fig6_anomalies_diagnostics.png",
        "Figure 6: Diagnostic anomaly plots isolating within-level salary outliers, the high-performer under-compensation flight-risk quadrant, and Z > 3.0 absenteeism burnout spikes.",
    )

    # ================= 7. RECOMMENDATIONS =================
    add_heading_1(doc, "7. Actionable HR Recommendations & Implementation Roadmap")
    add_styled_table(
        doc,
        ["Priority & Initiative", "Target Segment", "Quantitative Justification", "Success KPI (6–12 Months)"],
        [
            [
                "P1: Cap Chronic Overtime at <=20 hrs/mo",
                "Sales & Operations (416 OT staff)",
                "Overtime OR = 4.70 (p=7.65e-32); >22h OT degrades performance (3.56 vs 3.92) and drives 43.1% attrition.",
                "Reduce chronic >22h OT staff by 60%; cut OT attrition from 38.9% to <22%.",
            ],
            [
                "P1: High-Performer Market Equity Correction",
                f"{anom['high_perf_underpaid_count']} underpaid top performers",
                f"Flight-risk quadrant shows {anom['high_perf_underpaid_attrition_pct']:.1f}% attrition vs {anom['high_perf_fairpaid_attrition_pct']:.1f}% for fairly paid peers.",
                "Bring all >=4.0 performers within -5% of level median; halve quadrant attrition.",
            ],
            [
                "P2: Sales Retention & Onboarding Redesign",
                "Sales Dept (especially 0–3 yr tenure)",
                "Sales attrition is 28.33% (highest of all depts, p=9.18e-07; Logit OR ~ 2.0).",
                "Reduce Sales turnover from 28.3% to <18% via quota pacing & 90-day coaching.",
            ],
            [
                "P2: Sales Level 3 Gender Pay Remediation",
                "Sales Level 3 Female cohort (n=45)",
                "Significant localized gap ($6,968 vs $7,805 median, Mann-Whitney p=0.0028, d=0.46).",
                "Eliminate adjusted gender pay gap in Sales L3 to <2% at next comp cycle.",
            ],
            [
                "P3: Engagement & Targeted L&D Allocation",
                "Employees <60 training hrs & low engagement",
                "Engagement (Beta=+0.430) & Training (Beta=+0.345) explain 36.8% of Performance variance (diminishing returns >70h).",
                "Reallocate excess >70h training budget to 30–65h cohorts; +0.20 avg performance lift.",
            ],
        ],
        col_widths=[1.55, 1.35, 2.25, 1.75],
        font_size=8.4,
    )

    # ================= APPENDIX: SCRIPTS =================
    doc.add_page_break()
    add_heading_1(doc, "Appendix: Reproducible Python Scripts & Analytical Pipeline")
    add_body(
        doc,
        "All statistical outputs, tables, Excel worksheets, and visualizations in this report are 100% programmatically "
        "reproducible from the workspace scripts. Below are the core analytical routines from `scripts/02_statistical_analysis.py`.",
    )

    script_path = root / "scripts" / "02_statistical_analysis.py"
    script_text = script_path.read_text(encoding="utf-8")
    # Include concise core excerpt (first ~180 lines of statistical logic) and reference full file
    lines = script_text.splitlines()
    excerpt_1 = "\n".join(lines[54:210])
    excerpt_2 = "\n".join(lines[278:420])
    add_code_block(doc, "A.1 Descriptive, Normality & Correlation Functions (scripts/02_statistical_analysis.py)", excerpt_1)
    add_code_block(doc, "A.2 Hypothesis Testing & Group Comparison Logic (scripts/02_statistical_analysis.py)", excerpt_2)

    out_docx = root / "outputs" / "Week2_HR_Statistical_Analysis_Report.docx"
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_docx)
    return out_docx


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    summary_path = root / "outputs" / "analysis_summary.json"
    with open(summary_path, "r", encoding="utf-8") as f:
        summary = json.load(f)
    out_docx = build_report(summary, root)
    print(f"Word report generated successfully at: {out_docx}")


if __name__ == "__main__":
    main()
