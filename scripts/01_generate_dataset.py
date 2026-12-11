"""
01_generate_dataset.py
----------------------
Generates the Week 1 cleaned HR Analytics dataset (`data/hr_analytics_week1_cleaned.csv`)
with N = 1,470 employee records, realistic organizational structure, continuous and ordinal
HR metrics, and embedded trends/anomalies for Week 2 statistical analysis.

Seeded deterministically (SEED = 42) for full reproducibility.
"""

from pathlib import Path
import numpy as np
import pandas as pd

SEED = 42


def generate_hr_dataset(n: int = 1470, seed: int = SEED) -> pd.DataFrame:
    rng = np.random.default_rng(seed)

    employee_ids = [f"EMP{i:04d}" for i in range(1, n + 1)]

    # Departments and roles
    departments = np.array(
        ["Research & Development", "Sales", "Operations", "Human Resources"]
    )
    dept_probs = [0.40, 0.28, 0.22, 0.10]
    dept = rng.choice(departments, size=n, p=dept_probs)

    role_map = {
        "Research & Development": (
            ["Laboratory Technician", "Research Scientist", "Senior Researcher", "Research Director"],
            [0.35, 0.38, 0.19, 0.08],
        ),
        "Sales": (
            ["Sales Representative", "Sales Executive", "Account Manager", "Sales Director"],
            [0.26, 0.45, 0.21, 0.08],
        ),
        "Operations": (
            ["Operations Coordinator", "Operations Analyst", "Supply Chain Lead", "Operations Manager"],
            [0.32, 0.36, 0.22, 0.10],
        ),
        "Human Resources": (
            ["HR Coordinator", "HR Specialist", "Talent Partner", "HR Manager"],
            [0.28, 0.38, 0.22, 0.12],
        ),
    }

    job_role = np.empty(n, dtype=object)
    job_level = np.zeros(n, dtype=int)

    for d in departments:
        idx = np.where(dept == d)[0]
        roles, probs = role_map[d]
        chosen_roles = rng.choice(roles, size=len(idx), p=probs)
        job_role[idx] = chosen_roles
        for pos, r in zip(idx, chosen_roles):
            role_idx = roles.index(r)
            if role_idx == 0:
                job_level[pos] = rng.choice([1, 2], p=[0.78, 0.22])
            elif role_idx == 1:
                job_level[pos] = rng.choice([2, 3], p=[0.65, 0.35])
            elif role_idx == 2:
                job_level[pos] = rng.choice([3, 4], p=[0.68, 0.32])
            else:
                job_level[pos] = rng.choice([4, 5], p=[0.55, 0.45])

    gender = rng.choice(["Male", "Female"], size=n, p=[0.54, 0.46])

    # Education level (1=High School, 2=Associate, 3=Bachelor, 4=Master, 5=Doctorate)
    education = np.zeros(n, dtype=int)
    for i in range(n):
        if dept[i] == "Research & Development":
            education[i] = rng.choice([2, 3, 4, 5], p=[0.10, 0.38, 0.36, 0.16])
        else:
            education[i] = rng.choice([1, 2, 3, 4, 5], p=[0.10, 0.20, 0.44, 0.22, 0.04])

    # Age and tenure consistent with JobLevel
    base_age = 22 + (job_level - 1) * 5.2 + rng.normal(6.5, 5.5, size=n)
    age = np.clip(np.round(base_age), 20, 62).astype(int)

    max_work_years = np.maximum(0, age - 19)
    raw_total_work = (job_level - 1) * 3.8 + rng.gamma(shape=2.2, scale=2.5, size=n)
    total_working_years = np.clip(np.round(raw_total_work), 0, max_work_years).astype(int)

    tenure_ratio = rng.beta(a=2.0, b=2.4, size=n)
    years_at_company = np.clip(
        np.round(total_working_years * tenure_ratio), 0, total_working_years
    ).astype(int)

    years_in_role = np.clip(
        np.round(years_at_company * rng.uniform(0.35, 0.95, size=n)), 0, years_at_company
    ).astype(int)

    years_since_promo = np.clip(
        np.round(years_at_company * rng.beta(1.5, 2.8, size=n)), 0, years_at_company
    ).astype(int)

    # Distance from home (right-skewed)
    distance_km = np.clip(np.round(rng.gamma(shape=1.8, scale=5.5, size=n)) + 1, 1, 45).astype(int)

    # Overtime
    ot_prob = np.where(dept == "Sales", 0.36, np.where(dept == "Operations", 0.30, 0.24))
    overtime_flag = rng.random(n) < ot_prob
    overtime = np.where(overtime_flag, "Yes", "No")
    avg_ot_hours = np.where(
        overtime_flag,
        np.clip(np.round(rng.gamma(shape=4.0, scale=4.5, size=n), 1), 4.0, 44.0),
        0.0,
    )

    # Work-life balance (1-4) negatively affected by heavy overtime
    wlb_latent = 3.15 - 0.032 * avg_ot_hours + rng.normal(0, 0.65, size=n)
    work_life_balance = np.clip(np.round(wlb_latent), 1, 4).astype(int)

    # Job satisfaction (1-4)
    js_latent = 2.85 - 0.018 * avg_ot_hours + 0.04 * (job_level - 2) + rng.normal(0, 0.85, size=n)
    job_satisfaction = np.clip(np.round(js_latent), 1, 4).astype(int)

    # Training hours last year (0 - 120)
    training_hours = np.clip(
        np.round(28 + 3.5 * (dept == "Research & Development") + rng.gamma(2.5, 7.5, size=n)),
        4,
        110,
    ).astype(int)

    # Engagement score (1.0 - 10.0)
    engagement = np.clip(
        np.round(
            4.6
            + 0.62 * job_satisfaction
            + 0.25 * work_life_balance
            - 0.025 * avg_ot_hours
            + rng.normal(0, 0.95, size=n),
            2,
        ),
        1.2,
        9.9,
    )

    # PerformanceScore (1.00 - 5.00): driven by engagement, training (diminishing returns),
    # job level, and inverted-U overtime burnout effect beyond 24 hrs/mo
    overtime_burnout = np.where(avg_ot_hours > 22, -0.028 * (avg_ot_hours - 22), 0.008 * avg_ot_hours)
    perf_latent = (
        1.95
        + 0.16 * engagement
        + 0.014 * np.minimum(training_hours, 70)
        + 0.07 * job_level
        + overtime_burnout
        + rng.normal(0, 0.34, size=n)
    )
    performance_score = np.clip(np.round(perf_latent, 2), 1.40, 5.00)
    performance_rating = np.select(
        [
            performance_score < 2.3,
            (performance_score >= 2.3) & (performance_score < 3.2),
            (performance_score >= 3.2) & (performance_score < 4.0),
            performance_score >= 4.0,
        ],
        [1, 2, 3, 4],
    )

    # MonthlyIncome (right-skewed log-linear structure by JobLevel, Experience, Dept)
    dept_prem = np.select(
        [dept == "Research & Development", dept == "Sales", dept == "Operations", dept == "Human Resources"],
        [0.09, 0.05, 0.0, -0.04],
    )
    log_income = (
        7.82
        + 0.44 * (job_level - 1)
        + 0.016 * total_working_years
        + 0.03 * (performance_score - 3.0)
        + dept_prem
        + rng.normal(0, 0.14, size=n)
    )
    monthly_income = np.round(np.exp(log_income)).astype(int)

    # Embed a realistic subtle departmental pay anomaly: Sales Level 3 slight gender disparity
    sales_l3_f = (dept == "Sales") & (job_level == 3) & (gender == "Female")
    monthly_income[sales_l3_f] = np.round(monthly_income[sales_l3_f] * 0.91).astype(int)

    # Embed 14 genuine upper-tail compensation outliers (legacy/niche specialists)
    outlier_idx = rng.choice(np.where(job_level <= 3)[0], size=14, replace=False)
    monthly_income[outlier_idx] = np.round(monthly_income[outlier_idx] * rng.uniform(1.65, 2.15, size=14)).astype(int)

    # PercentSalaryHike (11.0% - 25.0% driven by performance_score)
    hike = np.clip(
        np.round(10.5 + 2.4 * (performance_score - 1.5) + rng.normal(0, 1.4, size=n), 1),
        11.0,
        25.0,
    )

    # AbsenteeismDays (right-skewed count, higher when WLB low & OT high & Perf lower)
    abs_lambda = np.exp(
        1.15 - 0.22 * work_life_balance + 0.025 * avg_ot_hours - 0.18 * (performance_score - 3.0)
    )
    absenteeism = np.clip(rng.poisson(lam=np.clip(abs_lambda, 0.5, 18.0)), 0, 24).astype(int)

    # Embed 12 extreme absenteeism anomalies (burnout / extended leave)
    burnout_pool = np.where((avg_ot_hours >= 22) | (work_life_balance == 1))[0]
    abs_anomaly_idx = rng.choice(burnout_pool, size=min(12, len(burnout_pool)), replace=False)
    absenteeism[abs_anomaly_idx] = rng.integers(21, 35, size=len(abs_anomaly_idx))

    # Compute level-relative income ratio for Attrition modeling (compensation compression effect)
    df_tmp = pd.DataFrame({"JobLevel": job_level, "MonthlyIncome": monthly_income})
    level_median = df_tmp.groupby("JobLevel")["MonthlyIncome"].transform("median").to_numpy()
    income_rel_level = (monthly_income - level_median) / level_median

    # Attrition logit (realistic drivers + high-performer underpaid flight-risk anomaly)
    high_perf_underpaid = ((performance_score >= 3.9) & (income_rel_level < -0.08)).astype(float)
    attrition_logit = (
        -0.55
        + 1.45 * overtime_flag
        - 0.45 * job_satisfaction
        - 0.30 * work_life_balance
        - 0.095 * years_at_company
        + 0.035 * distance_km
        - 1.40 * income_rel_level
        + 0.050 * absenteeism
        + 0.55 * (dept == "Sales")
        + 0.60 * (job_role == "Sales Representative")
        + 1.55 * high_perf_underpaid
        + 0.11 * np.maximum(0, years_since_promo - 3)
    )
    attrition_prob = 1.0 / (1.0 + np.exp(-attrition_logit))
    attrition = np.where(rng.random(n) < attrition_prob, "Yes", "No")

    df = pd.DataFrame(
        {
            "EmployeeID": employee_ids,
            "Age": age,
            "Gender": gender,
            "Department": dept,
            "JobRole": job_role,
            "JobLevel": job_level,
            "EducationLevel": education,
            "TotalWorkingYears": total_working_years,
            "YearsAtCompany": years_at_company,
            "YearsInCurrentRole": years_in_role,
            "YearsSinceLastPromotion": years_since_promo,
            "MonthlyIncome": monthly_income,
            "PercentSalaryHike": hike,
            "PerformanceScore": performance_score,
            "PerformanceRating": performance_rating,
            "EngagementScore": engagement,
            "JobSatisfaction": job_satisfaction,
            "WorkLifeBalance": work_life_balance,
            "TrainingHoursLastYear": training_hours,
            "OverTime": overtime,
            "AvgMonthlyOvertimeHours": avg_ot_hours,
            "AbsenteeismDays": absenteeism,
            "DistanceFromHomeKm": distance_km,
            "Attrition": attrition,
        }
    )

    return df


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    data_dir = root / "data"
    data_dir.mkdir(parents=True, exist_ok=True)
    out_path = data_dir / "hr_analytics_week1_cleaned.csv"

    df = generate_hr_dataset()
    df.to_csv(out_path, index=False)

    print(f"Dataset written to: {out_path}")
    print(f"Shape: {df.shape}")
    print(f"Missing values: {int(df.isna().sum().sum())}")
    print(f"Attrition rate: {(df['Attrition'] == 'Yes').mean():.2%}")
    print("\nDepartment distribution:")
    print(df["Department"].value_counts())


if __name__ == "__main__":
    main()
