import pandas as pd
import numpy as np
import matplotlib.pyplot as plt

# =========================================================
# 1. LOAD DATASET
# =========================================================
file_path = "K:/MOH/Pharmancy/end project report/script_report/reporting_rates1.csv"

df = pd.read_csv(file_path)

# =========================================================
# 2. INSPECT DATASET
# =========================================================
print("\n================ DATA OVERVIEW ================\n")

print("Dataset Shape:")
print(df.shape)

print("\nColumns:")
print(df.columns)

print("\nFirst 5 Rows:")
print(df.head())

print("\nDataset Information:")
print(df.info())

# =========================================================
# 3. DATA CLEANING
# =========================================================
# =========================================================
# 3. DATA CLEANING
# =========================================================

# Clean text columns
text_cols = ["monthname", "period", "district", "facility"]

for col in text_cols:
    if col in df.columns:
        df[col] = df[col].astype(str).str.strip()

# ---------------------------------------------------------
# CLEAN DISTRICT NAMES
# ---------------------------------------------------------

df["district"] = (
    df["district"]
    .str.replace(" District", "", regex=False)
    .str.strip()
)

# =========================================================
# 4. CREATE PROPER MONTH DATE
# =========================================================

df["period_date"] = pd.to_datetime(
    df["year"].astype(str) + "-" +
    df["month"].astype(str).str.zfill(2) + "-01"
)

# Create readable month labels
df["period_label"] = df["period_date"].dt.strftime("%B %Y")
# =========================================================
# 4. CREATE PROPER MONTH DATE
# =========================================================

df["period_date"] = pd.to_datetime(
    df["year"].astype(str) + "-" +
    df["month"].astype(str).str.zfill(2) + "-01"
)

# Create readable month labels
df["period_label"] = df["period_date"].dt.strftime("%B %Y")

# =========================================================
# 5. FILTER ANALYSIS PERIOD
# January 2025 → April 2026
# =========================================================

df_filtered = df[
    (df["period_date"] >= "2025-01-01") &
    (df["period_date"] <= "2026-04-01")
].copy()

print("\nFiltered Dataset Shape:")
print(df_filtered.shape)

# =========================================================
# 6. AGGREGATE MONTHLY DISTRICT DATA
# =========================================================

district_month = (
    df_filtered
    .groupby(
        ["period_date", "period_label", "district"],
        as_index=False
    )
    .agg(
        vhts_submitted_a_report=(
            "vhts_submitted_a_report", "sum"
        ),
        vhts_expected_to_report=(
            "vhts_expected_to_report", "sum"
        )
    )
)

print("\nDistrict-Month Aggregated Data:")
print(district_month.head())

# =========================================================
# 7. CALCULATE REPORTING RATES
# =========================================================

district_month["reporting_rate"] = np.where(
    district_month["vhts_expected_to_report"] > 0,

    (
        district_month["vhts_submitted_a_report"] /
        district_month["vhts_expected_to_report"]
    ) * 100,

    np.nan
)

# Round percentages
district_month["reporting_rate"] = (
    district_month["reporting_rate"]
    .round(1)
)

print("\nReporting Rates:")
print(
    district_month[
        [
            "period_label",
            "district",
            "reporting_rate"
        ]
    ].head()
)

# =========================================================
# 8. CREATE PYTHON PIVOT TABLE
# =========================================================

pivot_rates = district_month.pivot_table(
    index=["period_date", "period_label"],
    columns="district",
    values="reporting_rate",
    aggfunc="first"
).reset_index()

# Sort chronologically
pivot_rates = pivot_rates.sort_values("period_date")

# Remove internal date column
final_pivot = (
    pivot_rates
    .drop(columns=["period_date"])
    .rename(columns={"period_label": "Period"})
)

print("\n================ FINAL PIVOT TABLE ================\n")
print(final_pivot)

# =========================================================
# 9. EXPORT OUTPUTS
# =========================================================

district_month.to_csv(
    "district_month_reporting_rates_long_format.csv",
    index=False
)

final_pivot.to_excel(
    "monthly_district_reporting_rates_pivot.xlsx",
    index=False
)

print("\nFiles Exported Successfully")

# =========================================================
# 10. PREPARE CHART DATA
# =========================================================

chart_data = final_pivot.set_index("Period")

# =========================================================
# 11. BAR CHART
# =========================================================

chart_data = final_pivot.set_index("Period")

# Create pivot table for actual submitted reports
submitted_pivot = district_month.pivot_table(
    index="period_label",
    columns="district",
    values="vhts_submitted_a_report",
    aggfunc="first"
)

# Reorder to match chart_data order
submitted_pivot = submitted_pivot.reindex(chart_data.index)

# ---------------------------------------------------------
# CREATE BAR CHART
# ---------------------------------------------------------

ax = chart_data.plot(
    kind="bar",
    figsize=(16, 7),
    width=0.8
)

plt.title(
    "Monthly District Reporting Rates",
    fontsize=18,
    fontweight="bold"
)

plt.xlabel("Months", fontsize=13)
plt.ylabel("Reporting Rates (%)", fontsize=13)

plt.ylim(0, 100)

plt.xticks(
    rotation=45,
    ha="right"
)

plt.legend(title="Key")

# ---------------------------------------------------------
# ADD ACTUAL REPORTING NUMBERS ON TOP OF BARS
# ---------------------------------------------------------

districts = chart_data.columns.tolist()

for i, container in enumerate(ax.containers):

    district = districts[i]

    labels = []

    for value in submitted_pivot[district]:

        if pd.notnull(value):
            labels.append(f"{int(value)}")
        else:
            labels.append("")

    ax.bar_label(
        container,
        labels=labels,
        padding=3,
        fontsize=8,
        rotation=90
    )

plt.tight_layout()

plt.savefig(
    "monthly_reporting_rates_bar_chart.png",
    dpi=300
)

plt.show()
# =========================================================
# 12. LINE MONTHLY TREND CHART
# =========================================================

plt.figure(figsize=(14, 6))

# Plot each district separately
for district in chart_data.columns:

    plt.plot(
        chart_data.index,
        chart_data[district],
        marker='o',
        linewidth=2,
        label=district
    )

plt.title(
    "Monthly District Reporting Rate Trends",
    fontsize=16,
    fontweight="bold"
)

plt.xlabel("Months", fontsize=12)
plt.ylabel("Reporting Rates (%)", fontsize=12)

plt.ylim(0, 100)

plt.xticks(
    rotation=45,
    ha="right"
)

plt.grid(
    True,
    linestyle='--',
    alpha=0.5
)

plt.legend(title="Key")

plt.tight_layout()

plt.savefig(
    "monthly_reporting_rates_line_chart.png",
    dpi=300
)

plt.show()

# =========================================================
# 13. OPTIONAL SUMMARY STATISTICS
# =========================================================

summary_stats = (
    district_month
    .groupby("district")["reporting_rate"]
    .describe()
)

print("\n================ SUMMARY STATISTICS ================\n")
print(summary_stats)

summary_stats.to_excel(
    "district_reporting_rate_summary_statistics.xlsx"
)

print("\nAnalysis Completed Successfully")