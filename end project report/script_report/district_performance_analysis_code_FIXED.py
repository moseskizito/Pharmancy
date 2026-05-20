"""
District Performance Analysis Script
Prepared for generating district-specific PowerPoint analysis.

This script:
1. Loads the CSV dataset safely, including non-UTF encodings.
2. Parses months chronologically, for example Jan-25, Feb-25, ..., Apr-26.
3. Creates district-specific slides for Mayuge, Namutumba, and Kamuli.
4. Combines Injectable DMPA Subcutaneous SI and PA on the same chart.
5. Adds clear bar charts with data labels.
6. Handles missing values safely.
7. Adds "Prepared and Analyzed by: Audrey Nancy" on the title slide.

Required packages:
    pandas
    matplotlib
    python-pptx

Install packages:
    py -m pip install pandas matplotlib python-pptx
"""

from pathlib import Path
import math
import pandas as pd
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.util import Inches


# -----------------------------
# Configuration
# -----------------------------

INPUT_CSV = r"K:/MOH/Pharmancy/end project report/script_report/data.csv"
OUTPUT_PPTX = "District_Performance_Analysis_Moses_Kizito.pptx"
OUTPUT_DIR = Path("combined_dmpa_charts")
OUTPUT_DIR.mkdir(exist_ok=True)

DISTRICTS = ["Mayuge", "Namutumba", "Kamuli"]

MONTH_COL = "months"
DISTRICT_COL = "districts"

METRICS = [
    "Total family planning users",
    "Mothers who received Family Planning in Postpartum (Timing)",
    "ANC 1st Visit for women",
]

DMPA_SI = "Injectable DMPA Subcutaneous (3 months)-SI"
DMPA_PA = "Injectable DMPA Subcutaneous (3 months)-PA"

ALL_NUMERIC_COLUMNS = METRICS + [DMPA_SI, DMPA_PA]


# -----------------------------
# Safe utility functions
# -----------------------------

def read_csv_safely(csv_path):
    """Read CSV using multiple possible encodings."""
    encodings = ["utf-8", "utf-8-sig", "latin1", "ISO-8859-1", "cp1252"]

    last_error = None
    for enc in encodings:
        try:
            return pd.read_csv(csv_path, encoding=enc)
        except UnicodeDecodeError as err:
            last_error = err

    raise last_error


def safe_number(value, default=0):
    """Convert missing/non-numeric values to a safe number."""
    if pd.isna(value):
        return default

    try:
        number = float(value)
    except (TypeError, ValueError):
        return default

    if math.isnan(number) or math.isinf(number):
        return default

    return number


def safe_int_text(value):
    """Return a display-safe integer string, or No data."""
    if pd.isna(value):
        return "No data"

    try:
        number = float(value)
    except (TypeError, ValueError):
        return "No data"

    if math.isnan(number) or math.isinf(number):
        return "No data"

    return f"{int(round(number)):,}"


def add_textbox(slide, text, left, top, width, height):
    textbox = slide.shapes.add_textbox(left, top, width, height)
    textbox.text_frame.text = text
    return textbox


def find_column_case_insensitive(df, wanted_name):
    """Find a column even if there are accidental spaces or case differences."""
    normalized_wanted = wanted_name.strip().lower()
    for col in df.columns:
        if col.strip().lower() == normalized_wanted:
            return col
    raise KeyError(f"Required column not found: {wanted_name}")


def clean_filename(text):
    bad_chars = '<>:"/\\|?*'
    cleaned = text
    for ch in bad_chars:
        cleaned = cleaned.replace(ch, "-")
    return cleaned[:80]


# -----------------------------
# Load and prepare data
# -----------------------------

df = read_csv_safely(INPUT_CSV)

# Clean column names
df.columns = [str(col).strip() for col in df.columns]

# Resolve columns safely
MONTH_COL = find_column_case_insensitive(df, MONTH_COL)
DISTRICT_COL = find_column_case_insensitive(df, DISTRICT_COL)

METRICS = [find_column_case_insensitive(df, col) for col in METRICS]
DMPA_SI = find_column_case_insensitive(df, DMPA_SI)
DMPA_PA = find_column_case_insensitive(df, DMPA_PA)
ALL_NUMERIC_COLUMNS = METRICS + [DMPA_SI, DMPA_PA]

# Convert indicator columns to numeric safely
for col in ALL_NUMERIC_COLUMNS:
    df[col] = pd.to_numeric(df[col], errors="coerce")

# Parse months like Jan-25, Feb-25, ..., Apr-26
df[MONTH_COL] = df[MONTH_COL].astype(str).str.strip()
df["parsed_month"] = pd.to_datetime(df[MONTH_COL], format="%b-%y", errors="coerce")

# Fallback for months like Jan 2025 or January 2025
missing_months = df["parsed_month"].isna()
if missing_months.any():
    df.loc[missing_months, "parsed_month"] = pd.to_datetime(
        df.loc[missing_months, MONTH_COL],
        errors="coerce"
    )

df = df[df["parsed_month"].notna()].copy()

if df.empty:
    raise ValueError(
        "No rows remained after parsing months. Check that the month column uses values like Jan-25 or Jan 2025."
    )

df = df.sort_values("parsed_month")
df["month_label"] = df["parsed_month"].dt.strftime("%b %Y")


# -----------------------------
# Chart functions
# -----------------------------

def create_single_metric_chart(data, district, metric, output_path):
    grouped = (
        data.groupby(["parsed_month", "month_label"])[metric]
        .sum(min_count=1)
        .reset_index()
        .sort_values("parsed_month")
    )

    grouped[metric] = pd.to_numeric(grouped[metric], errors="coerce").fillna(0)

    plt.figure(figsize=(14, 6))
    bars = plt.bar(grouped["month_label"], grouped[metric])

    for bar in bars:
        height = safe_number(bar.get_height())
        plt.text(
            bar.get_x() + bar.get_width() / 2,
            height,
            f"{int(round(height)):,}",
            ha="center",
            va="bottom",
            fontsize=8,
        )

    plt.title(f"{metric} - {district}", fontsize=16)
    plt.xlabel("Month")
    plt.ylabel("Performance")
    plt.xticks(rotation=45, ha="right")
    plt.grid(axis="y")
    plt.tight_layout()
    plt.savefig(output_path, dpi=300, bbox_inches="tight")
    plt.close()

    return grouped


def create_combined_dmpa_chart(data, district, output_path):
    grouped = (
        data.groupby(["parsed_month", "month_label"])[[DMPA_SI, DMPA_PA]]
        .sum(min_count=1)
        .reset_index()
        .sort_values("parsed_month")
    )

    grouped[DMPA_SI] = pd.to_numeric(grouped[DMPA_SI], errors="coerce").fillna(0)
    grouped[DMPA_PA] = pd.to_numeric(grouped[DMPA_PA], errors="coerce").fillna(0)

    x = list(range(len(grouped)))
    width = 0.38

    plt.figure(figsize=(14, 6))

    bars_si = plt.bar(
        [i - width / 2 for i in x],
        grouped[DMPA_SI],
        width=width,
        label="DMPA-SI",
    )

    bars_pa = plt.bar(
        [i + width / 2 for i in x],
        grouped[DMPA_PA],
        width=width,
        label="DMPA-PA",
    )

    for bars in [bars_si, bars_pa]:
        for bar in bars:
            height = safe_number(bar.get_height())
            plt.text(
                bar.get_x() + bar.get_width() / 2,
                height,
                f"{int(round(height)):,}",
                ha="center",
                va="bottom",
                fontsize=8,
            )

    plt.title(f"Injectable DMPA Subcutaneous SI vs PA - {district}", fontsize=16)
    plt.xlabel("Month")
    plt.ylabel("Performance")
    plt.xticks(x, grouped["month_label"], rotation=45, ha="right")
    plt.legend()
    plt.grid(axis="y")
    plt.tight_layout()
    plt.savefig(output_path, dpi=300, bbox_inches="tight")
    plt.close()

    return grouped


# -----------------------------
# Build PowerPoint
# -----------------------------

prs = Presentation()

# Title slide
slide = prs.slides.add_slide(prs.slide_layouts[0])
slide.shapes.title.text = "District Performance Analysis"
slide.placeholders[1].text = "Mayuge, Namutumba and Kamuli | Jan 2025 to Apr 2026"
add_textbox(
    slide,
    "Prepared and Analyzed by: Audrey Nancy",
    Inches(1.0),
    Inches(4.2),
    Inches(6.0),
    Inches(0.6),
)

# District slides
for district in DISTRICTS:
    district_data = df[
        df[DISTRICT_COL].astype(str).str.contains(district, case=False, na=False)
    ].copy()

    # Slide 1: overview
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = f"{district} District Overview"

    if district_data.empty:
        overview_text = (
            f"District: {district}\n"
            "No records were found for this district in the dataset.\n"
            "Please confirm the district spelling in the CSV file."
        )
        add_textbox(slide, overview_text, Inches(0.6), Inches(1.3), Inches(8.5), Inches(4.5))
        continue

    avg_metrics = district_data[ALL_NUMERIC_COLUMNS].mean(numeric_only=True).round(0)

    overview_text = (
        f"District: {district}\n"
        f"Period Covered: {district_data['month_label'].min()} to {district_data['month_label'].max()}\n"
        f"Total Monthly Records: {len(district_data)}\n\n"
        "Average Indicator Values:\n"
    )

    for metric, value in avg_metrics.items():
        overview_text += f"- {metric}: {safe_int_text(value)}\n"

    add_textbox(slide, overview_text, Inches(0.6), Inches(1.3), Inches(8.5), Inches(4.5))

    # Slides 2-4: single metric charts
    for metric in METRICS:
        chart_path = OUTPUT_DIR / f"{district}_{clean_filename(metric)}.png"
        grouped = create_single_metric_chart(district_data, district, metric, chart_path)

        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slide.shapes.title.text = f"{district}: {metric}"
        slide.shapes.add_picture(str(chart_path), Inches(0.2), Inches(1.0), width=Inches(9.0))

        if grouped.empty or grouped[metric].isna().all():
            insight = "No valid data was available for this indicator."
        else:
            peak_row = grouped.loc[grouped[metric].idxmax()]
            insight = (
                f"Peak performance was recorded in {peak_row['month_label']} "
                f"with a value of {safe_int_text(peak_row[metric])}."
            )

        add_textbox(slide, insight, Inches(0.4), Inches(5.3), Inches(8.5), Inches(0.7))

    # Slide 5: combined DMPA SI and PA chart
    chart_path = OUTPUT_DIR / f"{district}_DMPA_SI_PA_combined.png"
    grouped = create_combined_dmpa_chart(district_data, district, chart_path)

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = f"{district}: DMPA-SI and DMPA-PA Comparison"
    slide.shapes.add_picture(str(chart_path), Inches(0.2), Inches(1.0), width=Inches(9.0))

    si_total = grouped[DMPA_SI].sum()
    pa_total = grouped[DMPA_PA].sum()
    insight = (
        f"Across the reporting period, total DMPA-SI was {safe_int_text(si_total)}, "
        f"while total DMPA-PA was {safe_int_text(pa_total)}."
    )
    add_textbox(slide, insight, Inches(0.4), Inches(5.3), Inches(8.5), Inches(0.7))


# Save presentation
prs.save(OUTPUT_PPTX)

print(f"Presentation created successfully: {OUTPUT_PPTX}")
print(f"Charts saved in: {OUTPUT_DIR.resolve()}")
