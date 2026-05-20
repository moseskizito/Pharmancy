"""
District Performance Analysis Script
Prepared for generating district-specific PowerPoint analysis.

This script:
1. Loads the uploaded CSV dataset.
2. Parses months chronologically from Jan 2025 to Apr 2026.
3. Creates district-specific slides for Mayuge, Namutumba, and Kamuli.
4. Combines Injectable DMPA Subcutaneous SI and PA on the same chart.
5. Adds clear bar charts with data labels.
6. Adds "Prepared and Analyzed by: Audrey Nancy" on the title slide.

Required packages:
    pandas
    matplotlib
    python-pptx
"""

from pathlib import Path
import pandas as pd
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.util import Inches


# -----------------------------
# Configuration
# -----------------------------

INPUT_CSV = "K:/MOH/Pharmancy/end project report/script_report/data.csv"
OUTPUT_PPTX = "District_Performance_Analysis_Audrey_Nancy.pptx"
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


# -----------------------------
# Load and prepare data
# -----------------------------

df = pd.read_csv(INPUT_CSV)

# Parse months like Jan-25, Feb-25, ..., Apr-26
df["parsed_month"] = pd.to_datetime(df[MONTH_COL], format="%b-%y", errors="coerce")
df = df[df["parsed_month"].notna()].copy()
df = df.sort_values("parsed_month")
df["month_label"] = df["parsed_month"].dt.strftime("%b %Y")


# -----------------------------
# Helper functions
# -----------------------------

def add_textbox(slide, text, left, top, width, height):
    textbox = slide.shapes.add_textbox(left, top, width, height)
    textbox.text_frame.text = text
    return textbox


def create_single_metric_chart(data, district, metric, output_path):
    grouped = (
        data.groupby(["parsed_month", "month_label"])[metric]
        .sum(min_count=1)
        .reset_index()
        .sort_values("parsed_month")
    )

    grouped[metric] = grouped[metric].fillna(0)

    plt.figure(figsize=(14, 6))
    bars = plt.bar(grouped["month_label"], grouped[metric])

    for bar in bars:
        height = bar.get_height()
        plt.text(
            bar.get_x() + bar.get_width() / 2,
            height,
            f"{int(height):,}",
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

    grouped[[DMPA_SI, DMPA_PA]] = grouped[[DMPA_SI, DMPA_PA]].fillna(0)

    x = range(len(grouped))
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
            height = bar.get_height()
            plt.text(
                bar.get_x() + bar.get_width() / 2,
                height,
                f"{int(height):,}",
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
    district_data = df[df[DISTRICT_COL].str.contains(district, case=False, na=False)].copy()

    # Slide 1: overview
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = f"{district} District Overview"

    avg_metrics = district_data[METRICS + [DMPA_SI, DMPA_PA]].mean(numeric_only=True).round(0)

    overview_text = (
        f"District: {district}\n"
        f"Period Covered: {district_data['month_label'].min()} to {district_data['month_label'].max()}\n"
        f"Total Monthly Records: {len(district_data)}\n\n"
        f"Average Indicator Values:\n"
    )

    for metric, value in avg_metrics.items():
        overview_text += f"- {metric}: {int(value):,}\n"

    add_textbox(slide, overview_text, Inches(0.6), Inches(1.3), Inches(8.5), Inches(4.5))

    # Slides 2-4: single metric charts
    for metric in METRICS:
        chart_path = OUTPUT_DIR / f"{district}_{metric[:25].replace('/', '-')}.png"
        grouped = create_single_metric_chart(district_data, district, metric, chart_path)

        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slide.shapes.title.text = f"{district}: {metric}"
        slide.shapes.add_picture(str(chart_path), Inches(0.2), Inches(1.0), width=Inches(9.0))

        peak_row = grouped.loc[grouped[metric].idxmax()]
        insight = (
            f"Peak performance was recorded in {peak_row['month_label']} "
            f"with a value of {int(peak_row[metric]):,}."
        )
        add_textbox(slide, insight, Inches(0.4), Inches(5.3), Inches(8.5), Inches(0.7))

    # Slide 5: combined DMPA SI and PA chart
    chart_path = OUTPUT_DIR / f"{district}_DMPA_SI_PA_combined.png"
    grouped = create_combined_dmpa_chart(district_data, district, chart_path)

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = f"{district}: DMPA-SI and DMPA-PA Comparison"
    slide.shapes.add_picture(str(chart_path), Inches(0.2), Inches(1.0), width=Inches(9.0))

    si_total = int(grouped[DMPA_SI].sum())
    pa_total = int(grouped[DMPA_PA].sum())
    insight = (
        f"Across the reporting period, total DMPA-SI was {si_total:,}, "
        f"while total DMPA-PA was {pa_total:,}."
    )
    add_textbox(slide, insight, Inches(0.4), Inches(5.3), Inches(8.5), Inches(0.7))


# Save presentation
prs.save(OUTPUT_PPTX)

print(f"Presentation created successfully: {OUTPUT_PPTX}")