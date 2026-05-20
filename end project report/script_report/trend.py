import pandas as pd
import matplotlib.pyplot as plt

# Load data
df = pd.read_csv(
    "K:/MOH/Pharmancy/end project report/script_report/fp_method_fp.csv"
)

# Clean columns
df.columns = df.columns.str.strip().str.lower()

# Clean month values
df['monthname'] = df['monthname'].astype(str).str.strip()

# Month order
month_order = [
    'January', 'February', 'March', 'April',
    'May', 'June', 'July', 'August',
    'September', 'October', 'November', 'December'
]

# Convert to categorical
df['monthname'] = pd.Categorical(
    df['monthname'],
    categories=month_order,
    ordered=True
)

# Create month-year label
df['month_year'] = (
    df['monthname'].astype(str)
    + '-'
    + df['year'].astype(str)
)

# Sort
df = df.sort_values(['year', 'monthname'])

# Plot
plt.figure(figsize=(16,8))

districts = df['district'].unique()

for district in districts:

    temp = df[df['district'] == district]

    plt.plot(
        temp['month_year'],
        temp['fp'],
        marker='o',
        linewidth=2,
        label=district
    )

# Titles
plt.title(
    'Family Planning (FP) Follow-ups by Month and District (2024–2026)',
    fontsize=18,
    weight='bold'
)

plt.xlabel('Month', fontsize=14)
plt.ylabel('FP Follow-ups (Count)', fontsize=14)

plt.xticks(rotation=45)

plt.grid(True, linestyle='--', alpha=0.5)

plt.legend(title='District')

plt.tight_layout()

# Save figure
plt.savefig(
    "K:/MOH/Pharmancy/end project report/script_report/fp_trend.png",
    dpi=300,
    bbox_inches='tight'
)

# Show plot
plt.show()