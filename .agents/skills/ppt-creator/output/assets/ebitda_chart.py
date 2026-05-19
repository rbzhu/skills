import matplotlib.pyplot as plt
import numpy as np

# Data
years = ['2021', '2022', '2023', '2024']
ebitda_values = [271.59, 327.85, 288.96, 311.40]
yoy_changes = [0, 20.7, -11.9, 7.8]

# Colors matching original chart
colors = ['#93C5FD', '#14B8A6', '#FBBF24', '#EF4444']  # Light Blue, Teal, Yellow, Red

# Create figure
fig, ax = plt.subplots(figsize=(12, 7))

# Create bars
bars = ax.bar(years, ebitda_values, color=colors, width=0.6, edgecolor='white', linewidth=2)

# Add value labels on top of bars
for bar, value in zip(bars, ebitda_values):
    height = bar.get_height()
    ax.text(bar.get_x() + bar.get_width()/2., height,
            f'{value:.2f}',
            ha='center', va='bottom', fontsize=14, fontweight='bold', color='#1F2937')

# Add YoY change labels below x-axis
for i, (year, change) in enumerate(zip(years, yoy_changes)):
    if change != 0:  # Skip 2021 (baseline)
        ax.text(i, -15,
                f'{change:+.1f}%',
                ha='center', va='top', fontsize=12,
                color='#DC2626' if change < 0 else '#059669',
                fontweight='bold')

# Set chart title and labels
ax.set_title('EBITDA Trend Analysis 2021-2024', fontsize=24, fontweight='bold', pad=20, color='#1F2937')
ax.set_xlabel('Fiscal Year', fontsize=16, color='#4B5563')
ax.set_ylabel('EBITDA (Million RMB)', fontsize=16, color='#4B5563')

# Set y-axis range
ax.set_ylim(0, 360)

# Add grid lines
ax.yaxis.grid(True, linestyle='--', alpha=0.3, color='#9CA3AF')
ax.set_axisbelow(True)

# Style the spines
for spine in ax.spines.values():
    spine.set_edgecolor('#E5E7EB')

# Remove top and right spines for cleaner look
ax.spines['top'].set_visible(False)
ax.spines['right'].set_visible(False)

# Add data source annotation
ax.annotate('Data Source: Annual Financial Reports 2021-2024',
            xy=(0.98, 0.02), xycoords='figure fraction',
            ha='right', va='bottom', fontsize=10, color='#6B7280',
            bbox=dict(boxstyle='round,pad=0.5', facecolor='#F9FAFB', edgecolor='#E5E7EB', alpha=0.8))

# Adjust layout
plt.tight_layout()

# Save the chart
plt.savefig('ebitda_trend.png', dpi=300, bbox_inches='tight', facecolor='white')
plt.close()

print("Chart saved as ebitda_trend.png")
