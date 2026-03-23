# ================================
# DATA STORYTELLING + STAT TESTING
# ================================

print("🚀 Program Started...\n")

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from scipy import stats
from pptx import Presentation

# ================================
# 1. LOAD DATA
# ================================

try:
    df = pd.read_csv("ecommerce_data.csv")
    print("✅ Dataset loaded successfully!\n")
except:
    print("⚠ Dataset not found! Using sample data...\n")
    
    data = {
        'Order Date': pd.date_range(start='2024-01-01', periods=50, freq='D'),
        'Category': np.random.choice(['Electronics', 'Clothing', 'Home', 'Beauty'], 50),
        'Sales': np.random.randint(100, 1000, 50)
    }
    df = pd.DataFrame(data)

# ================================
# 2. PREPROCESSING
# ================================

df['Order Date'] = pd.to_datetime(df['Order Date'])
df['Month'] = df['Order Date'].dt.to_period('M')

# ================================
# 3. ANALYSIS
# ================================

print("===== DATA SUMMARY =====")
print(df.head())
print("\n", df.describe())

# Sales by Category
category_sales = df.groupby('Category')['Sales'].sum().sort_values(ascending=False)

print("\n===== SALES BY CATEGORY =====")
print(category_sales)

# Save Chart 1
plt.figure()
category_sales.plot(kind='bar')
plt.title("Sales by Category")
plt.xlabel("Category")
plt.ylabel("Sales")
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig("chart_category.png")
plt.close()

print("📊 Chart saved: chart_category.png")

# Monthly Sales
monthly_sales = df.groupby('Month')['Sales'].sum()

# Save Chart 2
plt.figure()
monthly_sales.plot()
plt.title("Monthly Sales Trend")
plt.xlabel("Month")
plt.ylabel("Sales")
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig("chart_monthly.png")
plt.close()

print("📈 Chart saved: chart_monthly.png")

# ================================
# 4. INSIGHTS
# ================================

top_category = category_sales.idxmax()
top_month = monthly_sales.idxmax()

print("\n===== KEY INSIGHTS =====")
print(f"Top Category: {top_category}")
print(f"Peak Month: {top_month}")

# ================================
# 5. HYPOTHESIS TESTING
# ================================

print("\n===== HYPOTHESIS TESTING =====")

group_A = np.random.choice([0, 1], 50)
group_B = np.random.choice([0, 1], 50)

conv_A = np.mean(group_A)
conv_B = np.mean(group_B)

print(f"Conversion Rate A (Old): {conv_A}")
print(f"Conversion Rate B (New): {conv_B}")

t_stat, p_value = stats.ttest_ind(group_A, group_B)

print(f"T-Statistic: {t_stat}")
print(f"P-Value: {p_value}")

alpha = 0.05

if p_value < alpha:
    result = "Statistically Significant"
    conclusion = "New website improves conversion rate."
else:
    result = "Not Significant"
    conclusion = "No strong evidence of improvement."

print(f"Result: {result}")
print(f"Conclusion: {conclusion}")

# ================================
# 6. CREATE PPT
# ================================

prs = Presentation()

slides = [
    ("Objective", "Analyze sales data & improve conversions"),
    ("Analysis", "Category & monthly trends analyzed"),
    ("Insights", f"Top Category: {top_category}"),
    ("Hypothesis", "New layout increases conversion rate"),
    ("Test", "T-test applied"),
    ("Results", f"P-value: {round(p_value, 4)}"),
    ("Conclusion", conclusion),
    ("Action", "Deploy new design & optimize strategy")
]

for title, content in slides:
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = title
    slide.placeholders[1].text = content

prs.save("Final_Presentation.pptx")

print("\n📊 PowerPoint created: Final_Presentation.pptx")

# ================================
# 7. FINAL STORY
# ================================

print("\n===== FINAL BUSINESS STORY =====")
print("Objective: Improve revenue and conversion rates.")
print(f"Insight: {top_category} category drives highest sales.")
print(f"Hypothesis Result: {result}")
print(f"Business Decision: {conclusion}")
print("Action: Implement strategy and monitor performance.")

print("\n✅ Program Finished Successfully!")