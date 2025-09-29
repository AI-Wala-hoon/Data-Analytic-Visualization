# Internship Task - Data Analysis & Visualization using Pandas, Matplotlib, and Seaborn

# -------------------------------
# 1. Import Libraries
# -------------------------------
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from docx import Document
from docx.shared import Inches

# -------------------------------
# 2. Load Dataset
# -------------------------------
file_path = "DATASET.xlsx"   # Change path if needed
df = pd.read_excel(file_path)

print("First 5 Rows of Data:")
print(df.head())

print("\nSummary Statistics:")
print(df.describe())

# -------------------------------
# 3. Basic Analysis
# -------------------------------
avg_salary = df["Salary"].mean()
avg_age = df["Age"].mean()
print(f"\nAverage Salary: {avg_salary:.2f}")
print(f"Average Age: {avg_age:.2f}")

# -------------------------------
# 4. Visualizations
# -------------------------------

# 4.1 Bar Chart: Average Salary by Country
plt.figure(figsize=(10,6))
country_salary = df.groupby("Country")["Salary"].mean().sort_values(ascending=False)
country_salary.plot(kind="bar", color="skyblue", edgecolor="black")
plt.title("Average Salary by Country")
plt.ylabel("Average Salary")
plt.xlabel("Country")
plt.xticks(rotation=75)
plt.tight_layout()
plt.show()

# 4.2 Scatter Plot: Age vs Salary
plt.figure(figsize=(8,6))
plt.scatter(df["Age"], df["Salary"], alpha=0.7, c="red")
plt.title("Age vs Salary")
plt.xlabel("Age")
plt.ylabel("Salary")
plt.grid(True, linestyle="--", alpha=0.6)
plt.show()

# 4.3 Heatmap: Correlation among numerical columns
plt.figure(figsize=(6,5))
sns.heatmap(df.corr(numeric_only=True), annot=True, cmap="coolwarm", fmt=".2f")
plt.title("Correlation Heatmap")
plt.show()

# -------------------------------
# 5. Generate Word Report
# -------------------------------
doc = Document()
doc.add_heading("Internship Task Report", level=0)

# Introduction
doc.add_heading("1. Introduction", level=1)
doc.add_paragraph(
    "This report presents an analysis performed on a dataset consisting of 20 rows "
    "and 5 columns (ID, Name, Age, Country, Salary). The task involves loading the "
    "dataset using Pandas, performing basic data analysis, and generating "
    "visualizations using Matplotlib and Seaborn to draw insights."
)

# Data Exploration
doc.add_heading("2. Data Loading & Exploration", level=1)
doc.add_paragraph(
    f"Columns: ID, Name, Age, Country, Salary\n"
    f"Average Age: {avg_age:.2f} years\n"
    f"Average Salary: {avg_salary:.2f}\n"
    f"Salary Range: {df['Salary'].min()} – {df['Salary'].max()}"
)

# Analysis Section
doc.add_heading("3. Analysis Performed", level=1)

# 3.1 Average Salary
doc.add_heading("3.1 Average Salary", level=2)
doc.add_paragraph(f"The average salary across all records is {avg_salary:.2f}.")

# 3.2 Bar Chart
bar_chart_path = "bar_chart.png"
plt.figure(figsize=(8,5))
country_salary.plot(kind="bar", color="skyblue", edgecolor="black")
plt.title("Average Salary by Country")
plt.ylabel("Average Salary")
plt.xlabel("Country")
plt.xticks(rotation=75)
plt.tight_layout()
plt.savefig(bar_chart_path)
plt.close()
doc.add_heading("3.2 Bar Chart – Average Salary by Country", level=2)
doc.add_paragraph("The bar chart below illustrates the average salary across different countries.")
doc.add_picture(bar_chart_path, width=Inches(5))

# 3.3 Scatter Plot
scatter_path = "scatter_plot.png"
plt.figure(figsize=(6,4))
plt.scatter(df["Age"], df["Salary"], alpha=0.7, c="red")
plt.title("Age vs Salary")
plt.xlabel("Age")
plt.ylabel("Salary")
plt.grid(True, linestyle="--", alpha=0.6)
plt.savefig(scatter_path)
plt.close()
doc.add_heading("3.3 Scatter Plot – Age vs Salary", level=2)
doc.add_paragraph("The scatter plot shows the relationship between Age and Salary.")
doc.add_picture(scatter_path, width=Inches(5))

# 3.4 Heatmap
heatmap_path = "heatmap.png"
plt.figure(figsize=(5,4))
sns.heatmap(df.corr(numeric_only=True), annot=True, cmap="coolwarm", fmt=".2f")
plt.title("Correlation Heatmap")
plt.savefig(heatmap_path)
plt.close()
doc.add_heading("3.4 Heatmap – Correlation Matrix", level=2)
doc.add_paragraph("The heatmap displays correlations among numerical variables in the dataset.")
doc.add_picture(heatmap_path, width=Inches(4.5))

# Insights
doc.add_heading("4. Insights & Observations", level=1)
doc.add_paragraph(
    "- Salaries vary significantly by country.\n"
    "- Age has little influence on salary (weak correlation).\n"
    "- Salary distribution is wide, ranging from 30K to 119K.\n"
    "- Additional factors such as job role or education could explain salary variations."
)

# Conclusion
doc.add_heading("5. Conclusion", level=1)
doc.add_paragraph(
    "This analysis demonstrates the use of Pandas for data manipulation, "
    "and Matplotlib/Seaborn for visualization. The results indicate "
    "significant salary differences across countries and a weak relationship "
    "between age and salary."
)

# Save the report
doc.save("Internship_Task_Report.docx")

print("\nReport generated successfully: Internship_Task_Report.docx")
