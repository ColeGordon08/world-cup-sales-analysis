# import required libraries
from openpyxl import load_workbook
from openpyxl.styles import Font
import matplotlib.pyplot as plt
import pandas as pd

# Load the sales data from the CSV file
df = pd.read_csv("world_cup_sales.csv")

# Calculate Revenue for each sale
df["Revenue"] = df["Quantity"] * df["Price"]

# Display the raw data and total revenue
print(df)
print("Total Revenue:", df["Revenue"].sum())


print(df.groupby("Team")["Revenue"].sum())

# Analyze revenue by team and product
team_revenue = df.groupby("Team")["Revenue"].sum()
product_revenue = df.groupby("Product")["Revenue"].sum()

# Display team performance
print("Worst Selling Team:")
print(team_revenue.idxmin())

print("Best Selling Team:")
print(team_revenue.idxmax())

# Display product performance
print(product_revenue)

print("Best Selling Product:")
print(product_revenue.idxmax())

print("Worst Selling Product:")
print(product_revenue.idxmin())

# Print a summary report to the console
print("WORLD CUP SALES REPORT")
print("----------------------")
print("Total Revenue:", df["Revenue"].sum())
print("Best Team:", team_revenue.idxmax())
print("Worst Team:", team_revenue.idxmin())
print("Best Product:", product_revenue.idxmax())
print("Worst Product:", product_revenue.idxmin())

# Analyze revenue by date
date_revenue = df.groupby("Date")["Revenue"].sum()

print(date_revenue)

print("Best Sales Day:")
print(date_revenue.idxmax())

print("Revenue on Best Day:")
print(date_revenue.max())

# Save a text report
with open("sales_report.txt", "w") as f:
    f.write("WORLD CUP SALES REPORT\n")
    f.write(f"Total Revenue: {df['Revenue'].sum()}\n")
    f.write(f"Best Team: {team_revenue.idxmax()}\n")

# sort teams from highest to lowest revenue
print(team_revenue.sort_values(ascending=False))

# Export team revenue to Excel and format the header
team_revenue.to_excel("team_revenue_report.xlsx")
workbook = load_workbook("team_revenue_report.xlsx")
sheet = workbook.active
sheet["A1"].font = Font(bold=True)
sheet["B1"].font = Font(bold=True)

workbook.save("team_revenue_report.xlsx")

# Export product revenue to Excel
product_revenue.to_excel("product_revenue_report.xlsx")

# Export the full dataset to Excel
df.to_excel("world_cup_sales_report.xlsx", index=False)

print("Excel file created!")

# Create and save a bar chart of team revenue
team_revenue.plot(kind="bar")
plt.title("Revenue by Team")
plt.xlabel("Team")
plt.ylabel("Revenue ($)")
plt.savefig("team_revenue_chart.png")
plt.close()

# Create a workbook with multiple sheets
with pd.ExcelWriter("World_Cup_Sales_Report.xlsx") as writer:
    df.to_excel(writer, sheet_name="Raw Data", index=False)
    team_revenue.to_excel(writer, sheet_name="Team Revenue")
    product_revenue.to_excel(writer, sheet_name="Product Revenue")
    date_revenue.to_excel(writer, sheet_name="Daily Revenue")
    print("Workbook created successfully!")
