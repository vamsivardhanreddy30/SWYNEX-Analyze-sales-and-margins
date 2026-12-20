import pandas as pd
from pathlib import Path

file = next(Path.cwd().glob("retail-sales-raw*"))
df = pd.read_csv(file)

print(df.head())
print(df.shape)
print(df.isna().sum())
print(df.duplicated().sum())
# Remove duplicate rows
clean = df.drop_duplicates().copy()

# Convert dates
clean["date"] = pd.to_datetime(clean["date"], errors="coerce")

# Standardize category names
clean["category"] = clean["category"].str.strip().str.title()

# Remove invalid dates and missing prices
clean = clean.dropna(subset=["date", "unit_price"])

print("Clean rows:", len(clean))
clean = clean.copy()

clean["net_sales"] = (clean["quantity"] * clean["unit_price"]).where(clean["returned"] == 0, 0)

clean["cost"] = (clean["quantity"] * clean["unit_cost"]).where(clean["returned"] == 0, 0)

clean["gross_profit"] = clean["net_sales"] - clean["cost"]

print("Total net sales:", round(clean["net_sales"].sum(), 2))
print("Total cost:", round(clean["cost"].sum(), 2))
print("Total gross profit:", round(clean["gross_profit"].sum(), 2))
# Extract month
clean["month"] = clean["date"].dt.to_period("M").astype(str)

# Group sales and profits
summary = clean.groupby(
    ["month", "region", "category"]
).agg(
    net_sales=("net_sales", "sum"),
    gross_profit=("gross_profit", "sum"),
    return_rate=("returned", "mean")
).reset_index()

# Calculate margin percentage
summary["margin_pct"] = (
    summary["gross_profit"] /
    summary["net_sales"].replace(0, float("nan"))
)

print(summary.head())
from pathlib import Path
from openpyxl import load_workbook

# Open supplied template
template = Path("analysis-template.xlsx")
wb = load_workbook(template)
ws = wb.active

# Write summary in template
columns = [
    "month", "region", "category",
    "net_sales", "gross_profit",
    "margin_pct", "return_rate"
]

for row_number, row in enumerate(
    summary[columns].itertuples(index=False, name=None), start=4
):
    for col_number, value in enumerate(row, start=1):
        if pd.isna(value):
            value = "N/A"
        ws.cell(row_number, col_number, value)

    ws.cell(row_number, 6).number_format = "0.00%"
    ws.cell(row_number, 7).number_format = "0.00%"

# Save new workbook
wb.save("analysis-report.xlsx")

print("Excel report created successfully!")
# Validation function
def is_valid(row):
    date = pd.to_datetime(row["date"], errors="coerce")

    return (
        pd.notna(date)
        and pd.notna(row["unit_price"])
        and row["unit_price"] > 0
        and row["quantity"] > 0
        and row["unit_cost"] > 0
        and row["returned"] in [0, 1]
    )


# Synthetic test inputs
base = {
    "date": "2026-01-10",
    "quantity": 2,
    "unit_price": 100,
    "unit_cost": 60,
    "returned": 0
}

tests = [
    ("T01", "Normal input", base, True),
    ("T02", "Missing price",
     {**base, "unit_price": None}, False),
    ("T03", "Negative quantity",
     {**base, "quantity": -2}, False)
]

results = []

for test_id, case, row, expected in tests:
    observed = bool(is_valid(row))

    results.append({
        "test_id": test_id,
        "test_case": case,
        "expected": expected,
        "observed": observed,
        "pass_fail": "PASS" if observed == expected else "FAIL",
        "evidence": f"is_valid returned {observed}"
    })

validation = pd.DataFrame(results)

validation.to_csv("validation.csv", index=False)

print(validation.to_string(index=False))
monthly = clean.groupby("month")["net_sales"].sum()

category_profit = clean.groupby("category")["gross_profit"].sum()

best_month = monthly.idxmax()
lowest_month = monthly.idxmin()
best_category = category_profit.idxmax()

margin = clean["gross_profit"].sum() / clean["net_sales"].sum() * 100

findings = [
    f"Highest sales: {best_month} - {monthly.max():,.2f}",
    f"Lowest sales: {lowest_month} - {monthly.min():,.2f}",
    f"Highest profit category: {best_category} - {category_profit.max():,.2f}",
    f"Overall gross margin: {margin:.2f}%"
]

report = chr(10).join(findings)

print(report)

Path("findings.txt").write_text(report, encoding="utf-8")