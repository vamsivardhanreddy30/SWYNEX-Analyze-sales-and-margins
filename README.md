# Retail Sales and Margin Analysis

## Objective
Analyze retail net sales and gross profit by month, region and category.

## Tools
- Python 3.12
- Pandas
- Openpyxl
- VS Code

## Input
Synthetic retail-sales-raw.csv with 525 records.

## Workflow
1. Load the CSV.
2. Remove duplicate rows.
3. Standardize category names.
4. Exclude invalid dates and missing prices.
5. Calculate sales, cost and gross profit.
6. Group by month, region and category.
7. Export the Excel report.
8. Run validation tests.

## Results
- Valid transactions: 483
- Net sales: 699,180.00
- Total cost: 454,517.12
- Gross profit: 244,662.88
- Gross margin: 34.99%

## Findings
- March had the highest sales of 150,400.00.
- January had the lowest sales of 122,380.00.
- Home had the highest gross profit of 68,606.18.

## Assumptions
- Returned transactions contribute zero sales and cost.
- Returned transactions count toward return rate.
- Missing prices are excluded.

## Validation
Three synthetic tests passed. Evidence is in validation.csv.

## Limitations
The data is fictional and covers January to May 2026.
Currency is unspecified.

## Setup
Create a virtual environment and install pandas and openpyxl.

## Run
Run analysis.py using the virtual environment Python.

## Outputs
- analysis-report.xlsx
- validation.csv
- findings.txt
