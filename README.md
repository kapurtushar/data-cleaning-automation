# Data Cleaning & Reporting Automation

A Python script that takes a **messy orders file**, cleans it automatically and
produces ready-to-share **Excel and HTML reports** with KPIs and charts.
Run it once and the whole workflow (clean, check, summarize, report) is done.

## What the automation does
1. **Loads** the raw CSV (533 rows of intentionally messy data)
2. **Cleans** it: trims spaces, fixes inconsistent spelling and case, converts dates and prices, removes duplicates, handles missing and invalid values
3. **Logs** every fix in a cleaning log (what was wrong, how many rows, what was done)
4. **Summarizes** the clean data (by month, region, category, product)
5. **Generates reports**: an Excel workbook and an HTML report with charts

## Problems found and fixed
| Problem | Rows | Fix |
|---|---|---|
| Region, Category and Payment_Status spelled or capitalized differently (`north`, `NORTH `, `Nrth`, `stationary`) | 409 / 360 / 287 | Standardized to one value using alias rules and closest-match search |
| Extra spaces and mixed-case names | 363 / 252 | Trimmed, converted to Title Case |
| Dates in 3 formats (`2025-03-14`, `14/03/2025`, `March 14, 2025`) | 251 | Converted to `YYYY-MM-DD` |
| Prices like `₹1,200.50` and `Rs. 1200` | 309 | Converted to plain numbers |
| Exact duplicate rows (includes repeated Order_IDs that differed only in capitals) | 33 | Removed |
| Missing prices and quantities | 16 / 25 | Filled with the median for the same product |
| Negative quantities | 12 | Treated as invalid, then filled like missing values |
| Invalid emails and capital-letter emails | 26 / 100 | Set to missing / lowercased |
| Orders with no usable date | 3 | Removed |

**Result: 533 rows in, 497 clean rows out, no missing values left.** The full list is in `reports/cleaning_log.csv`.

![issues](images/5_issues_fixed.png)

## Reports generated
- `reports/sales_report.xlsx`: Summary sheet with KPIs and charts, tables by month, region, category and product, the full cleaned data (filters and frozen header), and the cleaning log
- `reports/sales_report.html`: one-page report with KPIs, charts and the cleaning summary (open it in any browser)

![monthly](images/1_monthly_revenue.png)
![category](images/2_category_revenue.png)

## Key insights from the clean data
- Net revenue is about **₹1.62 crore** from 497 orders (refunded orders are excluded)
- **Electronics brings 71% of revenue**, and the Laptop alone brings 52%
- **October to December delivers 39% of the year's revenue**, with December the best month
- East is the top region (28%), but all four regions are close (23% to 28%)
- 6% of orders were refunded and 13% are still pending, which is worth following up

## How to run
```bash
pip install -r requirements.txt
python clean_and_report.py
```
To clean your own file:
```bash
python clean_and_report.py --input path/to/your_file.csv
```
Your file needs these columns: `Order_ID, Order_Date, Customer_Name, Email, Region, Category, Product, Quantity, Unit_Price, Payment_Status`.

### Run it automatically every day (optional)
- **Windows:** Task Scheduler, create a task that runs `python clean_and_report.py`
- **Mac/Linux:** add a cron job such as `0 8 * * * python /path/to/clean_and_report.py`

## Project structure
```
clean_and_report.py      main script
data/orders_raw.csv      messy input
data/orders_clean.csv    cleaned output
reports/                 Excel report, HTML report, cleaning log
images/                  charts
```

## Tech used
Python, pandas, NumPy, Matplotlib, openpyxl

> Note: the dataset is synthetic sample data created for learning purposes.
