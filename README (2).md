# Analyse Sales and Margins

**SWYNEX Technologies | Data Analyst Internship | Task 2 of the Retail Profitability project (simulated)**

A reproducible workflow that turns the 483 cleaned transactions from Task 1 into the SWYNEX retail KPIs (net sales, gross profit, gross margin % and return rate) by month, region and category. It produces CSV tables, a formula-driven Excel workbook built on SWYNEX's analysis template, and a validation log. Every total reconciles back to the Task 1 input.

> All data is **synthetic practice data** supplied by SWYNEX. It contains no real customer or student records, passwords or API keys.

## Headline results (January to May 2026)

| KPI | Value |
|---|---|
| Net sales | 699,180.00 |
| Cost of goods | 454,517.12 |
| Gross profit | 244,662.88 |
| Gross margin | 35.0% |
| Return rate | 8.1% (39 of 483 valid transactions) |

### What the numbers show

- **By category:** Home leads on both net sales (190,450) and margin (36.0%). Office has the lowest margin (33.9%) and the lowest return rate (6.0%). Electronics has the highest return rate (10.1%).
- **By region:** West has the highest net sales (195,320) at a 34.5% margin. North has the best margin (36.2%). South is weakest on all three measures: lowest net sales (142,400), lowest margin (33.6%) and the highest return rate (9.7%).
- **By month:** March has the highest net sales (150,400) but the lowest margin (33.1%). February has the best margin (37.1%) and the highest return rate (11.7%). May has the lowest return rate (4.0%).
- **Caution:** margins sit in a narrow band (33.6% to 36.2%) and each month, region and category group holds only a handful of transactions, so these gaps are directional and not conclusive.

## Deliverables

| Deliverable | File |
|---|---|
| Analysis workbook (formulas, built on the SWYNEX template) | `SWYNEX-Task2-Sales-Margin-Analysis.xlsx` |
| Net sales and gross profit by month and category (20 rows, the task's core table) | `analysis_by_month_category.csv` |
| KPI table: month x region x category (79 rows) | `analysis_by_month_region_category.csv` |
| KPIs by category, region and month | `kpi_by_dimension.csv` |
| Overall KPIs and reconciliation counts | `kpi_summary.csv` |
| Rows excluded from analysis, with reasons | `analysis_exclusions.csv` |
| Validation cases (expected, observed, evidence) | `validation-log.csv` |
| Test console log | `test_output.txt` |
| Report (PDF, 4 pages) | `Sales-and-Margin-Analysis-Report.pdf` |
| KPI script | `analyze_sales.py` |
| Workbook builder | `build_workbook.py` |
| Test runner | `run_validation.py` |
| Original input: supplied practice data (525 rows) | `retail-sales-raw.csv` |
| Input data dictionary | `data-dictionary.csv` |
| Task 1 cleaning script (raw to clean, included so the workflow is reproducible here) | `clean_transactions.py` |
| Input: cleaned rows from Task 1 (483 rows) | `retail-sales-clean.csv` |
| Input: SWYNEX template | `analysis-template.xlsx` |
| Synthetic test inputs | `synthetic_*.csv` |

The workbook has five tabs: **Summary** (headline KPIs, reconciliation checks and breakdowns), **Month_Category** (net sales and gross profit by month and category, 20 rows), **Analysis** (the SWYNEX template layout with region added: month, region, category, net_sales, gross_profit, margin_pct, return_rate, 79 rows), **Clean_Data** (the 483 input rows with helper columns) and **Notes** (definitions, assumptions, limitations). All KPI cells are live formulas over `Clean_Data`.

## Original-to-output workflow

```
retail-sales-raw.csv (525 rows, supplied input, never modified)
   |  clean_transactions.py (Task 1): remove 25 duplicates, quarantine 17 invalid rows, tidy labels
   v
retail-sales-clean.csv (483 rows)
   |  analyze_sales.py: KPIs by month x category, month x region x category and by dimension
   v
analysis_by_month_category.csv, analysis_by_month_region_category.csv, kpi_by_dimension.csv, kpi_summary.csv
   |  build_workbook.py: SWYNEX template + live formulas over the clean data
   v
SWYNEX-Task2-Sales-Margin-Analysis.xlsx  and  Sales-and-Margin-Analysis-Report.pdf
```

`retail-sales-clean.csv` in this repository was produced by running `clean_transactions.py` on `retail-sales-raw.csv`, and re-running it reproduces the file exactly. The full Task 1 write-up, quality log and tests are in the separate Task 1 repository (SWYNEX-Clean-transaction-records).

## KPI definitions (SWYNEX reference sheet)

- **Net sales** = sum(quantity x unit_price) for valid, non-returned rows
- **Gross profit** = net sales minus sum(quantity x unit_cost) for the same rows
- **Gross margin %** = gross profit / net sales, reported as N/A when net sales is zero
- **Return rate** = returned valid transactions / all valid transactions

## How to run

Requirements: Python 3.8 or newer. `analyze_sales.py` uses only the standard library. The workbook builder and tests also need `openpyxl` and `pandas` (`pip install openpyxl pandas`).

```bash
python clean_transactions.py --outdir task1_output   # optional: regenerates the cleaned file from the raw input
python analyze_sales.py       # reads retail-sales-clean.csv, writes the CSV outputs
python build_workbook.py      # builds the Excel workbook from the template and the clean data
python run_validation.py      # runs the validation cases, rewrites validation-log.csv
```

Optional flags for `analyze_sales.py`: `--input PATH` and `--outdir PATH`. Exit code `2` means the input was missing, empty or had the wrong columns. Formulas calculate when the workbook is opened in Excel or Google Sheets. The stored values in the delivered file were calculated with LibreOffice and checked against the script (test T06).

## Method

1. **Input**: the 483 cleaned rows produced by Task 1 from the 525-row raw file. The input is only read, never modified.
2. **Input checks**: each row must have an order ID, a real ISO date, region and category, a positive whole quantity, non-negative price and cost, and `returned` of 0 or 1. Failing rows are excluded and logged, not silently fixed. None failed on the real data.
3. **Aggregate** valid rows by month (from the order date), region and category.
4. **Net sales and gross profit** use non-returned rows only. **Return rate** uses all valid rows, so returned orders still count in the denominator.
5. **Reconcile**: group totals equal category, region and month totals and the overall total, and 483 = 444 not returned + 39 returned.

## Reconciliation

| Step | Rows |
|---|---|
| Task 1 raw rows | 525 |
| Duplicates removed in Task 1 | 25 |
| Quarantined in Task 1 (invalid date or missing price) | 17 |
| Valid transactions analysed in Task 2 | 483 |
| Excluded in Task 2 | 0 |
| Of the 483: returned (out of net sales, kept in return rate) | 39 |
| Of the 483: used in net sales | 444 |

## Assumptions and decisions

- **Returned orders** are valid transactions. They are excluded from net sales and gross profit, as the KPI sheet requires, but counted in the return rate.
- **N/A margin**: one group (2026-02 / East / Accessories) has only returned orders, so its net sales are 0 and its margin is N/A, not 0%. Its return rate is 100%.
- **Month** comes from the order date. The data covers 2026-01 to 2026-05.
- **Unit cost** is used as supplied. The data has no discounts, tax or operating costs, so gross margin is a simple product-level margin.

## Validation (6 cases, all passed; see `validation-log.csv`)

| ID | Case | Result |
|---|---|---|
| T01 | Normal input: totals checked against an independent pandas calculation | PASS |
| T02 | Missing file, zero-byte file and header-only file (N/A instead of divide-by-zero) | PASS |
| T03 | Constraint violations: bad returned flag, negative and fractional quantity, impossible date, bad cost, blank region, blank price | PASS |
| T04 | Hand-calculated example with returns and an N/A margin | PASS |
| T05 | Reconciliation of the 79 groups, 20 month-category rows, category, region, month and overall totals | PASS |
| T06 | Workbook formulas match the script on all 79 Analysis rows and all 20 Month_Category rows, with 0 formula errors | PASS |

**Hand-calculated example (T04).** North / Home has three transactions: 2 x 100 (cost 60), 1 x 100 returned, 3 x 50 (cost 30). Net sales = 200 + 150 = 350. Cost = 120 + 90 = 210. Gross profit = 140. Margin = 140 / 350 = 40%. Return rate = 1 / 3. South / Office has one returned order, so net sales = 0, margin = N/A and return rate = 100%. The script returns exactly these values.

The `synthetic_*.csv` files are synthetic and exist only for the tests.

## Limitations

- Groups are small (2 or more transactions each), so group-level margins and return rates move a lot from one order.
- Gross margin ignores operating costs, discounts and tax because the data has none.
- Differences between categories, regions and months are small, so they should be treated as leads to investigate and not as conclusions.
- Excluded Task 1 rows (42 in total) are not analysed here. Their order IDs would need correcting at source to be included.

## Author

Oluwaferanmi Adebanjo, Data Analyst Intern, SWYNEX Technologies
