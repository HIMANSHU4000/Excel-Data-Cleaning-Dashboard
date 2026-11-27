# Excel Data Cleaning & Reporting Dashboard

End-to-end data cleaning, standardization, error handling, and regional profitability visualization built in Microsoft Excel.

## Repository Files

* **`Data Cleaning Start.xlsx`** — Original raw dataset containing inconsistent text casing, extra whitespace, combined attributes, duplicate records, missing entries, and division errors.
* **`Data_Cleaning_Completed.xlsx`** — Cleaned and formatted dataset (`Sheet1 (2)`) paired with an interactive PivotChart summary (`Dashboard`).

## Data Cleaning & Transformation Pipeline

1. **Text Standardization:** Converted all client names in `Client` to uniform lowercase (`LOWER`) and normalized spacing and capitalization in `Contact` (`TRIM` + `PROPER`), locking outputs as static values.
2. **Attribute Splitting:** Separated combined `Department_Region` strings into distinct `Department` and `Region` columns using **Text to Columns** with an underscore (`_`) delimiter.
3. **Deduplication:** Identified and removed duplicate transaction rows across the table, leaving **31 unique records**.
4. **Missing Value Handling:** Located all blank cells across `Payment` and `Revenue` via **Go To Special → Blanks** and standardized them as `N/A`.
5. **Formula Error Resolution:** Wrapped the `Profit Margin` calculation in `=IFERROR(Profit/Revenue, "N/A")` to eliminate `#DIV/0!` and `#VALUE!` errors on rows with missing revenue.
6. **Report Formatting:** Styled table headers, autofitted column widths, applied currency and percentage formatting, and disabled worksheet gridlines for clean presentation.

## Key Insights (`Dashboard` Tab)

A PivotTable and horizontal bar **PivotChart** summarize **Total Profit by Region** across **$28,845** in total profit:

| Region | Total Profit |
| :--- | ---: |
| **New York** | $8,827 |
| **Texas** | $8,076 |
| **California** | $7,738 |
| **Florida** | $4,204 |
| **N/A** | $0 |
| **Grand Total** | **$28,845** |

## Tools Used

* **Microsoft Excel** (Text Functions, Text to Columns, Remove Duplicates, Go To Special, `IFERROR`, PivotTables, PivotCharts)
*
