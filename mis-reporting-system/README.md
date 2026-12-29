# Integrated Sales & Business Operations MIS Reporting System

A portfolio project for MIS / reporting analyst roles using **Advanced Excel, MySQL and PowerPoint**.
**NovaTech Solutions is fictional and all data is simulated. This project was built with AI assistance.**

## Results (April 2025 to March 2026)
| Measure | Value |
|---|---|
| Revenue | ₹18.05 crore |
| Target achievement | 95.2% |
| Gross margin | 30.2% |
| Net profit (before tax) | ₹0.94 crore (5.2%) |
| Best / weakest month | March 2026 / January 2026 |

## Folder structure
| Folder | Contents |
|---|---|
| `01_Data` | Original (with data-quality problems) and cleaned data, CSV and Excel |
| `02_Excel` | MIS workbook: daily, weekly, monthly, employee, target, P&L, summary, pivots |
| `03_SQL` | Schema, data, 12 queries with explanations and outputs |
| `04_Monthly_MIS_Reports` | 12 monthly PDF reports |
| `05_Business_Analysis` | Recommendations report and calculated findings |
| `06_Presentation` | 12-slide management deck |
| `07_Documentation` | Project document, beginner guide, formulas, verification results |
| `scripts` | Python and JavaScript that build the project |
| `report_app` | Python (Flask) app: upload, clean, download reports, load into MySQL |
| `offline_web` | Single HTML file that does the cleaning and reports in the browser |

## Dataset
1,245 raw sales rows, 1,200 after cleaning; 30 employees; 12 products; 8 departments; 5 regions; 264 monthly targets; 240 expense records.

## Quick start
1. Excel: open `02_Excel/NovaTech_MIS_Workbook.xlsx` (Microsoft 365 or 2021+).
2. MySQL 8: run `03_SQL/01_create_database.sql`, then `02_insert_data.sql`, then queries from `04_reporting_queries.sql`.
3. Python app: `cd report_app`, `python -m pip install -r requirements.txt`, `python app.py`.
4. Offline page: download `offline_web/MIS_Report_Maker.html` and double-click it.
5. Full steps: `07_Documentation/Beginner_Guide.md`.

## Skills shown
Data cleaning and reconciliation, XLOOKUP / VLOOKUP / INDEX-MATCH, SUMIFS / COUNTIFS, pivot tables, conditional formatting, data validation, relational design, joins, subqueries, management reporting and business analysis.

## Verification
Excel totals match MySQL results on 17 checks (`07_Documentation/verification_results.txt`).
