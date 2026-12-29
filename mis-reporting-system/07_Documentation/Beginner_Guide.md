# Beginner guide: how to run and explain this project

## A. Look around first (10 minutes)
1. Unzip the project folder.
2. Open `02_Excel/NovaTech_MIS_Workbook.xlsx`. If Excel shows a yellow bar, click **Enable Editing**.
3. Start on **Management_Summary** and change the month in cell B4.

### Check that everything is in order
From the project folder, in PowerShell:
```
python -m pip install -r scripts\requirements.txt
python scripts\check_project.py
```
Every line should say PASS. This only reads the files. It does not test MySQL Server or Microsoft Office on your computer.

## B. Excel, step by step
You need Microsoft 365 or Excel 2021+ because of XLOOKUP.

### 1. Clean the data yourself (practice)
Open `01_Data/Original/sales_raw.csv` and save a copy as `.xlsx`.

| Step | How |
|---|---|
| Remove duplicates | Select the data > **Data > Remove Duplicates** > tick only `transaction_id` |
| Trim spaces and fix case | In a helper column: `=UPPER(TRIM(C2))`, fill down, then copy and **Paste Values** over the original |
| Fix text dates | Filter the date column for text entries. The file mixes `dd/mm/yyyy` and `dd-Mon-yyyy`. Use **Data > Text to Columns > Date > DMY** for the first kind, and `=DATEVALUE(B2)` for the second (check day and month against the original) |
| Fill missing region | `=IF(E2="",XLOOKUP(C2,Employees!A:A,Employees!F:F),E2)` |
| Fill missing price | `=IF(H2="",XLOOKUP(D2,Products!A:A,Products!D:D),H2)` |
| Missing discount / payment mode | Enter `0` / `Not Specified` |
| Invalid rows | Filter and delete: blank or non-positive quantity, unknown employee ID, date outside Apr 2025 to Mar 2026 |

Copy the Employees and Products sheets into your practice file before using the lookups. You should end with **1,200 rows**.
The sheet **Raw_Data** flags every problem in column N, and **Cleaning_Log** lists each change.

### 2. Understand the main formulas
| Formula | Plain English |
|---|---|
| `=SUMIFS(s_Revenue,s_Month,A5)` | Add revenue for rows whose month equals A5 |
| `=COUNTIFS(s_Date,A10)` | Count sales on the date in A10 |
| `=XLOOKUP(key,key_list,result_list,"Not found")` | Find the key and return the matching value |
| `=VLOOKUP(C2,table,4,FALSE)` | Find C2 in the first column, return the 4th column, exact match |
| `=INDEX(result,MATCH(key,list,0))` | MATCH finds the position, INDEX returns the value there |
| `=IF(a>=1,"Achieved",IF(a>=0.9,"Near Target","Below Target"))` | Nested IF, checked left to right |
| `=IFERROR(x/y,0)` | Show 0 instead of an error |

`s_Revenue`, `s_Month` and similar are **named ranges**: see **Formulas > Name Manager**. Exact cell formulas are in `Excel_Formulas.md`.

### 3. Build a pivot table and pivot chart
1. Click any cell in **Cleaned_Data** > **Insert > PivotTable** > New Worksheet.
2. Drag `Product_Name` to **Rows** and `Revenue` to **Values** (it should say Sum of Revenue).
3. With the pivot selected: **PivotTable Analyze > PivotChart** > Bar.
4. After data changes: right-click the pivot > **Refresh**.

### 4. Conditional formatting and validation
- Colour a status column: select it > **Home > Conditional Formatting > Highlight Cells Rules > Text that Contains**.
- Drop-down list: select a cell > **Data > Data Validation > Allow: List** > choose the source range.

## C. MySQL, step by step
1. Install **MySQL Community Server 8** and **MySQL Workbench** from dev.mysql.com. Remember the root password.
2. Open Workbench and connect to your local server.
3. **File > Open SQL Script** > `03_SQL/01_create_database.sql` > click the lightning icon. (This deletes and rebuilds `novatech_mis` if it already exists.)
4. Run `02_insert_data.sql` the same way.
5. Check: `SELECT COUNT(*) FROM novatech_mis.sales;` should give **1200**.
6. Open `04_reporting_queries.sql`. Put the cursor inside one query and press **Ctrl+Enter** to run just that one.

**Other ways to import:** `03_load_csv_alternative.sql` uses `LOAD DATA` (read the notes at the top), or in Workbench right-click a table > **Table Data Import Wizard**. Use one method only, on empty tables, or you will get duplicate key errors.

| Error | Fix |
|---|---|
| Duplicate entry for key PRIMARY | Data already loaded. Rerun script 01, then load once |
| Cannot add or update a child row | Load parent tables first: departments, regions, employees, products |
| Loading local data is disabled | Use script 02 instead |

## D. PowerPoint
1. Open `06_Presentation/NovaTech_Management_Report.pptx`.
2. Replace **[Your Name]** on slide 1.
3. Read the speaker notes under each slide. Press **F5** to present.
4. To change a chart number: right-click the chart > **Edit Data**.

## E. Rebuild the files with Python (optional)
From the project folder:
```
pip install -r scripts/requirements.txt
python scripts/01_generate_data.py
python scripts/02_clean_data.py
python scripts/03_export_excel_datasets.py
python scripts/04_build_sql.py
python scripts/06_build_excel.py     # then open in Excel and save, to store calculated values
python scripts/09_analyse.py
python scripts/10_monthly_reports.py
python scripts/11_build_documents.py
```
`05_run_queries.py` needs a loaded database and the `mysql` command; with a password use `python scripts/05_run_queries.py -u root -p`. `08_verify.py` then compares the workbook with those results. The presentation script needs Node.js: `npm install pptxgenjs`, then `node scripts/12_build_presentation.js`.
`04_reporting_queries.sql` and `SQL_Queries_Explained.md` are maintained by hand.

## F. Explaining it in an interview
- **30 seconds:** "I built a practice MIS system on simulated data for an IT company: I cleaned a raw sales export, built Excel and MySQL reports on the same data, and presented findings to a management audience."
- **Why clean the data?** 30 duplicates and 15 unusable rows would have distorted totals.
- **How do you know the numbers are right?** Record counts reconcile and Excel matches SQL on 17 checks.
- **Why aggregate before joining targets to sales?** Joining row to row repeats targets and inflates totals.
- **One insight:** work out your own answer from the Recommendations report before the interview.

Be honest that the company and data are simulated, and practise every formula and query until you can write it yourself.
