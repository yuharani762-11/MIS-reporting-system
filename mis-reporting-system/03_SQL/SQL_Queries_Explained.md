# SQL reporting queries, explained in simple English

All queries use the database `novatech_mis`. `v_sales` is a view (saved query) created in `01_create_database.sql`; it adds `revenue` and `cogs` to each sale.

## 1. Daily Sales Report

**Question:** What did we sell on each day of March 2026?

```sql
SELECT transaction_date,
       DAYNAME(transaction_date) AS day_name,
       COUNT(*)      AS transactions,
       SUM(quantity) AS quantity_sold,
       SUM(revenue)  AS total_revenue
FROM v_sales
WHERE transaction_date BETWEEN '2026-03-01' AND '2026-03-31'
GROUP BY transaction_date
ORDER BY transaction_date;
```

**How it works**

- `SELECT` lists the columns we want to see.
- `WHERE` keeps only dates in March 2026. Change the two dates for any other period.
- `GROUP BY` makes one row per date.
- `COUNT(*)` counts sales; `SUM` adds quantity and revenue.
- `DAYNAME` is a date function that returns Monday, Tuesday and so on.
- `ORDER BY` lists the days in calendar order.

## 2. Monthly Revenue and Growth

**Question:** How much did we earn each month, and how did it change?

```sql
SELECT DATE_FORMAT(cur.month_start, '%b-%Y') AS month,
       cur.revenue,
       prv.revenue AS previous_month_revenue,
       ROUND((cur.revenue - prv.revenue) * 100 / prv.revenue, 2) AS growth_pct
FROM (SELECT DATE_SUB(transaction_date, INTERVAL DAYOFMONTH(transaction_date)-1 DAY) AS month_start,
             SUM(revenue) AS revenue
      FROM v_sales GROUP BY month_start) AS cur
LEFT JOIN
     (SELECT DATE_SUB(transaction_date, INTERVAL DAYOFMONTH(transaction_date)-1 DAY) AS month_start,
             SUM(revenue) AS revenue
      FROM v_sales GROUP BY month_start) AS prv
  ON prv.month_start = DATE_SUB(cur.month_start, INTERVAL 1 MONTH)
ORDER BY cur.month_start;
```

**How it works**

- Each subquery (the part in brackets) totals revenue per month. `DATE_SUB` turns every date into the 1st of its month.
- `LEFT JOIN` puts the previous month's total beside the current month.
- April has no previous month in the data, so it shows `NULL`. A `LEFT JOIN` keeps the row anyway.
- Growth % = (this month − last month) ÷ last month × 100.

## 3. Employee Performance

**Question:** How is every salesperson performing?

```sql
SELECT e.employee_id, e.employee_name, d.department_name,
       COUNT(s.transaction_id)            AS transactions,
       COALESCE(SUM(s.quantity), 0)       AS quantity_sold,
       COALESCE(SUM(s.revenue), 0)        AS total_revenue,
       ROUND(AVG(s.revenue), 0)           AS average_sale,
       COUNT(DISTINCT s.transaction_date) AS selling_days,
       ROUND(SUM(s.revenue) / COUNT(DISTINCT s.transaction_date), 0) AS revenue_per_selling_day
FROM employees e
INNER JOIN departments d ON d.department_id = e.department_id
LEFT JOIN  v_sales s     ON s.employee_id   = e.employee_id
WHERE d.department_type = 'Sales'
GROUP BY e.employee_id, e.employee_name, d.department_name
ORDER BY total_revenue DESC;
```

**How it works**

- `INNER JOIN` adds the department name.
- `LEFT JOIN` keeps a salesperson in the list even with zero sales.
- `COALESCE` shows 0 instead of a blank.
- The last column is a simple productivity measure: revenue per day on which the person made a sale.

## 4. Department-wise Performance

**Question:** Which department earns what, against its target?

```sql
SELECT d.department_name, d.department_type,
       COUNT(e.employee_id)        AS headcount,
       COALESCE(SUM(s.revenue), 0) AS revenue,
       COALESCE(SUM(t.target), 0)  AS target,
       ROUND(SUM(s.revenue) * 100 / SUM(t.target), 2) AS achievement_pct,
       CASE WHEN SUM(t.target) IS NULL THEN 'No sales target'
            WHEN SUM(s.revenue) >= SUM(t.target) THEN 'Achieved'
            ELSE 'Missed' END AS status
FROM departments d
LEFT JOIN employees e ON e.department_id = d.department_id
LEFT JOIN (SELECT employee_id, SUM(revenue) AS revenue FROM v_sales GROUP BY employee_id) s
       ON s.employee_id = e.employee_id
LEFT JOIN (SELECT employee_id, SUM(target_amount) AS target FROM targets GROUP BY employee_id) t
       ON t.employee_id = e.employee_id
GROUP BY d.department_id, d.department_name, d.department_type
ORDER BY revenue DESC;
```

**How it works**

- Sales and targets are each totalled per employee first. Joining the raw tables directly would repeat rows and inflate the totals.
- `LEFT JOIN` from departments keeps support departments, which have no sales.
- `CASE` labels each department.

## 5. Monthly Target vs Achievement

**Question:** Did the company hit its target each month?

```sql
SELECT DATE_FORMAT(t.month_start, '%b-%Y') AS month,
       t.target, a.actual,
       ROUND(a.actual * 100 / t.target, 2) AS achievement_pct,
       a.actual - t.target AS target_gap,
       CASE WHEN a.actual >= t.target        THEN 'Achieved'
            WHEN a.actual >= t.target * 0.90 THEN 'Near Target'
            ELSE 'Below Target' END AS status
FROM (SELECT month_start, SUM(target_amount) AS target FROM targets GROUP BY month_start) t
LEFT JOIN (SELECT DATE_SUB(transaction_date, INTERVAL DAYOFMONTH(transaction_date)-1 DAY) AS month_start,
                  SUM(revenue) AS actual
           FROM v_sales GROUP BY month_start) a ON a.month_start = t.month_start
ORDER BY t.month_start;
```

**How it works**

- Targets and actual sales are totalled per month separately, then joined on the month.
- A negative `target_gap` means a shortfall.
- `CASE` checks conditions from top to bottom: 100% or more, then 90% or more, otherwise below.

## 6. Top-performing Employees

**Question:** Who achieved 100% or more of the annual target?

```sql
SELECT e.employee_name, x.revenue, x.target,
       ROUND(x.revenue * 100 / x.target, 2) AS achievement_pct
FROM employees e
INNER JOIN (SELECT t.employee_id, t.target, s.revenue
            FROM (SELECT employee_id, SUM(target_amount) AS target
                  FROM targets GROUP BY employee_id) t
            INNER JOIN (SELECT employee_id, SUM(revenue) AS revenue
                  FROM v_sales GROUP BY employee_id HAVING SUM(revenue) > 0) s
              ON s.employee_id = t.employee_id) x ON x.employee_id = e.employee_id
WHERE x.revenue >= x.target
ORDER BY achievement_pct DESC;
```

**How it works**

- The inner subqueries work out each person's yearly target and revenue.
- `HAVING` filters groups after adding them up (here: people with some revenue).
- `WHERE` then keeps only those at or above target, best first.

## 7. Underperforming Employees

**Question:** Who is below 80% of target?

```sql
SELECT e.employee_name, d.department_name,
       COALESCE(SUM(a.revenue), 0) AS revenue,
       SUM(t.target_amount) AS target,
       ROUND(COALESCE(SUM(a.revenue), 0) * 100 / SUM(t.target_amount), 2) AS achievement_pct
FROM targets t
INNER JOIN employees e   ON e.employee_id = t.employee_id
INNER JOIN departments d ON d.department_id = e.department_id
LEFT JOIN (SELECT employee_id,
                  DATE_SUB(transaction_date, INTERVAL DAYOFMONTH(transaction_date)-1 DAY) AS month_start,
                  SUM(revenue) AS revenue
           FROM v_sales GROUP BY employee_id, month_start) a
  ON a.employee_id = t.employee_id AND a.month_start = t.month_start
GROUP BY e.employee_id, e.employee_name, d.department_name
HAVING achievement_pct < 80
ORDER BY achievement_pct;
```

**How it works**

- Each monthly target is matched with that month's actual sales for the same person.
- `HAVING achievement_pct < 80` keeps only people below 80% for the full year.
- 80% is the review line used in this project; change it to suit company policy.

## 8. Product-wise Sales

**Question:** Which products bring in the most revenue and profit?

```sql
SELECT p.product_name, p.category,
       COALESCE(SUM(s.quantity), 0) AS quantity_sold,
       SUM(s.revenue)               AS revenue,
       SUM(s.revenue - s.cogs)      AS gross_profit,
       ROUND(SUM(s.revenue - s.cogs) * 100 / SUM(s.revenue), 2) AS gross_margin_pct,
       ROUND(SUM(s.revenue) * 100 / (SELECT SUM(revenue) FROM v_sales), 2) AS revenue_share_pct
FROM products p
LEFT JOIN v_sales s ON s.product_id = p.product_id
GROUP BY p.product_id, p.product_name, p.category
ORDER BY revenue DESC;
```

**How it works**

- `LEFT JOIN` would also show a product that never sold.
- Gross profit = revenue − cost of goods sold.
- The subquery in brackets gives company revenue, used to work out each product's share.

## 9. Region-wise Sales

**Question:** How does each region perform?

```sql
SELECT r.region_name,
       COUNT(s.transaction_id)       AS transactions,
       SUM(s.quantity)               AS quantity_sold,
       SUM(s.revenue)                AS revenue,
       COUNT(DISTINCT s.employee_id) AS salespeople,
       ROUND(SUM(s.revenue) / COUNT(DISTINCT s.employee_id), 0) AS revenue_per_salesperson
FROM regions r
LEFT JOIN v_sales s ON s.region_id = r.region_id
GROUP BY r.region_id, r.region_name
ORDER BY revenue DESC;
```

**How it works**

- One row per region.
- Revenue per salesperson makes regions with different team sizes comparable.

## 10. Monthly Expenses

**Question:** What did we spend each month, by main category?

```sql
SELECT DATE_FORMAT(MIN(expense_date), '%b-%Y') AS month,
       SUM(CASE WHEN category = 'Salaries' THEN amount ELSE 0 END) AS salaries,
       SUM(CASE WHEN category = 'Office Rent' THEN amount ELSE 0 END) AS office_rent,
       SUM(CASE WHEN category = 'Marketing & Advertising' THEN amount ELSE 0 END) AS marketing,
       SUM(CASE WHEN category = 'Logistics' THEN amount ELSE 0 END) AS logistics,
       SUM(CASE WHEN category NOT IN ('Salaries','Office Rent','Marketing & Advertising','Logistics')
                THEN amount ELSE 0 END) AS other_expenses,
       SUM(amount) AS total_expenses
FROM expenses
GROUP BY YEAR(expense_date), MONTH(expense_date)
ORDER BY YEAR(expense_date), MONTH(expense_date);
```

**How it works**

- `CASE` inside `SUM` turns category rows into columns.
- `YEAR` and `MONTH` group all expenses of the same month.

## 11. Highest Expense Categories

**Question:** Which categories cost more than ₹25 lakh in the year?

```sql
SELECT category, SUM(amount) AS total_amount,
       ROUND(SUM(amount) * 100 / (SELECT SUM(amount) FROM expenses), 2) AS share_pct
FROM expenses
GROUP BY category
HAVING SUM(amount) > 2500000
ORDER BY total_amount DESC;
```

**How it works**

- `HAVING` filters after grouping, which `WHERE` cannot do.
- The subquery supplies total expenses for the share %.

## 12. Profit and Loss Analysis

**Question:** What is the monthly profit?

```sql
SELECT DATE_FORMAT(s.month_start, '%b-%Y') AS month,
       s.revenue, s.cogs,
       s.revenue - s.cogs AS gross_profit,
       x.opex AS operating_expenses,
       s.revenue - s.cogs - x.opex AS net_profit,
       ROUND((s.revenue - s.cogs - x.opex) * 100 / s.revenue, 2) AS net_margin_pct,
       CASE WHEN s.revenue - s.cogs - x.opex >= 0 THEN 'Profit' ELSE 'Loss' END AS result
FROM (SELECT DATE_SUB(transaction_date, INTERVAL DAYOFMONTH(transaction_date)-1 DAY) AS month_start,
             SUM(revenue) AS revenue, SUM(cogs) AS cogs
      FROM v_sales GROUP BY month_start) s
INNER JOIN (SELECT DATE_SUB(expense_date, INTERVAL DAYOFMONTH(expense_date)-1 DAY) AS month_start,
                   SUM(amount) AS opex
            FROM expenses GROUP BY month_start) x ON x.month_start = s.month_start
ORDER BY s.month_start;
```

**How it works**

- Sales and expenses are totalled per month separately and then joined.
- Gross profit = revenue − COGS. Net profit = gross profit − operating expenses.
- Net profit here is before income tax, interest and depreciation, which are not in the data.
