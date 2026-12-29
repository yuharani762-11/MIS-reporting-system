-- 04_reporting_queries.sql : run after the database is loaded
USE novatech_mis;

-- QUERY 1: Daily Sales Report
-- Business question: What did we sell on each day of March 2026?
SELECT transaction_date,
       DAYNAME(transaction_date) AS day_name,
       COUNT(*)      AS transactions,
       SUM(quantity) AS quantity_sold,
       SUM(revenue)  AS total_revenue
FROM v_sales
WHERE transaction_date BETWEEN '2026-03-01' AND '2026-03-31'
GROUP BY transaction_date
ORDER BY transaction_date;

-- QUERY 2: Monthly Revenue and Growth
-- Business question: How much did we earn each month, and how did it change?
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

-- QUERY 3: Employee Performance
-- Business question: How is every salesperson performing?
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

-- QUERY 4: Department-wise Performance
-- Business question: Which department earns what, against its target?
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

-- QUERY 5: Monthly Target vs Achievement
-- Business question: Did the company hit its target each month?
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

-- QUERY 6: Top-performing Employees
-- Business question: Who achieved 100% or more of the annual target?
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

-- QUERY 7: Underperforming Employees
-- Business question: Who is below 80% of target?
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

-- QUERY 8: Product-wise Sales
-- Business question: Which products bring in the most revenue and profit?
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

-- QUERY 9: Region-wise Sales
-- Business question: How does each region perform?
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

-- QUERY 10: Monthly Expenses
-- Business question: What did we spend each month, by main category?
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

-- QUERY 11: Highest Expense Categories
-- Business question: Which categories cost more than ₹25 lakh in the year?
SELECT category, SUM(amount) AS total_amount,
       ROUND(SUM(amount) * 100 / (SELECT SUM(amount) FROM expenses), 2) AS share_pct
FROM expenses
GROUP BY category
HAVING SUM(amount) > 2500000
ORDER BY total_amount DESC;

-- QUERY 12: Profit and Loss Analysis
-- Business question: What is the monthly profit?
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
