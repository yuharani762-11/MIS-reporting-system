-- 03_load_csv_alternative.sql : OPTIONAL. Use INSTEAD OF 02_insert_data.sql (never both).
-- Start the client with:  mysql --local-infile=1 -u root -p   (run from the project folder)
-- Server setting needed once:  SET GLOBAL local_infile = 1;
USE novatech_mis;
LOAD DATA LOCAL INFILE '01_Data/Cleaned/departments.csv' INTO TABLE departments
FIELDS TERMINATED BY ',' OPTIONALLY ENCLOSED BY '"' LINES TERMINATED BY '\r\n' IGNORE 1 LINES
(department_id, department_name, department_type, department_head);
LOAD DATA LOCAL INFILE '01_Data/Cleaned/regions.csv' INTO TABLE regions
FIELDS TERMINATED BY ',' OPTIONALLY ENCLOSED BY '"' LINES TERMINATED BY '\r\n' IGNORE 1 LINES
(region_id, region_name, head_office_city);
LOAD DATA LOCAL INFILE '01_Data/Cleaned/employees.csv' INTO TABLE employees
FIELDS TERMINATED BY ',' OPTIONALLY ENCLOSED BY '"' LINES TERMINATED BY '\r\n' IGNORE 1 LINES
(employee_id, employee_name, gender, department_id, designation, region_id, joining_date, monthly_salary, status);
LOAD DATA LOCAL INFILE '01_Data/Cleaned/products.csv' INTO TABLE products
FIELDS TERMINATED BY ',' OPTIONALLY ENCLOSED BY '"' LINES TERMINATED BY '\r\n' IGNORE 1 LINES
(product_id, product_name, category, unit_price, unit_cost);
LOAD DATA LOCAL INFILE '01_Data/Cleaned/sales.csv' INTO TABLE sales
FIELDS TERMINATED BY ',' OPTIONALLY ENCLOSED BY '"' LINES TERMINATED BY '\r\n' IGNORE 1 LINES
(transaction_id, transaction_date, employee_id, product_id, region_id, customer_type, quantity, unit_price, discount_pct, payment_mode);
LOAD DATA LOCAL INFILE '01_Data/Cleaned/targets.csv' INTO TABLE targets
FIELDS TERMINATED BY ',' OPTIONALLY ENCLOSED BY '"' LINES TERMINATED BY '\r\n' IGNORE 1 LINES
(target_id, month_start, employee_id, target_amount);
LOAD DATA LOCAL INFILE '01_Data/Cleaned/expenses.csv' INTO TABLE expenses
FIELDS TERMINATED BY ',' OPTIONALLY ENCLOSED BY '"' LINES TERMINATED BY '\r\n' IGNORE 1 LINES
(expense_id, expense_date, department_id, category, description, amount, payment_mode);
