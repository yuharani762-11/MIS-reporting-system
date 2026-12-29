-- 01_create_database.sql : creates the database, tables, keys and a reporting view (MySQL 8)
-- WARNING: re-running this script deletes and rebuilds the novatech_mis database.
DROP DATABASE IF EXISTS novatech_mis;
CREATE DATABASE novatech_mis CHARACTER SET utf8mb4;
USE novatech_mis;

CREATE TABLE departments (
  department_id   CHAR(3)     PRIMARY KEY,
  department_name VARCHAR(40) NOT NULL UNIQUE,
  department_type VARCHAR(10) NOT NULL,
  department_head VARCHAR(40) NOT NULL
);
CREATE TABLE regions (
  region_id        CHAR(3)     PRIMARY KEY,
  region_name      VARCHAR(20) NOT NULL UNIQUE,
  head_office_city VARCHAR(30) NOT NULL
);
CREATE TABLE employees (
  employee_id    CHAR(4)     PRIMARY KEY,
  employee_name  VARCHAR(40) NOT NULL,
  gender         CHAR(1),
  department_id  CHAR(3)     NOT NULL,
  designation    VARCHAR(40) NOT NULL,
  region_id      CHAR(3)     NOT NULL,
  joining_date   DATE        NOT NULL,
  monthly_salary INT         NOT NULL CHECK (monthly_salary > 0),
  status         VARCHAR(10) NOT NULL,
  FOREIGN KEY (department_id) REFERENCES departments(department_id),
  FOREIGN KEY (region_id)     REFERENCES regions(region_id)
);
CREATE TABLE products (
  product_id   CHAR(4)     PRIMARY KEY,
  product_name VARCHAR(50) NOT NULL,
  category     VARCHAR(20) NOT NULL,
  unit_price   INT         NOT NULL,
  unit_cost    INT         NOT NULL
);
CREATE TABLE sales (
  transaction_id   CHAR(6)     PRIMARY KEY,
  transaction_date DATE        NOT NULL,
  employee_id      CHAR(4)     NOT NULL,
  product_id       CHAR(4)     NOT NULL,
  region_id        CHAR(3)     NOT NULL,
  customer_type    VARCHAR(20) NOT NULL,
  quantity         INT         NOT NULL CHECK (quantity > 0),
  unit_price       INT         NOT NULL,
  discount_pct     INT         NOT NULL DEFAULT 0 CHECK (discount_pct BETWEEN 0 AND 100),
  payment_mode     VARCHAR(20) NOT NULL,
  FOREIGN KEY (employee_id) REFERENCES employees(employee_id),
  FOREIGN KEY (product_id)  REFERENCES products(product_id),
  FOREIGN KEY (region_id)   REFERENCES regions(region_id),
  INDEX idx_sales_date (transaction_date)
);
CREATE TABLE targets (
  target_id     CHAR(6) PRIMARY KEY,
  month_start   DATE    NOT NULL,
  employee_id   CHAR(4) NOT NULL,
  target_amount INT     NOT NULL,
  UNIQUE (month_start, employee_id),
  FOREIGN KEY (employee_id) REFERENCES employees(employee_id)
);
CREATE TABLE expenses (
  expense_id    CHAR(6)      PRIMARY KEY,
  expense_date  DATE         NOT NULL,
  department_id CHAR(3)      NOT NULL,
  category      VARCHAR(30)  NOT NULL,
  description   VARCHAR(100),
  amount        INT          NOT NULL CHECK (amount >= 0),
  payment_mode  VARCHAR(20),
  FOREIGN KEY (department_id) REFERENCES departments(department_id)
);

-- A view = a saved query. It adds revenue and cost to every sale so reports stay short.
CREATE VIEW v_sales AS
SELECT s.*, p.product_name, p.category,
       ROUND(s.quantity * s.unit_price * (100 - s.discount_pct) / 100, 0) AS revenue,
       s.quantity * p.unit_cost AS cogs
FROM sales s
INNER JOIN products p ON p.product_id = s.product_id;
