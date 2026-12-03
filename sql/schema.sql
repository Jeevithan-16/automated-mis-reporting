-- Sales Tracking database (MySQL) - 10 linked tables
CREATE DATABASE IF NOT EXISTS sales_tracking;
USE sales_tracking;

CREATE TABLE departments (department_id INT PRIMARY KEY, department_name VARCHAR(50) NOT NULL);
CREATE TABLE employees (employee_id INT PRIMARY KEY, employee_name VARCHAR(80) NOT NULL, department_id INT,
  monthly_target DECIMAL(12,2), FOREIGN KEY (department_id) REFERENCES departments(department_id));
CREATE TABLE categories (category_id INT PRIMARY KEY, category_name VARCHAR(50) NOT NULL);
CREATE TABLE suppliers (supplier_id INT PRIMARY KEY, supplier_name VARCHAR(80) NOT NULL, city VARCHAR(50));
CREATE TABLE products (product_id INT PRIMARY KEY, product_name VARCHAR(80) NOT NULL, category_id INT, supplier_id INT,
  unit_price DECIMAL(10,2), FOREIGN KEY (category_id) REFERENCES categories(category_id),
  FOREIGN KEY (supplier_id) REFERENCES suppliers(supplier_id));
CREATE TABLE customers (customer_id INT PRIMARY KEY, customer_name VARCHAR(80) NOT NULL, city VARCHAR(50), segment VARCHAR(20));
CREATE TABLE orders (order_id INT PRIMARY KEY, customer_id INT, employee_id INT, order_date DATE, order_total DECIMAL(12,2),
  FOREIGN KEY (customer_id) REFERENCES customers(customer_id), FOREIGN KEY (employee_id) REFERENCES employees(employee_id));
CREATE TABLE order_details (order_detail_id INT PRIMARY KEY, order_id INT, product_id INT, quantity INT, unit_price DECIMAL(10,2),
  FOREIGN KEY (order_id) REFERENCES orders(order_id), FOREIGN KEY (product_id) REFERENCES products(product_id));
CREATE TABLE payments (payment_id INT PRIMARY KEY, order_id INT, payment_date DATE, amount DECIMAL(12,2), payment_mode VARCHAR(20),
  FOREIGN KEY (order_id) REFERENCES orders(order_id));
CREATE TABLE shipments (shipment_id INT PRIMARY KEY, order_id INT, ship_date DATE, delivery_date DATE, status VARCHAR(20),
  FOREIGN KEY (order_id) REFERENCES orders(order_id));
