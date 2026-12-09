-- Cyrus Information Technologies (Pvt) Ltd
-- Invoice Management System - MySQL 8.0+ schema
-- Import this file into MySQL Workbench or run:
--   mysql -u root -p < cyrus_invoice_mysql.sql
--
-- This script creates the database and tables only.
-- It does NOT contain customer, product, or invoice records.
-- Create the first administrator through the application setup process.

CREATE DATABASE IF NOT EXISTS cyrus_invoice
  CHARACTER SET utf8mb4
  COLLATE utf8mb4_unicode_ci;

USE cyrus_invoice;

CREATE TABLE IF NOT EXISTS users (
    id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    username VARCHAR(100) NOT NULL,
    password VARCHAR(255) NOT NULL,
    role VARCHAR(30) NOT NULL DEFAULT 'user',
    is_active BOOLEAN NOT NULL DEFAULT TRUE,
    created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (id),
    UNIQUE KEY uq_users_username (username)
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS customers (
    id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    tin VARCHAR(50) NULL,
    name VARCHAR(255) NOT NULL,
    address TEXT NULL,
    phone VARCHAR(80) NULL,
    created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    PRIMARY KEY (id),
    KEY idx_customers_name (name),
    KEY idx_customers_tin (tin)
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS products (
    id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    code VARCHAR(100) NULL,
    description TEXT NOT NULL,
    price DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    is_active BOOLEAN NOT NULL DEFAULT TRUE,
    created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    PRIMARY KEY (id),
    KEY idx_products_code (code),
    KEY idx_products_description (description(191))
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS settings (
    setting_key VARCHAR(100) NOT NULL,
    setting_value LONGTEXT NULL,
    updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    PRIMARY KEY (setting_key)
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS invoices (
    id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    invoice_no VARCHAR(40) NOT NULL,
    invoice_date DATE NOT NULL,
    supply_date DATE NOT NULL,
    customer_id BIGINT UNSIGNED NULL,
    salesperson VARCHAR(150) NULL,
    quote_ref VARCHAR(150) NULL,
    customer_po VARCHAR(150) NULL,
    delivery_address TEXT NULL,
    payment_mode VARCHAR(50) NULL,
    terms VARCHAR(255) NULL,
    subtotal DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    vat DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    total DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    amount_words TEXT NULL,
    status VARCHAR(30) NOT NULL DEFAULT 'Issued',
    created_by VARCHAR(100) NULL,
    created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (id),
    UNIQUE KEY uq_invoices_invoice_no (invoice_no),
    KEY idx_invoices_date (invoice_date),
    KEY idx_invoices_customer (customer_id),
    KEY idx_invoices_status (status),
    CONSTRAINT fk_invoices_customer
      FOREIGN KEY (customer_id) REFERENCES customers(id)
      ON UPDATE CASCADE ON DELETE SET NULL
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS invoice_items (
    id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    invoice_id BIGINT UNSIGNED NOT NULL,
    item_code VARCHAR(100) NULL,
    description TEXT NOT NULL,
    unit_price DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    qty DECIMAL(18,4) NOT NULL DEFAULT 0.0000,
    extended DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    PRIMARY KEY (id),
    KEY idx_invoice_items_invoice (invoice_id),
    CONSTRAINT fk_invoice_items_invoice
      FOREIGN KEY (invoice_id) REFERENCES invoices(id)
      ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS quotations (
    id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    quotation_no VARCHAR(40) NOT NULL,
    quotation_date DATE NOT NULL,
    valid_until DATE NULL,
    customer_id BIGINT UNSIGNED NULL,
    salesperson VARCHAR(150) NULL,
    customer_po VARCHAR(150) NULL,
    delivery_address TEXT NULL,
    payment_mode VARCHAR(50) NULL,
    terms VARCHAR(255) NULL,
    subtotal DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    vat DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    total DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    amount_words TEXT NULL,
    status VARCHAR(30) NOT NULL DEFAULT 'Draft',
    converted_invoice_id BIGINT UNSIGNED NULL,
    created_by VARCHAR(100) NULL,
    created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (id),
    UNIQUE KEY uq_quotations_quotation_no (quotation_no),
    KEY idx_quotations_date (quotation_date),
    KEY idx_quotations_customer (customer_id),
    KEY idx_quotations_status (status),
    CONSTRAINT fk_quotations_customer
      FOREIGN KEY (customer_id) REFERENCES customers(id)
      ON UPDATE CASCADE ON DELETE SET NULL,
    CONSTRAINT fk_quotations_invoice
      FOREIGN KEY (converted_invoice_id) REFERENCES invoices(id)
      ON UPDATE CASCADE ON DELETE SET NULL
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS quotation_items (
    id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    quotation_id BIGINT UNSIGNED NOT NULL,
    item_code VARCHAR(100) NULL,
    description TEXT NOT NULL,
    unit_price DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    qty DECIMAL(18,4) NOT NULL DEFAULT 0.0000,
    extended DECIMAL(18,2) NOT NULL DEFAULT 0.00,
    PRIMARY KEY (id),
    KEY idx_quotation_items_quotation (quotation_id),
    CONSTRAINT fk_quotation_items_quotation
      FOREIGN KEY (quotation_id) REFERENCES quotations(id)
      ON UPDATE CASCADE ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS logs (
    id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    username VARCHAR(100) NULL,
    action VARCHAR(100) NOT NULL,
    detail TEXT NULL,
    created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (id),
    KEY idx_logs_created_at (created_at),
    KEY idx_logs_username (username),
    KEY idx_logs_action (action)
) ENGINE=InnoDB;

-- Default company/invoice settings. Review and edit before issuing invoices.
INSERT INTO settings (setting_key, setting_value) VALUES
('company_tin', '102436385'),
('company_name', 'Cyrus Information Technologies (Pvt) Ltd'),
('company_address', 'No 30, Dharmarama Road,\nColombo - 06\nSri Lanka'),
('company_phone', '(+94) 11 227 8921'),
('footer', 'No 30, Dharmarama Road, Colombo-6, Sri Lanka. 00600, Sri Lanka. Tel: (94) 011 22 78 921 Email: sales@cyrusit.lk'),
('bank_text', 'Payment should be made by cheque or fund transfer. Cheque to be drawn in favour of “Cyrus Information Technologies (Pvt) Ltd” / Sampath Bank PLC / Battaramulla Branch / AC# 106114025425 / AC # 006110011383'),
('vat_rate', '18'),
('company_code', 'CITL'),
('next_sequence', ''),
('next_quotation_sequence', '1'),
('sequence_year', ''),
('sequence_month', ''),
('br_text', 'BR - PV 106116')
ON DUPLICATE KEY UPDATE setting_key = VALUES(setting_key);

-- Notes:
-- 1. next_sequence is deliberately blank. Enter the approved next number
--    in application settings before issuing the first invoice.
-- 2. Invoice numbering is intended to be YYMMM_CITL_#####.
-- 3. Invoice items are restricted from cascading deletion so issued invoice
--    details cannot be accidentally removed by deleting a parent record.
