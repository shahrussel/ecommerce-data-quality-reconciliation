-- ============================================================================
-- 01_schema_postgresql.sql
-- Olist E-Commerce Multi-Table Audit & Reconciliation Schema (PostgreSQL 14+)
-- Currency: BRL (R$) — preserved strictly from original Olist dataset
-- ============================================================================

CREATE SCHEMA IF NOT EXISTS olist_audit;

CREATE TABLE IF NOT EXISTS olist_audit.orders (
    order_id                      VARCHAR(40) PRIMARY KEY,
    customer_id                   VARCHAR(40) NOT NULL,
    order_status                  VARCHAR(25) NOT NULL,
    order_purchase_timestamp      TIMESTAMP,
    order_approved_at             TIMESTAMP,
    order_delivered_carrier_date  TIMESTAMP,
    order_delivered_customer_date TIMESTAMP,
    order_estimated_delivery_date TIMESTAMP
);

CREATE TABLE IF NOT EXISTS olist_audit.order_items (
    order_id            VARCHAR(40) NOT NULL,
    order_item_id       INTEGER NOT NULL,
    product_id          VARCHAR(40) NOT NULL,
    seller_id           VARCHAR(40) NOT NULL,
    shipping_limit_date TIMESTAMP,
    price               NUMERIC(12,2) NOT NULL,
    freight_value       NUMERIC(12,2) NOT NULL,
    PRIMARY KEY (order_id, order_item_id)
);

CREATE TABLE IF NOT EXISTS olist_audit.order_payments (
    order_id             VARCHAR(40) NOT NULL,
    payment_sequential   INTEGER NOT NULL,
    payment_type         VARCHAR(30) NOT NULL,
    payment_installments INTEGER NOT NULL,
    payment_value        NUMERIC(12,2) NOT NULL
);

CREATE TABLE IF NOT EXISTS olist_audit.customers (
    customer_id              VARCHAR(40) PRIMARY KEY,
    customer_unique_id       VARCHAR(40) NOT NULL,
    customer_zip_code_prefix VARCHAR(10),
    customer_city            VARCHAR(80),
    customer_state           CHAR(2)
);

CREATE TABLE IF NOT EXISTS olist_audit.products (
    product_id                 VARCHAR(40) PRIMARY KEY,
    product_category_name      VARCHAR(80),
    product_category_english   VARCHAR(80),
    product_name_length        INTEGER,   -- renamed from raw typo 'product_name_lenght'
    product_description_length INTEGER,   -- renamed from raw typo 'product_description_lenght'
    product_photos_qty         INTEGER,
    product_weight_g           NUMERIC(10,2)
);

CREATE TABLE IF NOT EXISTS olist_audit.sellers (
    seller_id              VARCHAR(40) PRIMARY KEY,
    seller_zip_code_prefix VARCHAR(10),
    seller_city            VARCHAR(80),
    seller_state           CHAR(2)
);
