-- ============================================================================
-- 02_audit_reconciliation_views.sql
-- Internal-Audit SQL Reconciliation Views (Olist Multi-Table Controls)
-- ============================================================================

-- 1. Order-Level Financial Reconciliation (Items + Freight vs Payments)
CREATE OR REPLACE VIEW olist_audit.v_payment_reconciliation AS
WITH item_totals AS (
    SELECT
        order_id,
        COUNT(*) AS item_count,
        ROUND(SUM(price), 2) AS items_total_brl,
        ROUND(SUM(freight_value), 2) AS freight_total_brl,
        ROUND(SUM(price + freight_value), 2) AS expected_total_brl
    FROM olist_audit.order_items
    GROUP BY order_id
),
pay_totals AS (
    SELECT
        order_id,
        COUNT(*) AS payment_rows,
        ROUND(SUM(payment_value), 2) AS paid_total_brl
    FROM olist_audit.order_payments
    GROUP BY order_id
)
SELECT
    o.order_id,
    o.order_status,
    COALESCE(i.item_count, 0) AS item_count,
    COALESCE(i.expected_total_brl, 0) AS expected_total_brl,
    COALESCE(p.paid_total_brl, 0) AS paid_total_brl,
    ROUND(COALESCE(p.paid_total_brl, 0) - COALESCE(i.expected_total_brl, 0), 2) AS variance_brl,
    CASE
        WHEN i.order_id IS NULL AND p.order_id IS NULL THEN 'No Items & No Payment'
        WHEN i.order_id IS NULL THEN 'Payment Without Items'
        WHEN p.order_id IS NULL THEN 'Items Without Payment'
        WHEN ABS(p.paid_total_brl - i.expected_total_brl) = 0 THEN 'Exact Match'
        WHEN ABS(p.paid_total_brl - i.expected_total_brl) <= 0.05 THEN 'Rounding (<=0.05)'
        WHEN ABS(p.paid_total_brl - i.expected_total_brl) <= 5.00 THEN 'Minor Variance (0.05-5.00)'
        ELSE 'Material Variance (>5.00)'
    END AS reconciliation_bucket
FROM olist_audit.orders o
LEFT JOIN item_totals i ON o.order_id = i.order_id
LEFT JOIN pay_totals p  ON o.order_id = p.order_id;

-- 2. Temporal Anomaly Control (Out-of-Order Timestamps)
CREATE OR REPLACE VIEW olist_audit.v_temporal_anomalies AS
SELECT
    order_id,
    order_status,
    order_purchase_timestamp,
    order_approved_at,
    order_delivered_carrier_date,
    order_delivered_customer_date,
    CASE
        WHEN order_approved_at < order_purchase_timestamp THEN 'Approved Before Purchased'
        WHEN order_delivered_carrier_date < order_approved_at THEN 'Shipped Before Approved'
        WHEN order_delivered_customer_date < order_delivered_carrier_date THEN 'Delivered Before Shipped'
        WHEN order_delivered_customer_date < order_purchase_timestamp THEN 'Delivered Before Purchased'
        ELSE 'OK'
    END AS anomaly_type
FROM olist_audit.orders
WHERE order_approved_at < order_purchase_timestamp
   OR order_delivered_carrier_date < order_approved_at
   OR order_delivered_customer_date < order_delivered_carrier_date
   OR order_delivered_customer_date < order_purchase_timestamp;
