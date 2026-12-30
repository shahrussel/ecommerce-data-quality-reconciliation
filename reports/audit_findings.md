# Internal Audit, Financial Reconciliation & Recovery Triage — Olist Dataset

- **Orders Audited:** 99,441 (zero dropped rows)
- **Exact Financial Match (`R$0.00`):** **98.58%** of orders
- **Total Expected (Items + Freight):** R$15,848,243.14 | **Total Paid:** R$16,008,872.12 | **Net Difference:** R$160,628.98
- **Deduplicated Direct Cash/Ledger Exposure:** **R$276,634.61 (€69,158.65)** *(Finance Review + Auto-Reconcile; removes 161-order / R$37,337.87 overlap between `Payment Without Items` and `C09`)*
- **Operational GMV at Audit-Trail Risk:** **R$210,866.53 (€52,716.63)** *(Engineering Bug: broken lifecycle timestamps & missing delivery dates)*
- **Overall Delivered SLA Late Rate:** 8.11%
- **FX Reference:** Native ledger is BRL (`R$`); EUR equivalents use the 2017–2018 ECB midpoint (`1 EUR = 4.00 BRL`).

---

## Recovery Triage Rollup

| Recovery Bucket | Exposure Basis | Records | BRL at Risk | EUR Equivalent |
|---|---|---:|---:|---:|
| **Finance Review** | Direct Cash / Ledger Exposure | 1,466 | R$276,388.08 | €69,097.02 |
| **Auto-Reconcile** | Direct Cash / Ledger Exposure | 419 | R$246.53 | €61.63 |
| **Engineering Bug** | Operational GMV at Audit-Trail Risk | 2,827 | R$210,866.53 | €52,716.63 |

## Anomaly-Level Financial Impact & Actionable Triage

| Anomaly Class | Recovery Bucket | Records | BRL at Risk | EUR Equivalent | Owner |
|---|---|---:|---:|---:|---|
| Payment Without Items (603 unavail, 164 cancel, 8 live) | **Finance Review** | 775 | R$162,591.95 | €40,647.99 | Treasury & PSP Ops |
| Canceled Orders w/ Settled Payment (excl. PWI overlap) | **Finance Review** | 461 | R$105,917.73 | €26,479.43 | Revenue Accounting |
| Price / Freight Material Variances (> R$5.00) | **Finance Review** | 229 | R$7,734.94 | €1,933.73 | AR / Commercial Finance |
| Items Without Payment (Uncollected Order) | **Finance Review** | 1 | R$143.46 | €35.87 | Collections / Billing |
| Rounding (<= R$0.05) & Minor Variances (R$0.05–R$5.00) | **Auto-Reconcile** | 410 | R$246.53 | €61.63 | Automated GL Rules |
| Zero-Value Voucher / Offset Payment Rows (C12) | **Auto-Reconcile** | 9 | R$0.00 | €0.00 | Automated GL Rules |
| Broken Lifecycle Timestamps (Shipped < Approved / Deliv < Ship) | **Engineering Bug** | 1,382 | R$209,487.61 | €52,371.90 | Order Platform Eng |
| Delivered Status Missing Delivery Timestamp (C08) | **Engineering Bug** | 8 | R$1,378.92 | €344.73 | Order Platform Eng |
| Catalog & Review Schema Hygiene (C02/C06/C07) | **Engineering Bug** | 1,437 | R$0.00 | €0.00 | Data Engineering |

---

## Control Suite Matrix (14 Automated Controls)

| ID | Dimension | Check | Defects | Status | Audit Note |
|---|---|---|---:|---|---|
| `C01` | Uniqueness | Duplicate order_id in orders | 0 | **PASS** | Unique PK verified |
| `C02` | Uniqueness | Duplicate review_id in order_reviews | 814 | **FAIL** | Review IDs shared across multi-item orders |
| `C03` | Referential | Orphan order_id in order_items | 0 | **PASS** | All items map to valid orders |
| `C04` | Referential | Orphan order_id in order_payments | 0 | **PASS** | All payments map to valid orders |
| `C05` | Referential | Orphan product_id in order_items | 0 | **PASS** | All item SKUs exist in products |
| `C06` | Completeness | Products missing category name | 610 | **FAIL** | Null category reduces BI slicing |
| `C07` | Completeness | Non-null categories missing EN translation | 13 | **WARN** | Translation table gap |
| `C08` | Status Logic | Delivered orders missing delivery date | 8 | **WARN** | Status/timestamp mismatch |
| `C09` | Status Logic | Canceled orders with settled payment > 0 | 622 | **FAIL** | Review refund completeness |
| `C10` | Temporal | Out-of-order lifecycle timestamps | 1,382 | **FAIL** | Shipped before approved / delivered before shipped |
| `C11` | Financial | Material payment vs item+freight variance (>R$5) | 229 | **FAIL** | Investigate promos, split-pay, or uncaptured fees |
| `C12` | Range / Value | Zero or negative payment_value rows | 9 | **WARN** | Voucher offsets / zero-value entries |
| `C13` | Range / Outlier | Freight exceeds item price | 4,119 | **WARN** | Low-ticket shipping economics flag |
| `C14` | Schema Hygiene | Raw column typo renamed (lenght -> length) | 2 | **PASS** | product_name_lenght & description_lenght standardized |

## Output Deliverables
- Exception CSVs: `reports/exceptions/material_payment_variances.csv`, `reports/exceptions/temporal_anomalies.csv`
- 6-Tab Formatted Excel Audit Workbook: `reports/audit_reconciliation_workbook.xlsx`
- Interactive Command Center: `dashboard/index.html`
