# Multi-Table Data Quality, Reconciliation & Financial Recovery Triage (Olist Audit)

An **Internal Audit & Financial Reconciliation** pipeline built across **8 relational CSVs** from the [Olist Brazilian E-Commerce dataset](https://github.com/olist/work-at-olist-data/tree/master/datasets) (`99,441` orders, CC BY-NC-SA 4.0, **BRL R$**).

Beyond flagging flat data-quality exceptions, the pipeline quantifies **deduplicated BRL & EUR revenue at risk** and routes every anomaly into one of three actionable **Recovery Triage Buckets** (**`Finance Review`**, **`Auto-Reconcile`**, or **`Engineering Bug`**) across a 6-tab formatted Excel audit workbook, SQLite audit warehouse, JSON/Markdown reports, and an interactive Data Quality Command Center.

---

## Executive Audit & Recovery Triage Summary

- **Orders Audited:** **99,441** *(zero dropped rows)*
- **Exact Financial Match (`R$0.00`):** **98,026 orders (98.58%)**
- **Total Expected (`Items + Freight`):** `R$15,848,243.14` | **Total Paid:** `R$16,008,872.12` | **Net Difference:** **`R$160,628.98`**
- **Control Outcomes (14 Controls):** **5 PASS (35.7%)** · **4 WARN (28.6%)** · **5 FAIL (35.7%)**
- **Overall Delivered SLA Late Rate:** **8.11%** *(worst large state: `AL` at 23.9%; `RJ` volume leader at 1,664 late orders)*

### Financial Impact & Actionable Recovery Triage
*Native ledger is BRL (`R$`); EUR equivalents shown at the 2017–2018 ECB midpoint (`1 EUR = 4.00 BRL`). Direct cash/ledger exposure removes the 161-order (`R$37,337.87`) overlap between `Payment Without Items` and `C09` to prevent double-counting.*

| Recovery Bucket | Exposure Basis | Records | BRL at Risk | EUR Equivalent | Primary Remediation |
|---|---|---:|---:|---:|---|
| **Finance Review** | Direct Cash / Ledger Exposure | 1,466 | **R$276,388.08** | **€69,097.02** | Treasury/PSP refund verification (`Payment Without Items` R$162.6k, incremental `C09` canceled w/ payment R$105.9k, material variances >R$5 R$7.7k, uncollected item order R$143) |
| **Auto-Reconcile** | Direct Cash / Ledger Exposure | 419 | **R$246.53** | **€61.63** | Automated GL clearing for rounding (`<=R$0.05`) & minor variances (`R$0.05–R$5.00`) plus zero-value voucher offsets (`C12`) |
| **Engineering Bug** | Operational GMV at Audit-Trail Risk | 2,827 | **R$210,866.53** | **€52,716.63** | Enforce monotonic UTC lifecycle timestamp guards (`C10`: 1,382 events, R$209.5k GMV), mandatory delivery date on `delivered` (`C08`: 8 orders, R$1.4k), and catalog/review PK & category hygiene (`C02`/`C06`/`C07`) |

---

## Charts & Deliverables

| Financial Exposure & Recovery Triage (BRL / EUR) | 14-Control Matrix Summary |
|---|---|
| ![Financial Triage Exposure](reports/figures/05_financial_triage_exposure.png) | ![Control Matrix](reports/figures/02_control_matrix_summary.png) |

| Financial Reconciliation Buckets | Lifecycle Timestamp Anomalies |
|---|---|
| ![Reconciliation Buckets](reports/figures/01_reconciliation_buckets.png) | ![Temporal Anomalies](reports/figures/03_temporal_anomalies.png) |

| Late Delivery SLA by State |
|---|
| ![SLA Late Rate](reports/figures/04_sla_late_rate_by_state.png) |

- **Interactive Data Quality Command Center (with BRL/EUR Toggle & Control Filters):** [dashboard/index.html](dashboard/index.html)
- **Formatted Excel Audit Workbook (6 Tabs incl. `Recovery Triage`):** [reports/audit_reconciliation_workbook.xlsx](reports/audit_reconciliation_workbook.xlsx)
- **Full Audit & Triage Findings Memo:** [reports/audit_findings.md](reports/audit_findings.md)
- **Machine-Readable Metrics & Triage Payload:** [reports/summary_metrics.json](reports/summary_metrics.json)
- **SQL Controls & Reconciliation Views:** [sql/01_schema_postgresql.sql](sql/01_schema_postgresql.sql) · [sql/02_audit_reconciliation_views.sql](sql/02_audit_reconciliation_views.sql)
- **Data Provenance & SHA-256:** [DATA_SOURCE.md](DATA_SOURCE.md)

---

## How to Reproduce

```bash
uv run --python 3.12 --with pandas --with numpy --with matplotlib --with openpyxl python3 scripts/run_audit.py
python3 tests/test_project3.py
```
