# Business Decision & Productivity Lab

A reproducible local verification portfolio covering **Office/Excel spreadsheet QA**, **SQL + Python Business Intelligence parity**, **Product Management artifacts**, and **automated WCAG 2.1 AA accessibility auditing**.

## Scope & Provenance Disclosure
- All spreadsheets (`20` `.xlsx` workbooks) and the SaaS operations SQLite dataset (`1,152` synthetic orders) are **100% synthetic** and deterministic (zero real client PII, zero invented customer revenue, zero regulated financial/investment advice).
- Human usability testing (`5` consenting users) and consented live client operations cases remain **human-only milestones** (see [KNOWN_LIMITATIONS.md](KNOWN_LIMITATIONS.md)).

## Verified Deliverables
1. **20 Reproducible Office/Excel Workbooks (`tasks/office_excel/`):**
   - `task_01`..`task_05`: Synthetic financial bookkeeping QA (trial balance, budget vs actual variance, FX conversion, AR aging, cashflow waterfall).
   - `task_06`..`task_10`: Operations & marketing KPIs (cohort retention, inventory reorder points, SLA breach rate, MRR waterfall, CAC/LTV).
   - `task_11`..`task_15`: Lookup & validation (`SUMIFS`, `INDEX/MATCH`, `COUNTIFS`, Excel DataValidation list/range rules, duplicate SKU detection).
   - `task_16`..`task_20`: Spreadsheet QA defect detection pairs (`Flawed` vs `Fixed` sheets catching hardcoded overrides, off-by-one `SUM`, sign-flip, stale FX, and unbalanced reconciliation).
2. **SQL + Python BI Parity Pipeline (`analytics/run_bi_pipeline.py`):**
   - Independently computes regional KPIs in SQLite and pandas across `1,152` synthetic rows and asserts exact numeric parity (`abs(sql - py) < 1e-6`).
   - Emits a semantic WCAG 2.1 AA static HTML dashboard (`analytics/bi_dashboard.html`).
3. **Product Management & Strategy Case Study (`product/`):**
   - Synthetic PRD, checkable acceptance criteria, RICE prioritization matrix, competitor comparison, and architecture decision log.
4. **Automated WCAG 2.1 AA Contrast & Semantics Audit (`tests/test_business_productivity_lab.py`):**
   - Programmatically checks relative-luminance contrast ratios (`>= 4.5:1`), `lang`, skip-link, ARIA landmarks, `:focus-visible`, and `<th scope="col/row">`.

## Quick Start

```bash
python scripts/build_and_verify_office_tasks.py
python analytics/run_bi_pipeline.py
pytest -v tests/
```
