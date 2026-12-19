# Synthetic Product Case Study — PRD, Roadmap & RICE Prioritization

> **Provenance Notice:** This is a synthetic product management and business analysis artifact demonstrating structured PRD authoring, acceptance criteria, RICE scoring, and trade-off documentation. No real customer interviews or live revenue metrics are claimed (real usability testing with 5 consenting users remains `HUMAN`-gated).

## 1. Problem Statement
Small multi-region teams exporting CSV/Excel financial reports from SaaS dashboards frequently suffer silent reconciliation errors (hardcoded totals overwriting `SUM()` ranges, stale FX rates, duplicate SKUs, and inconsistent refund deductions).

## 2. Target Users & Non-Goals
- **Primary Persona:** Operations / Finance Analyst auditing monthly revenue & expense workbooks.
- **Non-Goals:** Tax filing, CPA certification, regulated investment advice, or ERP replacement.

## 3. Functional Requirements & Checkable Acceptance Criteria
| ID | Requirement | Acceptance Criterion |
| :---: | :--- | :--- |
| FR-1 | Automated Excel formula integrity check | Detects `100%` of seeded hardcoded total overrides, off-by-one `SUM` ranges, and sign-flip errors via `openpyxl` inspection. |
| FR-2 | SQL-to-Python BI KPI reconciliation | Regional `gross_usd`, `refund_usd`, `net_usd`, and `total_seats` match between SQLite and pandas within `1e-6`. |
| FR-3 | WCAG 2.1 AA Accessible BI Reporting | Dashboard passes automated contrast ratio (`>= 4.5:1` body, `>= 3.0:1` large text), skip-link, landmark, and `<th scope="col">` audits. |

## 4. RICE Prioritization Matrix
| Initiative | Reach | Impact | Confidence | Effort (wks) | RICE Score | Release Phase |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| Excel formula & reconciliation verifier (`20` templates) | 100 | 3.0 | 0.9 | 2.0 | **135.0** | Phase 1 (Done) |
| SQL/Python BI parity pipeline + WCAG HTML dashboard | 80 | 2.5 | 0.9 | 2.0 | **90.0** | Phase 1 (Done) |
| 5-user moderated usability study & screen-reader walkthrough | 60 | 2.0 | 0.8 | 2.0 | **48.0** | Phase 2 (`HUMAN`) |
| Consented real-business operational dataset onboarding | 40 | 3.0 | 0.6 | 3.0 | **24.0** | Phase 3 (`HUMAN`) |
