# Competitor Analysis & Architecture Decision Log (Synthetic Case Study)

## 1. Competitive Landscape Snapshot (Spreadsheet & BI QA Workflows)
| Tool / Approach | Strengths | Limitations Addressed by This Lab |
| :--- | :--- | :--- |
| Manual Excel Visual Spot-Check | Zero setup cost | Misses hidden hardcoded totals, off-by-one ranges, and stale FX multipliers |
| Enterprise BI Suites (Power BI / Tableau) | Rich interactive visualizations | Commercial licensing overhead; opaque metric drift unless paired with SQL parity tests |
| Scripted Python + SQL Parity Pipeline (This Lab) | 100% reproducible, version-controlled, CI-testable | Static HTML output; requires human usability study for interactive drill-down UX |

## 2. Decision Log
- **DEC-01 (Synthetic-Only Financial Data):** Use deterministic synthetic bookkeeping and SaaS order data (`1,152` rows) so all tests run offline with zero PII and zero client NDA risk.
- **DEC-02 (Dual SQL + Python Computation):** Compute every regional KPI independently in SQLite and pandas and assert `abs(sql - py) < 1e-6` to prevent silent join fan-out or rounding drift.
- **DEC-03 (WCAG 2.1 AA by Default):** Ship high-contrast dark slate (`#0f172a` / `#1e293b`) with `#f8fafc` foreground (`> 14:1` contrast) and `#cbd5e1` muted labels (`> 9:1` contrast), keyboard `:focus-visible`, and semantic table captions/scopes.
