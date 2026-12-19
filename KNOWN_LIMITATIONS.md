# Known Limitations & Scope Boundaries

1. **Synthetic Data Only:** All Excel workbooks and SQLite order rows are deterministically generated synthetic data. Do not cite them as real company revenue or client case studies.
2. **Formula Evaluation Engine:** `openpyxl` writes and validates exact Excel formula strings (`=SUM(...)`, `=SUMIFS(...)`, `=INDEX/MATCH(...)`, DataValidation rules) without requiring Microsoft Excel/LibreOffice runtime recalculation.
3. **No Regulated Financial Advice:** Financial tasks cover basic bookkeeping/budget reconciliation QA only — never CPA, actuarial, investment banking, or advisory claims.
4. **Usability Study Pending Human Execution:** Automated WCAG 2.1 AA checks verify contrast math and HTML semantics; live human usability sessions (`5` consenting users) must be conducted manually.
