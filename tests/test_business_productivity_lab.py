"""Automated verification for Office/Excel 20 tasks, SQL/Python BI parity, and WCAG 2.1 AA accessibility."""

from __future__ import annotations

import json
import re
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]


def _hex_to_rel_luminance(hex_color: str) -> float:
    h = hex_color.lstrip("#")
    r, g, b = (int(h[i : i + 2], 16) / 255.0 for i in (0, 2, 4))

    def _lin(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def _contrast_ratio(fg: str, bg: str) -> float:
    l1 = _hex_to_rel_luminance(fg)
    l2 = _hex_to_rel_luminance(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def test_20_office_excel_workbooks_formulas_and_qa_defects() -> None:
    manifest_path = ROOT / "tasks" / "office_excel" / "manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    assert len(manifest) == 20

    qa_defect_count = 0
    for item in manifest:
        xlsx = ROOT / "tasks" / "office_excel" / item["file"]
        assert xlsx.exists(), f"Missing {xlsx}"
        wb = openpyxl.load_workbook(xlsx, data_only=False)

        if item["category"] == "spreadsheet_qa_defect":
            qa_defect_count += 1
            assert set(wb.sheetnames) == {"Flawed", "Fixed"}
            ws_bad = wb["Flawed"]
            ws_ok = wb["Fixed"]
            bad_val = ws_bad.cell(row=ws_bad.max_row, column=2).value
            ok_val = ws_ok.cell(row=ws_ok.max_row, column=2).value
            assert bad_val != ok_val, f"Flawed and Fixed identical in {item['file']}"
            assert isinstance(ok_val, str) and ok_val.startswith("=")
            assert ok_val == item["fixed_formula"]
        else:
            ws = wb.active
            val = ws[item["formula_cell"]].value
            assert val == item["formula"], f"Formula mismatch in {item['file']}: {val}"
            if "validation_count" in item:
                assert len(ws.data_validations.dataValidation) == item["validation_count"]

    assert qa_defect_count == 5


def test_sql_python_bi_kpi_parity() -> None:
    report_path = ROOT / "analytics" / "bi_kpi_report.json"
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["is_synthetic"] is True
    assert report["sql_python_parity_ok"] is True
    assert report["row_count"] == 1152
    assert len(report["by_region"]) == 4
    assert abs(sum(r["net_usd"] for r in report["by_region"]) - report["total_net_usd"]) < 1e-6


def test_wcag_21_aa_accessibility_and_contrast_on_bi_dashboard() -> None:
    html = (ROOT / "analytics" / "bi_dashboard.html").read_text(encoding="utf-8")
    assert '<html lang="en">' in html
    assert 'class="skip-link"' in html
    assert 'role="banner"' in html and 'role="main"' in html
    assert ":focus-visible" in html
    assert "<caption>" in html
    assert html.count('<th scope="col">') == 6
    assert html.count("<th scope='row'>") == 4

    # Verify extracted CSS custom properties meet WCAG 2.1 AA (>= 4.5:1)
    colors = dict(re.findall(r"--([a-z]+):\s*(#[0-9a-fA-F]{6})", html))
    assert _contrast_ratio(colors["fg"], colors["bg"]) >= 4.5
    assert _contrast_ratio(colors["fg"], colors["surface"]) >= 4.5
    assert _contrast_ratio(colors["muted"], colors["surface"]) >= 4.5
    assert _contrast_ratio("#0f172a", colors["accent"]) >= 4.5
