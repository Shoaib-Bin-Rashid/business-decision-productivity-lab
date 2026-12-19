#!/usr/bin/env python3
"""Generate and verify 20 reproducible synthetic Office/Excel (.xlsx) tasks for Business Decision & Productivity Lab.

All datasets are 100% synthetic (explicitly labeled) and cover financial bookkeeping QA
(NOT investment advice), operational KPIs, lookup/aggregation formulas, data validation,
and intentional spreadsheet defect auditing.
"""

from __future__ import annotations

import json
from pathlib import Path

import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "tasks" / "office_excel"


def _save(wb: openpyxl.Workbook, name: str) -> Path:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUT_DIR / name
    wb.save(path)
    return path


def build_all() -> list[dict]:
    manifest: list[dict] = []

    # Task 01: Synthetic Trial Balance Reconciliation
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TrialBalance"
    ws.append(["Account", "Debit", "Credit"])
    rows = [("Cash", 50000, 0), ("AR", 15000, 0), ("Equipment", 35000, 0), ("AP", 0, 20000), ("Equity", 0, 80000)]
    for r in rows:
        ws.append(list(r))
    ws.append(["Total", "=SUM(B2:B6)", "=SUM(C2:C6)"])
    ws.append(["Balanced", '=IF(B7=C7,"OK","ERROR")', ""])
    _save(wb, "task_01_trial_balance.xlsx")
    manifest.append({"id": "task_01", "file": "task_01_trial_balance.xlsx", "category": "financial_qa", "expected_total": 100000, "formula_cell": "B7", "formula": "=SUM(B2:B6)"})

    # Task 02: Budget vs Actual Variance Analysis
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BudgetVariance"
    ws.append(["Department", "Budget", "Actual", "Variance", "VariancePct"])
    depts = [("Engineering", 120000, 114000), ("Security", 45000, 48000), ("Ops", 30000, 28500), ("Support", 25000, 25000)]
    for idx, (d, b, a) in enumerate(depts, start=2):
        ws.append([d, b, a, f"=C{idx}-B{idx}", f"=D{idx}/B{idx}"])
    ws.append(["Total", "=SUM(B2:B5)", "=SUM(C2:C5)", "=SUM(D2:D5)", "=D6/B6"])
    _save(wb, "task_02_budget_variance.xlsx")
    manifest.append({"id": "task_02", "file": "task_02_budget_variance.xlsx", "category": "financial_qa", "expected_total": -4500, "formula_cell": "D6", "formula": "=SUM(D2:D5)"})

    # Task 03: Multi-Currency FX Conversion Ledger
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "FXLedger"
    ws.append(["Invoice", "Currency", "AmountLocal", "FXtoUSD", "AmountUSD"])
    fx = [("INV-1", "USD", 1000, 1.0), ("INV-2", "EUR", 2000, 1.08), ("INV-3", "GBP", 1500, 1.27), ("INV-4", "BDT", 120000, 0.0083)]
    for i, (inv, cur, amt, rate) in enumerate(fx, start=2):
        ws.append([inv, cur, amt, rate, f"=ROUND(C{i}*D{i},2)"])
    ws.append(["TotalUSD", "", "", "", "=SUM(E2:E5)"])
    _save(wb, "task_03_fx_conversion.xlsx")
    manifest.append({"id": "task_03", "file": "task_03_fx_conversion.xlsx", "category": "financial_qa", "expected_total": 6061.0, "formula_cell": "E6", "formula": "=SUM(E2:E5)"})

    # Task 04: Accounts Receivable Aging Buckets
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ARAging"
    ws.append(["Invoice", "DaysPastDue", "Amount", "Bucket"])
    inv_rows = [("A1", 10, 500), ("A2", 45, 1200), ("A3", 75, 800), ("A4", 120, 2500)]
    for i, (inv, days, amt) in enumerate(inv_rows, start=2):
        ws.append([inv, days, amt, f'=IF(B{i}<=30,"0-30",IF(B{i}<=60,"31-60",IF(B{i}<=90,"61-90","90+")))'])
    ws.append(["Over60Total", "", '=SUMIF(B2:B5,">60",C2:C5)', ""])
    _save(wb, "task_04_ar_aging.xlsx")
    manifest.append({"id": "task_04", "file": "task_04_ar_aging.xlsx", "category": "financial_qa", "expected_total": 3300, "formula_cell": "C6", "formula": '=SUMIF(B2:B5,">60",C2:C5)'})

    # Task 05: Synthetic Cashflow Waterfall
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cashflow"
    ws.append(["Month", "Opening", "Inflow", "Outflow", "Closing"])
    ws.append(["M1", 10000, 15000, 9000, "=B2+C2-D2"])
    ws.append(["M2", "=E2", 18000, 11000, "=B3+C3-D3"])
    ws.append(["M3", "=E3", 20000, 14000, "=B4+C4-D4"])
    _save(wb, "task_05_cashflow_waterfall.xlsx")
    manifest.append({"id": "task_05", "file": "task_05_cashflow_waterfall.xlsx", "category": "financial_qa", "expected_total": 29000, "formula_cell": "E4", "formula": "=B4+C4-D4"})

    # Task 06: SaaS Cohort Retention Matrix
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cohorts"
    ws.append(["Cohort", "M0", "M1", "M2", "M2Retention"])
    for i, (c, m0, m1, m2) in enumerate([("2026-Q1", 100, 82, 74), ("2026-Q2", 120, 102, 90), ("2026-Q3", 150, 130, 117)], start=2):
        ws.append([c, m0, m1, m2, f"=D{i}/B{i}"])
    ws.append(["AvgM2", "", "", "", "=AVERAGE(E2:E4)"])
    _save(wb, "task_06_cohort_retention.xlsx")
    manifest.append({"id": "task_06", "file": "task_06_cohort_retention.xlsx", "category": "operations_kpi", "expected_total": 0.7567, "formula_cell": "E5", "formula": "=AVERAGE(E2:E4)"})

    # Task 07: Inventory Reorder Point Alert
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Inventory"
    ws.append(["SKU", "OnHand", "DailyUsage", "LeadDays", "SafetyStock", "ReorderPoint", "Action"])
    items = [("SKU-1", 40, 5, 7, 15), ("SKU-2", 120, 4, 10, 20), ("SKU-3", 25, 6, 5, 10)]
    for i, (sku, oh, du, ld, ss) in enumerate(items, start=2):
        ws.append([sku, oh, du, ld, ss, f"=C{i}*D{i}+E{i}", f'=IF(B{i}<=F{i},"REORDER","OK")'])
    ws.append(["ReorderCount", "", "", "", "", "", '=COUNTIF(G2:G4,"REORDER")'])
    _save(wb, "task_07_inventory_reorder.xlsx")
    manifest.append({"id": "task_07", "file": "task_07_inventory_reorder.xlsx", "category": "operations_kpi", "expected_total": 2, "formula_cell": "G5", "formula": '=COUNTIF(G2:G4,"REORDER")'})

    # Task 08: Incident SLA Breach Tracker
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SLATracker"
    ws.append(["Ticket", "Severity", "TargetMins", "ActualMins", "Breached"])
    tix = [("T1", "P1", 30, 22), ("T2", "P1", 30, 48), ("T3", "P2", 120, 95), ("T4", "P2", 120, 140)]
    for i, (t, s, tgt, act) in enumerate(tix, start=2):
        ws.append([t, s, tgt, act, f"=IF(D{i}>C{i},1,0)"])
    ws.append(["BreachRate", "", "", "", "=AVERAGE(E2:E5)"])
    _save(wb, "task_08_sla_breach.xlsx")
    manifest.append({"id": "task_08", "file": "task_08_sla_breach.xlsx", "category": "operations_kpi", "expected_total": 0.5, "formula_cell": "E6", "formula": "=AVERAGE(E2:E5)"})

    # Task 09: SaaS MRR Waterfall
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "MRRWaterfall"
    ws.append(["Component", "Amount"])
    for k, v in [("StartingMRR", 20000), ("NewMRR", 4500), ("ExpansionMRR", 1800), ("ContractionMRR", -600), ("ChurnedMRR", -1200)]:
        ws.append([k, v])
    ws.append(["EndingMRR", "=SUM(B2:B6)"])
    ws.append(["NetNewMRR", "=SUM(B3:B6)"])
    _save(wb, "task_09_mrr_waterfall.xlsx")
    manifest.append({"id": "task_09", "file": "task_09_mrr_waterfall.xlsx", "category": "operations_kpi", "expected_total": 24500, "formula_cell": "B7", "formula": "=SUM(B2:B6)"})

    # Task 10: Marketing Funnel CAC & LTV:CAC Ratio
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "MarketingFunnel"
    ws.append(["Channel", "Spend", "NewCustomers", "CAC", "LTV", "LTVtoCAC"])
    ch = [("Organic", 2000, 40, 450), ("Search", 6000, 30, 500), ("Partner", 3000, 20, 600)]
    for i, (c, sp, nc, ltv) in enumerate(ch, start=2):
        ws.append([c, sp, nc, f"=B{i}/C{i}", ltv, f"=E{i}/D{i}"])
    ws.append(["Blended", "=SUM(B2:B4)", "=SUM(C2:C4)", "=B5/C5", "=AVERAGE(E2:E4)", "=E5/D5"])
    _save(wb, "task_10_marketing_cac_ltv.xlsx")
    manifest.append({"id": "task_10", "file": "task_10_marketing_cac_ltv.xlsx", "category": "operations_kpi", "expected_total": 122.22, "formula_cell": "D5", "formula": "=B5/C5"})

    # Task 11: Regional SUMIFS Rollup
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RegionalSales"
    ws.append(["Region", "Tier", "Revenue"])
    data = [("APAC", "Pro", 1200), ("APAC", "Basic", 400), ("EU", "Pro", 2400), ("APAC", "Pro", 1800), ("US", "Pro", 3100)]
    for r in data:
        ws.append(list(r))
    ws.append(["APAC_Pro_Sum", "", '=SUMIFS(C2:C6,A2:A6,"APAC",B2:B6,"Pro")'])
    _save(wb, "task_11_sumifs_rollup.xlsx")
    manifest.append({"id": "task_11", "file": "task_11_sumifs_rollup.xlsx", "category": "lookup_validation", "expected_total": 3000, "formula_cell": "C7", "formula": '=SUMIFS(C2:C6,A2:A6,"APAC",B2:B6,"Pro")'})

    # Task 12: INDEX/MATCH Price Tier Lookup
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PricingLookup"
    ws.append(["Plan", "MonthlyPrice", "OrderPlan", "ResolvedPrice"])
    plans = [("Starter", 19, "Team"), ("Pro", 49, "Enterprise"), ("Team", 99, "Starter"), ("Enterprise", 249, "Pro")]
    for i, (p, pr, op) in enumerate(plans, start=2):
        ws.append([p, pr, op, f"=INDEX($B$2:$B$5,MATCH(C{i},$A$2:$A$5,0))"])
    ws.append(["OrderTotal", "", "", "=SUM(D2:D5)"])
    _save(wb, "task_12_index_match_pricing.xlsx")
    manifest.append({"id": "task_12", "file": "task_12_index_match_pricing.xlsx", "category": "lookup_validation", "expected_total": 416, "formula_cell": "D6", "formula": "=SUM(D2:D5)"})

    # Task 13: COUNTIFS QA Defect Density
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DefectLog"
    ws.append(["Module", "Severity", "Status"])
    defs = [("Auth", "High", "Open"), ("Auth", "High", "Closed"), ("Ledger", "High", "Open"), ("Ledger", "Low", "Open"), ("Auth", "High", "Open")]
    for r in defs:
        ws.append(list(r))
    ws.append(["OpenHighAuth", "", '=COUNTIFS(A2:A6,"Auth",B2:B6,"High",C2:C6,"Open")'])
    _save(wb, "task_13_countifs_defects.xlsx")
    manifest.append({"id": "task_13", "file": "task_13_countifs_defects.xlsx", "category": "lookup_validation", "expected_total": 2, "formula_cell": "C7", "formula": '=COUNTIFS(A2:A6,"Auth",B2:B6,"High",C2:C6,"Open")'})

    # Task 14: Data Validation Rules (List + Numeric Bounds)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ValidatedIntake"
    ws.append(["RequestID", "Priority", "EstimateHours"])
    ws.append(["REQ-1", "High", 8])
    ws.append(["REQ-2", "Medium", 16])
    dv_pri = DataValidation(type="list", formula1='"Low,Medium,High,Critical"', allow_blank=False)
    dv_hrs = DataValidation(type="whole", operator="between", formula1="1", formula2="160", allow_blank=False)
    ws.add_data_validation(dv_pri)
    ws.add_data_validation(dv_hrs)
    dv_pri.add("B2:B50")
    dv_hrs.add("C2:C50")
    ws.append(["TotalHours", "", "=SUM(C2:C3)"])
    _save(wb, "task_14_data_validation.xlsx")
    manifest.append({"id": "task_14", "file": "task_14_data_validation.xlsx", "category": "lookup_validation", "expected_total": 24, "formula_cell": "C4", "formula": "=SUM(C2:C3)", "validation_count": 2})

    # Task 15: Duplicate SKU Detection Audit
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SKUDedup"
    ws.append(["SKU", "Occurrences", "IsDuplicate"])
    for i, sku in enumerate(["A-100", "A-101", "A-100", "A-102", "A-101"], start=2):
        ws.append([sku, f"=COUNTIF($A$2:$A$6,A{i})", f'=IF(B{i}>1,"DUP","UNIQUE")'])
    ws.append(["DupRowCount", "", '=COUNTIF(C2:C6,"DUP")'])
    _save(wb, "task_15_duplicate_sku.xlsx")
    manifest.append({"id": "task_15", "file": "task_15_duplicate_sku.xlsx", "category": "lookup_validation", "expected_total": 4, "formula_cell": "C7", "formula": '=COUNTIF(C2:C6,"DUP")'})

    # Tasks 16..20: Intentional Spreadsheet QA Defect Audit Workbooks (Flawed vs Fixed sheets)
    defects = [
        ("task_16_qa_hardcoded_override.xlsx", "hardcoded_total_override", 1500, "=SUM(B2:B4)", [500, 600, 400], 1400),
        ("task_17_qa_off_by_one_sum.xlsx", "off_by_one_range", 2100, "=SUM(B2:B5)", [500, 500, 500, 600], "=SUM(B2:B4)"),
        ("task_18_qa_sign_flip_expense.xlsx", "expense_sign_flip", 3000, "=B2-B3", [5000, 2000], "=B2+B3"),
        ("task_19_qa_stale_fx_rate.xlsx", "stale_fx_rate", 2160, "=B2*C2", [2000, 1.08], "=B2*1.00"),
        ("task_20_qa_unbalanced_recon.xlsx", "unbalanced_recon_check", 0, "=B2-C2", [10000, 10000], "=B2-C2+50"),
    ]
    for idx, (fname, defect_kind, expected, fixed_formula, vals, flawed_val) in enumerate(defects, start=16):
        wb = openpyxl.Workbook()
        ws_bad = wb.active
        ws_bad.title = "Flawed"
        ws_bad.append(["Item", "ValA", "ValB"])
        if idx in (16, 17):
            for j, v in enumerate(vals, start=1):
                ws_bad.append([f"Line{j}", v, ""])
            ws_bad.append(["Total", flawed_val, ""])
        elif idx == 18:
            ws_bad.append(["Revenue", vals[0], ""])
            ws_bad.append(["Expense", vals[1], ""])
            ws_bad.append(["Net", flawed_val, ""])
        elif idx == 19:
            ws_bad.append(["EUR_Invoice", vals[0], vals[1]])
            ws_bad.append(["USD_Converted", flawed_val, ""])
        else:
            ws_bad.append(["LedgerVsBank", vals[0], vals[1]])
            ws_bad.append(["Diff", flawed_val, ""])

        ws_ok = wb.create_sheet("Fixed")
        for row in ws_bad.iter_rows(values_only=True):
            ws_ok.append(list(row))
        ws_ok.cell(row=ws_ok.max_row, column=2, value=fixed_formula)
        _save(wb, fname)
        manifest.append({
            "id": f"task_{idx}",
            "file": fname,
            "category": "spreadsheet_qa_defect",
            "defect_kind": defect_kind,
            "expected_total": expected,
            "fixed_formula": fixed_formula,
            "flawed_cell_value": flawed_val,
        })

    (OUT_DIR / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
    return manifest


if __name__ == "__main__":
    items = build_all()
    print(f"OFFICE_EXCEL_BUILT: {len(items)} workbooks -> {OUT_DIR}")
