#!/usr/bin/env python3
"""Reproducible synthetic SaaS operations SQL + Python BI pipeline and accessible HTML dashboard.

All data is 100% deterministic and synthetic (zero real client or user PII).
Verifies exact numeric parity between SQLite SQL aggregations and Python/pandas KPIs,
and generates a semantic WCAG-2.1-AA static HTML dashboard.
"""

from __future__ import annotations

import json
import sqlite3
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
ANALYTICS_DIR = ROOT / "analytics"


def build_synthetic_dataset(db_path: Path) -> None:
    ANALYTICS_DIR.mkdir(parents=True, exist_ok=True)
    if db_path.exists():
        db_path.unlink()
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE orders (
            order_id INTEGER PRIMARY KEY,
            month TEXT NOT NULL,
            region TEXT NOT NULL,
            tier TEXT NOT NULL,
            gross_usd REAL NOT NULL,
            refund_usd REAL NOT NULL,
            seats INTEGER NOT NULL
        )
        """
    )
    regions = ["APAC", "EU", "US", "MEA"]
    tiers = [("Starter", 29.0), ("Pro", 79.0), ("Team", 199.0)]
    rows = []
    oid = 1
    for m in range(1, 13):
        month_str = f"2026-{m:02d}"
        for r_idx, reg in enumerate(regions):
            for t_idx, (tier, unit_price) in enumerate(tiers):
                for rep in range(1, 9):
                    seats = 1 + ((m + r_idx + t_idx + rep) % 5)
                    gross = round(unit_price * seats, 2)
                    refund = round(gross * 0.1, 2) if (oid % 19 == 0) else 0.0
                    rows.append((oid, month_str, reg, tier, gross, refund, seats))
                    oid += 1
    cur.executemany("INSERT INTO orders VALUES (?, ?, ?, ?, ?, ?, ?)", rows)
    conn.commit()
    conn.close()


def run_bi_pipeline() -> dict:
    db_path = ANALYTICS_DIR / "synthetic_saas_ops.db"
    build_synthetic_dataset(db_path)

    conn = sqlite3.connect(db_path)
    sql_summary = conn.execute(
        """
        SELECT region,
               COUNT(*) AS order_count,
               ROUND(SUM(gross_usd), 2) AS gross_usd,
               ROUND(SUM(refund_usd), 2) AS refund_usd,
               ROUND(SUM(gross_usd - refund_usd), 2) AS net_usd,
               SUM(seats) AS total_seats
        FROM orders
        GROUP BY region
        ORDER BY region
        """
    ).fetchall()
    df = pd.read_sql_query("SELECT * FROM orders", conn)
    conn.close()

    df["net_usd"] = (df["gross_usd"] - df["refund_usd"]).round(2)
    py_grp = (
        df.groupby("region", as_index=False)
        .agg(
            order_count=("order_id", "count"),
            gross_usd=("gross_usd", "sum"),
            refund_usd=("refund_usd", "sum"),
            net_usd=("net_usd", "sum"),
            total_seats=("seats", "sum"),
        )
        .sort_values("region")
    )

    regions_out = []
    for sql_row, (_, py_row) in zip(sql_summary, py_grp.iterrows()):
        assert sql_row[0] == py_row["region"]
        assert int(sql_row[1]) == int(py_row["order_count"])
        assert abs(float(sql_row[2]) - round(float(py_row["gross_usd"]), 2)) < 1e-6
        assert abs(float(sql_row[3]) - round(float(py_row["refund_usd"]), 2)) < 1e-6
        assert abs(float(sql_row[4]) - round(float(py_row["net_usd"]), 2)) < 1e-6
        assert int(sql_row[5]) == int(py_row["total_seats"])
        regions_out.append({
            "region": sql_row[0],
            "order_count": int(sql_row[1]),
            "gross_usd": float(sql_row[2]),
            "refund_usd": float(sql_row[3]),
            "net_usd": float(sql_row[4]),
            "total_seats": int(sql_row[5]),
        })

    report = {
        "dataset": "synthetic_saas_ops_2026",
        "is_synthetic": True,
        "row_count": int(len(df)),
        "sql_python_parity_ok": True,
        "total_net_usd": round(sum(r["net_usd"] for r in regions_out), 2),
        "total_refund_usd": round(sum(r["refund_usd"] for r in regions_out), 2),
        "refund_rate_pct": round(100.0 * sum(r["refund_usd"] for r in regions_out) / sum(r["gross_usd"] for r in regions_out), 2),
        "by_region": regions_out,
    }
    (ANALYTICS_DIR / "bi_kpi_report.json").write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")

    # Generate WCAG 2.1 AA accessible static BI dashboard HTML
    table_rows = "\n".join(
        f"<tr><th scope='row'>{r['region']}</th><td>{r['order_count']}</td>"
        f"<td>${r['gross_usd']:,.2f}</td><td>${r['refund_usd']:,.2f}</td>"
        f"<td>${r['net_usd']:,.2f}</td><td>{r['total_seats']}</td></tr>"
        for r in regions_out
    )
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Synthetic SaaS Operations BI Dashboard (WCAG 2.1 AA)</title>
<style>
  :root {{ --bg: #0f172a; --surface: #1e293b; --fg: #f8fafc; --muted: #cbd5e1; --accent: #38bdf8; }}
  body {{ background: var(--bg); color: var(--fg); font-family: -apple-system, BlinkMacSystemFont, sans-serif; margin: 0; padding: 24px; line-height: 1.5; }}
  .skip-link {{ position: absolute; left: -9999px; }}
  .skip-link:focus {{ position: static; background: var(--accent); color: #0f172a; padding: 8px 12px; font-weight: 700; }}
  a:focus-visible, button:focus-visible {{ outline: 3px solid var(--accent); outline-offset: 2px; }}
  header, main {{ max-width: 960px; margin: 0 auto 24px auto; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; margin-bottom: 24px; }}
  .card {{ background: var(--surface); border-radius: 8px; padding: 16px; }}
  .label {{ color: var(--muted); font-size: 0.9rem; }}
  .val {{ font-size: 1.5rem; font-weight: 700; }}
  table {{ width: 100%; border-collapse: collapse; background: var(--surface); border-radius: 8px; overflow: hidden; }}
  th, td {{ padding: 10px 12px; text-align: left; border-bottom: 1px solid #334155; }}
  th {{ color: var(--fg); }}
</style>
</head>
<body>
<a class="skip-link" href="#main-content">Skip to main content</a>
<header role="banner">
  <h1>Synthetic SaaS Operations BI Dashboard</h1>
  <p>Deterministic synthetic dataset ({report['row_count']} rows; SQL/Python parity verified; zero real customer PII).</p>
</header>
<main id="main-content" role="main">
  <section aria-label="Key Performance Indicators" class="kpi-grid">
    <div class="card"><div class="label">Total Net Revenue</div><div class="val">${report['total_net_usd']:,.2f}</div></div>
    <div class="card"><div class="label">Total Refunds</div><div class="val">${report['total_refund_usd']:,.2f}</div></div>
    <div class="card"><div class="label">Refund Rate</div><div class="val">{report['refund_rate_pct']}%</div></div>
  </section>
  <section aria-label="Regional Breakdown">
    <h2>Regional Revenue Breakdown</h2>
    <table>
      <caption>Synthetic 2026 SaaS Orders Aggregated by Region</caption>
      <thead>
        <tr>
          <th scope="col">Region</th>
          <th scope="col">Orders</th>
          <th scope="col">Gross USD</th>
          <th scope="col">Refunds USD</th>
          <th scope="col">Net USD</th>
          <th scope="col">Seats</th>
        </tr>
      </thead>
      <tbody>
        {table_rows}
      </tbody>
    </table>
  </section>
</main>
</body>
</html>
"""
    (ANALYTICS_DIR / "bi_dashboard.html").write_text(html, encoding="utf-8")
    return report


if __name__ == "__main__":
    res = run_bi_pipeline()
    print(f"BI_PIPELINE_OK: rows={res['row_count']} net_usd={res['total_net_usd']} parity={res['sql_python_parity_ok']}")
