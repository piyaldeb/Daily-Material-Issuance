#!/usr/bin/env python3
"""
Local dry-run: log into Odoo using .env, download the RM stock report XLSX for
each company, and save it to disk (no Google Sheets needed). For testing only.

Run:  python test_download_local.py
"""

import os
from datetime import date

# --- load .env into os.environ (no extra deps) ---------------------------- #
def load_dotenv(path=".env"):
    if not os.path.exists(path):
        return
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, _, val = line.partition("=")
            os.environ.setdefault(key.strip(), val.strip())


load_dotenv()

from download_stock_report import OdooClient, COMPANY_TO_SHEET, xlsx_to_rows


def main():
    today = date.today()
    from_date = today.replace(day=1).isoformat()
    to_date = today.isoformat()
    print(f"Report period: {from_date} .. {to_date}")

    odoo = OdooClient(
        os.environ["ODOO_URL"].rstrip("/"),
        os.environ["ODOO_DB"],
        os.environ["ODOO_USERNAME"],
        os.environ["ODOO_PASSWORD"],
    )
    uid = odoo.login()
    print(f"Logged into Odoo as uid={uid}")

    for company_id, sheet_tab in COMPANY_TO_SHEET.items():
        print(f"\n=== Company {company_id} -> '{sheet_tab}' ===")
        try:
            report_id = odoo.create_report(company_id, from_date, to_date)
            print(f"  created report id={report_id}")
            odoo.generate_report(report_id, company_id)
            print(f"  generated stock register")
            xlsx_bytes = odoo.export_xlsx(report_id, company_id)
            out = f"stock_report_{sheet_tab}.xlsx"
            with open(out, "wb") as f:
                f.write(xlsx_bytes)
            rows = xlsx_to_rows(xlsx_bytes)
            print(f"  saved {out} ({len(xlsx_bytes)} bytes, {len(rows)} rows incl. header)")
            if rows:
                print(f"  header: {rows[0]}")
                if len(rows) > 1:
                    print(f"  first data row: {rows[1]}")
        except Exception as e:
            print(f"  FAILED: {e}")


if __name__ == "__main__":
    main()
