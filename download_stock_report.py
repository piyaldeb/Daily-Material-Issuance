#!/usr/bin/env python3
"""
Download the daily "Stock Opening / Closing" report (RM stock register) from Odoo
for two companies and push the rows into a Google Sheet:

  - Company 1  -> "Zipper" sheet/tab   (TAP zipper company)
  - Company 3  -> "MT" sheet/tab       (Metal Trims)

The Odoo flow was reverse-engineered from "Daily Meterial Req.har":

  1. POST /web/session/authenticate                  -> session cookie
  2. call_kw stock.forecast.report.web_save           -> create a report record
  3. call_button print_date_wise_stock_register       -> resolves to stock.opening.closing
  4. POST /web/export/xlsx                             -> XLSX binary of the report

The XLSX is parsed and written to Google Sheets. Credentials come from env vars
(see the GitHub Actions workflow .github/workflows/stock_report.yml).
"""

import io
import json
import os
from datetime import date, datetime

import requests

import openpyxl  # read the exported xlsx


# --------------------------------------------------------------------------- #
# Configuration (all secrets come from environment variables)
# --------------------------------------------------------------------------- #
SPREADSHEET_ID = os.environ.get(
    "SPREADSHEET_ID", "1zMbaBXNYjDR0nbROHA5YeKkFCMTjrfKFSuhoov-2ptU"
)

# company_id -> target worksheet tab name
COMPANY_TO_SHEET = {
    1: "Zipper",  # TAP zipper company
    3: "MT",      # Metal Trims
}

# Field list captured from the HAR export request (order matters -> column order).
EXPORT_FIELDS = [
    {"name": "product_category", "label": "Category"},
    {"name": "classification_id", "label": "Classification"},
    {"name": "cloing_qty", "label": "Closing Quantity"},
    {"name": "cloing_value", "label": "Closing Value"},
    {"name": "lot_id", "label": "Invoice"},
    {"name": "issue_qty", "label": "Issue Quantity"},
    {"name": "issue_value", "label": "Issue Value"},
    {"name": "product_id", "label": "Item"},
    {"name": "pr_code", "label": "Item Code"},
    {"name": "landed_cost", "label": "Landed Cost"},
    {"name": "opening_qty", "label": "Opening Quantity"},
    {"name": "opening_value", "label": "Opening Value"},
    {"name": "po_type", "label": "Po Type"},
    {"name": "lot_price", "label": "Price"},
    {"name": "parent_category", "label": "Product"},
    {"name": "pur_price", "label": "Pur Price"},
    {"name": "receive_date", "label": "Receive Date"},
    {"name": "receive_qty", "label": "Receive Quantity"},
    {"name": "receive_value", "label": "Receive Value"},
    {"name": "rejected", "label": "Rejected"},
    {"name": "shipment_mode", "label": "Shipment Mode"},
    {"name": "product_uom", "label": "Unit"},
    {"name": "partner_id", "label": "Vendor"},
    {"name": "po_number", "label": "PO"},
    {"name": "product_type", "label": "Product Type"},
    {"name": "item_category", "label": "Item Type"},
]

EXPORT_DOMAIN = [["product_id.categ_id.complete_name", "ilike", "All / RM"]]


class OdooClient:
    """Minimal Odoo web-client wrapper using the same JSON-RPC + export endpoints
    the browser uses (as seen in the HAR)."""

    def __init__(self, url, db, username, password):
        self.url = url
        self.db = db
        self.username = username
        self.password = password
        self.session = requests.Session()
        self.uid = None
        self.context = {"lang": "en_US", "tz": "Asia/Dhaka"}

    def login(self):
        resp = self.session.post(
            f"{self.url}/web/session/authenticate",
            json={
                "jsonrpc": "2.0",
                "method": "call",
                "params": {
                    "db": self.db,
                    "login": self.username,
                    "password": self.password,
                },
            },
            timeout=60,
        )
        resp.raise_for_status()
        result = resp.json().get("result") or {}
        self.uid = result.get("uid")
        if not self.uid:
            raise RuntimeError(f"Odoo login failed: {resp.json()}")
        # Keep user context (lang/tz) from the session info if present.
        self.context.update(result.get("user_context") or {})
        return self.uid

    def _company_context(self, company_id):
        ctx = dict(self.context)
        ctx["uid"] = self.uid
        ctx["allowed_company_ids"] = [company_id]
        return ctx

    def call_kw(self, model, method, args, kwargs, request_id=1):
        resp = self.session.post(
            f"{self.url}/web/dataset/call_kw/{model}/{method}",
            json={
                "id": request_id,
                "jsonrpc": "2.0",
                "method": "call",
                "params": {
                    "model": model,
                    "method": method,
                    "args": args,
                    "kwargs": kwargs,
                },
            },
            timeout=120,
        )
        resp.raise_for_status()
        payload = resp.json()
        if "error" in payload:
            raise RuntimeError(f"{model}.{method} error: {payload['error']}")
        return payload["result"]

    def call_button(self, model, method, record_ids, company_id, request_id=1):
        resp = self.session.post(
            f"{self.url}/web/dataset/call_button",
            json={
                "id": request_id,
                "jsonrpc": "2.0",
                "method": "call",
                "params": {
                    "model": model,
                    "method": method,
                    "args": [record_ids],
                    "kwargs": {"context": self._company_context(company_id)},
                },
            },
            timeout=120,
        )
        resp.raise_for_status()
        payload = resp.json()
        if "error" in payload:
            raise RuntimeError(f"call_button {method} error: {payload['error']}")
        return payload["result"]

    @property
    def csrf_token(self):
        # Odoo stores the CSRF token in the session_id cookie flow; the export
        # endpoint accepts the token sent in the multipart body. We read it from
        # the web client by hitting /web (it's embedded in odoo.csrf_token).
        resp = self.session.get(f"{self.url}/web", timeout=60)
        resp.raise_for_status()
        marker = "csrf_token: \""
        idx = resp.text.find(marker)
        if idx == -1:
            # Newer Odoo: odoo.csrf_token = "...."
            marker = "csrf_token = \""
            idx = resp.text.find(marker)
        if idx == -1:
            return "dummy-because-api-expects-one"
        start = idx + len(marker)
        end = resp.text.find("\"", start)
        return resp.text[start:end]

    def create_report(self, company_id, from_date, to_date):
        """web_save a stock.forecast.report record (RM stock) and return its id."""
        result = self.call_kw(
            "stock.forecast.report",
            "web_save",
            [
                [],
                {
                    "report_type": "rmstock",
                    "report_for": "rm",
                    "all_iteam_list": [],
                    "from_date": from_date,
                    "to_date": to_date,
                },
            ],
            {
                "context": self._company_context(company_id),
                "specification": {
                    "report_type": {},
                    "report_for": {},
                    "all_iteam_list": {"fields": {"display_name": {}}},
                    "from_date": {},
                    "to_date": {},
                },
            },
            request_id=10,
        )
        return result[0]["id"]

    def generate_report(self, report_id, company_id):
        """Run print_date_wise_stock_register (HAR entry 8). This is what
        actually populates the stock.opening.closing table for the report.
        Returns the action's context (the search_default_* filters the UI applies)."""
        action = self.call_button(
            "stock.forecast.report",
            "print_date_wise_stock_register",
            [report_id],
            company_id,
            request_id=11,
        )
        return action.get("context") or {}

    def export_xlsx(self, report_id, company_id):
        """POST /web/export/xlsx and return the raw .xlsx bytes."""
        ctx = self._company_context(company_id)
        ctx.update(
            {
                "active_model": "stock.forecast.report",
                "active_id": report_id,
                "active_ids": [report_id],
            }
        )
        data = {
            "import_compat": False,
            "context": ctx,
            "domain": EXPORT_DOMAIN,
            "fields": EXPORT_FIELDS,
            "groupby": [],
            "ids": False,
            "model": "stock.opening.closing",
        }
        resp = self.session.post(
            f"{self.url}/web/export/xlsx",
            files={
                "data": (None, json.dumps(data)),
                "token": (None, "dummy-because-api-expects-one"),
                "csrf_token": (None, self.csrf_token),
            },
            timeout=300,
        )
        resp.raise_for_status()
        ctype = resp.headers.get("Content-Type", "")
        if "spreadsheet" not in ctype and "officedocument" not in ctype:
            raise RuntimeError(
                f"Unexpected export response ({ctype}): {resp.content[:300]!r}"
            )
        return resp.content


def _cell_to_json_safe(c):
    """Coerce an openpyxl cell value into something gspread/JSON can serialize."""
    if c is None:
        return ""
    if isinstance(c, datetime):
        # Drop the time part if it's midnight (date-only columns export as datetime).
        if c.hour == c.minute == c.second == c.microsecond == 0:
            return c.date().isoformat()
        return c.isoformat(sep=" ")
    if isinstance(c, date):
        return c.isoformat()
    return c


def xlsx_to_rows(xlsx_bytes):
    """Parse the exported .xlsx into a list of rows (list of cell values)."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(values_only=True):
        rows.append([_cell_to_json_safe(c) for c in row])
    wb.close()
    return rows


def write_to_sheet(gc, sheet_tab, rows):
    """Replace the contents of `sheet_tab` with `rows`."""
    import gspread

    sh = gc.open_by_key(SPREADSHEET_ID)
    try:
        ws = sh.worksheet(sheet_tab)
    except gspread.WorksheetNotFound:
        ncols = max((len(r) for r in rows), default=26)
        ws = sh.add_worksheet(title=sheet_tab, rows=max(len(rows) + 10, 100), cols=max(ncols, 26))
    ws.clear()
    if rows:
        ws.update(values=rows, range_name="A1")
    print(f"  -> wrote {len(rows)} rows to '{sheet_tab}'")


def main():
    today = date.today()
    from_date = today.replace(day=1).isoformat()  # current month start
    to_date = today.isoformat()
    print(f"Report period: {from_date} .. {to_date}")

    # Google Sheets auth
    import gspread
    from google.oauth2.service_account import Credentials

    creds_info = json.loads(os.environ["GOOGLE_SHEET_CRED_JSON"])
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    gc = gspread.authorize(Credentials.from_service_account_info(creds_info, scopes=scopes))

    # Odoo auth
    odoo = OdooClient(
        os.environ["ODOO_URL"].rstrip("/"),
        os.environ["ODOO_DB"],
        os.environ["ODOO_USERNAME"],
        os.environ["ODOO_PASSWORD"],
    )
    uid = odoo.login()
    print(f"Logged into Odoo as uid={uid}")

    for company_id, sheet_tab in COMPANY_TO_SHEET.items():
        print(f"\n=== Company {company_id} -> '{sheet_tab}' sheet ===")
        report_id = odoo.create_report(company_id, from_date, to_date)
        print(f"  created stock.forecast.report id={report_id}")
        odoo.generate_report(report_id, company_id)
        print(f"  generated stock register (populated rows)")
        xlsx_bytes = odoo.export_xlsx(report_id, company_id)
        print(f"  downloaded xlsx ({len(xlsx_bytes)} bytes)")
        rows = xlsx_to_rows(xlsx_bytes)
        print(f"  parsed {len(rows)} rows (incl. header)")
        write_to_sheet(gc, sheet_tab, rows)

    print("\nDone.")


if __name__ == "__main__":
    main()
