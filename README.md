# Daily-Material-Issuance

Downloads the daily **RM Stock Opening/Closing** report from Odoo for two
companies and writes the rows into a Google Sheet:

- **Company 1 → `Zipper` tab** (TAP zipper company)
- **Company 3 → `MT` tab** (Metal Trims)

## How it works

[`download_stock_report.py`](download_stock_report.py) reproduces the Odoo web
flow captured in `Daily Meterial Req.har`:

1. `/web/session/authenticate` → session cookie
2. `stock.forecast.report.web_save` → create a report record (RM stock, current month)
3. `print_date_wise_stock_register` → **populate** the `stock.opening.closing` table
4. `/web/export/xlsx` → download the XLSX
5. Parse the XLSX and write each company's rows to its Google Sheet tab

## Schedule

[`.github/workflows/stock_report.yml`](.github/workflows/stock_report.yml) runs
daily at **10:00 AM and 11:00 AM Bangladesh time** (04:00 & 05:00 UTC), plus a
manual `workflow_dispatch` trigger.

## Required GitHub repository secrets

| Secret | Description |
|---|---|
| `ODOO_URL` | e.g. `https://taps.odoo.com` |
| `ODOO_DB` | Odoo database name |
| `ODOO_USERNAME` | Odoo login |
| `ODOO_PASSWORD` | Odoo password |
| `GOOGLE_SHEET_CRED_JSON` | Full Google service-account JSON (one line) |

> Share the target Google Sheet (Editor access) with the service account's
> `client_email`, or writes will fail with a 403.

## Local testing

```bash
pip install -r requirements.txt
python test_download_local.py   # uses .env, saves XLSX to disk (no Google needed)
```
