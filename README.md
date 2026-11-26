# Petty Cash 2026 — Render web application

Upload the original seven-sheet workbook and download the professional 14-sheet Excel dashboard. The application reuses the original Colab XML engine and embedded dashboard template, with header detection and opening-balance handling corrected.

## Deploy
1. Create a **private** GitHub repository. Unzip this package and upload all files at the repository root, including dashboard_template.xlsx (it contains historical financial data).
2. In Render, create a Web Service connected to this repository. Select Python, choose a suitable instance plan, and enter:
   - Build: `pip install -r requirements.txt`
   - Start: `streamlit run app.py --server.address 0.0.0.0 --server.port $PORT --server.headless true --server.maxUploadSize 20`
3. Add environment variables `APP_PASSWORD` (your own strong password) and `PYTHON_VERSION` (`3.12.10`). Deploy. Alternatively use the included render.yaml as a Blueprint.
4. Open the Render URL, sign in, upload the original workbook, generate and download. Open in desktop Excel and recalculate.

## Local run
`pip install -r requirements.txt`
Set APP_PASSWORD in your environment, then `streamlit run app.py`.

## Limitations
This is an Excel generator, not a browser-based accounting database. The template has fixed ledgers and a maximum of 100 entries per ledger; unexpected or missing sheets are rejected. Existing classifications are matched by description and debit/credit amounts; unmatched expenses default to Pending/Other. Dates and formula amounts use Excel's saved values; recalculate and save the input before uploading. Date ranges use the first full date when recognized. Review all amounts, opening balances, statuses, categories, cost codes, and totals. The original template's formulas and charts are retained, not independently audited. Uploaded files are processed in memory; the bundled template contains historical transactions, so keep the repository and service restricted. Shared-password access is basic, not enterprise authentication. No live Render deployment has been performed.
