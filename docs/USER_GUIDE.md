# StockGuard — End-user guide

## Who should use this?
Shop owners, inventory controllers and purchasing teams using spreadsheet-based inventory records. The goal is to reduce manual consolidation and identify the stock items that deserve attention first. The tool supports decisions; it does not replace a stock count, supplier confirmation or purchasing approval.

## First use
1. Extract all files. Open the project folder in Terminal/PowerShell.
2. Run `python -m pip install -r requirements.txt`, then `python stockguard.py` (or use python3).
3. Open the localhost address printed. Select Demo Data to try a safe example.
4. Select Help & Guide → End-user → Setup & import, download four templates, and replace their synthetic rows with your own data.
5. Prepare all four .xlsx files, choose Upload Excel, and select each file in the correct slot. The active sheet is imported. Use a consistent SKU and unit. The review date is the supplied stock snapshot_date, or the latest sales date if omitted. Verify that stock counts correspond to it.

## Workbook columns (keep the headers)
| File | Required headers | Meaning |
|---|---|---|
| stock.xlsx | sku, item, on_hand, unit | One row per SKU; nonnegative whole units on hand |
| sales.xlsx | sku, date, units_sold, available | One row per SKU/day; Yes for available, No for unavailable |
| suppliers.xlsx | sku, supplier, lead_days, pack_size | One supplier per SKU; lead time 0–365 days; positive whole pack size |
| orders.xlsx | order_id, sku, quantity, arrival_date | Open inbound line per PO/SKU; units in same stock unit |

Use ISO dates (YYYY-MM-DD) or Excel date cells. Stock may also contain category and description. Other sheets may specify unit to validate consistency. Keep header-only orders workbook if no open orders. Never enter a received or cancelled PO as open. Each upload is limited to 8 MB per file. Fix data issue messages before using recommendations. Zero sales on an available day counts as zero; unavailable or missing days are excluded from the seven-day mean.

## Daily workflow
- P0 **Urgent (red):** action today (not necessarily purchasing). If an open PO arrives too late, contact the supplier about an earlier date before considering backup purchase. If normal delivery cannot cover the gap, arrange stock transfer manually.
- P1 **Act soon (amber):** low stock or deadline within two days. Review the date; do not treat as immediate purchase unless risk changes.
- P2 **Plan ahead (blue):** future deadline within seven days, or demand needs setup. Schedule the action.
- P3 **Monitoring (green):** no near-term purchase recommendation; check missing demand and revisit coverage.
- Priority ranks precede due dates in the queue. Percent thresholds compare on-hand stock to reference stock, not capacity utilisation. Defaults: critical ≤5%, low ≤10%, target 14 selling days after receipt, one reserve day. Adjust Reorder rules and per-item reference stock as appropriate.
- Click the calendar dates to inspect required actions, expected PO arrivals and forecast shortages. Proposed arrivals are not confirmed until you save a supplier-confirmed date.
- Check the purchase quantity (rounded up to a whole supplier pack). Approve a draft only after reviewing the product, dates and quantities. The draft stays visible in the priority list because a draft does not change physical stock or supplier delivery.
- Open Orders shows inbound supplier purchase orders from the selected data source. Open Order list to download the Word draft, review it and send it yourself if authorised. Use Reports to export the Excel risk report.
- On subsequent days, upload current reconciled source files or update the workspace when appropriate.

## Example
The 12-product synthetic catalogue covers six categories. Blue Pen already has PO-1042; delivery is later than stock coverage, so P0 asks to expedite rather than blindly placing another order. Packing Tape is P1, A5 Notebook P2 and White Eraser P3 under the default settings. Moving the demo review date or changing input data can alter the ranking. Imported snapshots keep their original date. The bundled spreadsheets are a dated snapshot; the running app generates fresh samples.

## Troubleshooting
- Module not found: install requirements with the same Python interpreter used to run the app.
- Browser did not open: use the printed local URL.
- Import fails: run the Python server instead of opening only HTML. Check headers, duplicate SKUs, dates, supplier terms, consistent units and file sizes.
- Forecast missing: check valid recent, available sales records and supplier terms.
- Browser data missing: check that the same browser profile and local URL are used. Export reports and retain your source files; local browser storage is not a backup.

## Scope
Single inventory planning workspace, one supplier per SKU, average recent daily demand and fixed supplier terms. No automatic ordering, real store APIs, shared database or automatic supplier confirmation. Demo Data contains fictional sales history and supplier purchase orders; no store transactions are simulated. The developer guide is available to anyone maintaining the code.

## Learn inside the website

Open **Help & Guide** at the top right. Choose **End-user / inventory operator**. Quick Start gives the three-minute overview; the illustrated tutorial explains all main functions. Dashboard and Recommendations explain the thresholds, coverage, risk and pack rounding in plain English.

### Try your first replenishment in 60 seconds

This guided training exercise is separate from the real workspace. No inventory, purchase orders, approvals or policies are modified.

1. Select the red P0 Practice Coffee Mug instead of the covered notebook.
2. Read the first projected shortage and order deadline. There are 20 mugs on hand and expected demand is 5 per day.
3. Adjust the whole-pack quantity; the training supplier uses packs of 6.
4. Approve the training decision after checking the quantity and date.
5. Download the Word training draft. It is marked **TRAINING ONLY — DO NOT SEND**.

Then click **Go to live Priorities** to apply the process yourself. In the real app, check for an existing late PO first; contact the supplier instead of automatically purchasing more.

### Test your own four-workbook import

Under **Help & Guide → Setup & import → Import Your Data**, download the four standard templates or the four separate `icon_test_*.xlsx` files for a different fictional six-SKU catalogue. Both static HTML and the Python app can download these files. The six-SKU test has sales through 29 Dec 2026. Open the local Python app, upload the four test files together, and check Inventory. The imported product names, descriptions and categories drive rule-based product icons; unknown products use a generic package. The files are also in `samples/icon_test/`.

**Important:** the HTML-only demo cannot read uploaded Excel files. Keep `stockguard.py` running and access the local URL to import. No internet connection or GitHub account is required after dependencies are installed.


## Snapshot dates and stock references
Stock may include optional full_stock (positive whole number, normal stock reference) and snapshot_date (one identical ISO/Excel date for every stock row). Without full_stock, percentage is unavailable; empty stock and deadline-based risks still trigger. If snapshot_date is omitted the latest sales date is assumed (or today if no sales); verify this assumption. Imported forecasts remain anchored to the data snapshot; browse calendar dates or months and re-import all four files to update data. Historical/unverified snapshots are labelled; verify current stock before sending drafts. The two-file local app only needs python -m pip install openpyxl. Full repository tests require the tests folder.
