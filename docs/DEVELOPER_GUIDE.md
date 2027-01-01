# StockGuard — Developer / code maintainer guide

## Start and verify
Python 3.9+ with openpyxl, modern Chrome/Safari/Edge.
From repository root:
```sh
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
node tests/test_ui.cjs
python stockguard.py
```
Node.js 18+ is optional and only used for the frontend regression check. The server binds to 127.0.0.1 and prints the port. Do not expose it publicly without redesigning authentication, uploads and storage.

## Architecture and data flow
Four .xlsx workbooks → local HTTP POST /import → parse_four_workbooks()/parse_workbook() → JSON snapshot → updateStockRows()/plan() → rankedRows() → homepage, calendar, reports and drafts. Browser state persists via localStorage. Exports use embedded Office templates and browser-generated ZIP/Office documents; no Windows COM.

| Area | Location | Responsibility |
|---|---|---|
| Schema / validation | stockguard.py: SCHEMA, records(), parse_workbook(), parse_four_workbooks() | Required fields, matching SKU, valid dates, duplicate rows, units, supplier terms, bounds |
| Local HTTP | App.do_GET(), App.do_POST() | Serve HTML and sample files, inject sample JSON, parse imports |
| Demand / forecast | StockGuard.html: plan(), updateStockRows() | Seven-day available-day mean, projected depletion, supplier lead, pack rounding |
| Reorder rules | policy(), plan() | P0 critical/deadline/late PO, P1 low stock/deadline ≤2 days, P2 deadline ≤7 days, P3 monitor |
| UI | rankedRows(), home(), inventory(), reportRows() | Urgency, deadline and risk ordering; labels and colour |
| Calendar | eventIndex(), calendar(), dailyDetails() | Dates, proposed vs confirmed arrivals, shortlist and receipts |
| Approval/exports | detail(), openList(), draftPackage(), reportPackage() | Human-reviewed local drafts, whole-pack counts, Office files |
| Persistence | loadShopState(), saveLedger() | Local demo/upload state; no server-side database |

### Rules to preserve
Forecast demand is a mean of known available sales days, not an ML forecast. Receipts are treated as arriving after the day's sales. Lead time is calendar days. When demand is known, the code derives coverage, reserve-adjusted arrival and order-by date; purchase need uses target selling days and a reserve. Buy quantities are rounded up to pack size. Approvals do not increase inventory or transmit orders. Expediting is a proposed scenario until confirmed. Avoid forcing a future P1/P2 date to today. P0 can mean transfer, supplier contact or data correction, rather than a new order.

### Regression checklist
- Fresh samples: urgent Blue Pen, soon Packing Tape, planned A5 Notebook, monitor White Eraser.
- P0 red / first; P1/P2 labels don't instruct immediate buying; no-demand cases show review.
- Validate 4 workbook headers, duplicates, unknown SKU, missing supplier, unit mismatch and header-only open orders.
- Calendar month/date navigation and PO ETA; only confirmed supplier date changes the actual plan.
- Whole-pack quantities, approve and export, draft does not remove risk or imply sent.
- Verify reports and Word drafts in a real Office-compatible viewer; check Mac and Windows on clean setups.
- Test standalone HTML preview and local server separately. Never publish sensitive examples.

## GitHub collaboration
1. Initialise a repository or use your team's repo. Add code, README, docs, synthetic samples, requirements and tests; exclude private workbooks, exports and logs.
2. Use feature branches (e.g. feature/priority-rules), focused commits, peer review and pull requests.
3. Include reproduction steps, synthetic sample and expected behaviour in issues. Test before merging.
4. Tag a tested release and attach the ZIP for end-users. Link the README and both role guides in release notes.
5. If using GitHub Pages, publish a static HTML demo only. The local Python server cannot run on GitHub Pages. The full application needs the downloaded project folder.
6. The group must choose a license and confirm rights before opening public contributions. This package does not select a license on your behalf.

## Known limitations / next steps
Local-only browser persistence, no authentication or ERP API, fixed sample demand, bounded forecast display, no database, no automatic purchase or delivery confirmation. Future changes may include persistent storage and role permissions, supplier integrations, production security and more demand methods. Validate logic and data provenance before production use.

## Data dictionary

All workbooks are Excel .xlsx files, active sheet only, maximum 8 MB each; total expanded data must not exceed 40 MB. Required cells are nonempty. Numeric quantities are integers and nonnegative unless otherwise stated. Numeric validation caps at 1,000,000,000. Dates are Excel date values or YYYY-MM-DD strings.

| Workbook | Field | Type and constraint |
|---|---|---|
| Stock | sku | unique text; join key |
| Stock | item | nonempty text |
| Stock | on_hand | integer ≥ 0 |
| Stock | unit | nonempty text, consistent across workbooks |
| Stock | category, description | optional text; used by art() |
| Daily Sales | sku, date | valid stock SKU + date, unique pair |
| Daily Sales | units_sold | integer ≥ 0 |
| Daily Sales | available | Yes/No (also accepts true/false or 1/0) |
| Suppliers | sku | exactly one supplier row for each stock SKU |
| Suppliers | supplier | nonempty text |
| Suppliers | lead_days | integer 0–365, calendar days |
| Suppliers | pack_size | integer ≥ 1 |
| Open Orders | order_id, sku | unique PO/SKU pair, SKU exists in stock |
| Open Orders | quantity | integer ≥ 1 |
| Open Orders | arrival_date | date |
| Other sheets | unit | optional; if present must match Stock |

Demo reference stock starts at its sample count. Imported stock requires optional full_stock or a reference entered in Inventory; missing references display as unavailable. Sales history uses the seven days ending on the snapshot date; unavailable days and missing records are excluded, but a valid zero is included. Existing receipts arriving after a shortage do not extend uninterrupted coverage. The projection shows 17 days; the purchase-sizing horizon is based on receipt plus target days, not limited to the chart window.

## Customization exercise: change the default low-stock warning from 10% to 15%

1. Create a feature branch or copy the project into a temporary test folder.
2. In `StockGuard.html`, find `function policy()`. Change the default fallback, not the critical threshold.

```js
// Before
return {warn:p.warn??10,critical:p.critical??5,days:p.days??14,buffer:p.buffer??1}
// After
return {warn:p.warn??15,critical:p.critical??5,days:p.days??14,buffer:p.buffer??1}
```

3. Existing saved policy values take precedence over this fallback. In a test workspace, use Priorities → Reorder rules to enter 15% explicitly (do not delete real browser data). Fresh workspaces without a customized value use the new fallback.
4. The `plan(base,item,pol=policy())` function calculates `percent = 100 * on_hand / full_reference`; `low = percent <= pol.warn`. For an item with 12 units, a 100-unit reference, daily demand 0.5, 3-day lead and no open orders, the old 10% threshold leaves the product P3, while a 15% threshold marks it low and P1. The deadline is far away: the example isolates the threshold and does not imply buying immediately.
5. In Help & Guide → Developer → Threshold lab, try the interactive slider using the same `plan()` function. It is isolated from the live workspace.
6. Run `node tests/test_ui.cjs` and `python -m unittest discover -s tests -v`. The regression test verifies both isolated thresholds, P0 precedence and unchanged defaults. Check the priority rail, sorted queue, inventory badge, reports and calendar manually; the low-stock warning changes priority classification, not the dates of existing receipts.
7. Before merging a real default change, update the README and user guide, and retain test results. The distributed default remains 10%.

### Other safe customization points

- **Urgent % / target / reserve:** use Reorder rules or edit the corresponding defaults in `policy()`; maintain valid ranges and critical < warning.
- **Forecast display horizon:** the 17-day loop in `plan()`, chart, bands, analytics rows, report labels and tests must change together; do not simply change the reorder target to change chart length.
- **Product illustrations:** extend `objectRules` and `categoryRules` in `art()`. Test names, descriptions, known/unknown categories, colors, matching SKU and fallback behavior.
- **Training:** `practiceRow()`, `practiceBody()`, `practiceDownload()` and `labFixture()` use the production planner with an explicit practice policy. No saved user state is changed. Training exports reuse the draft generator and are marked TRAINING ONLY.
- **Example import assets:** `samples/icon_test/` and embedded `iconTestFiles` in HTML contain identical synthetic test workbooks. Keep the embedded copies synchronized if changing files; only the local backend imports them.

## Future development roadmap

1. Implement server-side data persistence and authentication; add user authorization and real approval/audit records.
2. Define inventory, sales and open-order API adapters; validate upstream data, reconcile SKUs and design idempotent synchronization.
3. Decide deployment, secure uploads, retention, backups, concurrency and supplier integration. Test staged transactions before integrating with live systems.
4. Expand demand estimation only after validating missing-day treatment, forecast accuracy and business rules.




## Snapshot dates and stock references
Stock may include optional full_stock (positive whole number, normal stock reference) and snapshot_date (one identical ISO/Excel date for every stock row). Without full_stock, percentage is unavailable; empty stock and deadline-based risks still trigger. If snapshot_date is omitted the latest sales date is assumed (or today if no sales); verify this assumption. Imported forecasts remain anchored to the data snapshot; browse calendar dates or months and re-import all four files to update data. Historical/unverified snapshots are labelled; verify current stock before sending drafts. The two-file local app only needs python -m pip install openpyxl. Full repository tests require the tests folder.

## Release checklist

1. Run the Python and Node tests from the project root. Open StockGuard.html in a clean profile, test the practice draft, then run stockguard.py and import each sample set separately.
2. Check that the 12-product sample and six-product icon test give the expected counts. Compare the NOTE-01 example in examples/ with the exported Word and Excel files.
3. Keep all private data outside the repository. Run python3 build_release.py to refresh the downloadable app after code or guide changes. The script includes only the runtime, samples, examples, tests and documents listed in its manifest.
4. Check index.html, both guides, the static demo and the ZIP on the published site. The app also has embedded offline help. Update embeddedGuides if you change the bundled help text.
