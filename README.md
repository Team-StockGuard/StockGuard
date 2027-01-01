![StockGuard sample shop with a late delivery, an upcoming deadline and a planned purchase](assets/overview.svg)

# StockGuard

StockGuard helps small retailers decide which deliveries to chase, which products to reorder and which can wait. Try the 12-product demo or run the Python app to review your own Excel files.

[**Retailer guide**](docs/USER_GUIDE.md) · [**Developer guide**](docs/DEVELOPER_GUIDE.md) · [**Download the local app**](downloads/StockGuard.zip?raw=true) · [**Example report**](examples/Risk_report.xlsx)

## Try a decision in one minute

Open the website linked in this repository’s **About** section, then choose **Try the demo**. For offline use, choose **Code → Download ZIP**, extract the folder and open **StockGuard.html** in Chrome or Safari.

| Product | Your decision | Check the result |
|---|---|---|
| Blue Pen | Should you buy more when 200 pens are already on order? | At 10 sales per day, 80 pens last eight days. Ask about moving delivery forward to avoid seven days of shortages. |
| Packing Tape | Why order tomorrow with six days of supply? | Allow four days for delivery and one day in reserve. Open **Why this recommendation?** to check the 84-roll suggestion. |
| A5 Notebook | What changes when you choose seven packs instead of six? | Compare 72 suggested units with 84 approved in the [Word draft](examples/Notebook_draft.docx) and [Excel report](examples/Risk_report.xlsx). |

**New to replenishment?** Open **Help & Guide → End-user → Quick start**. The five-step mug exercise lets you practise approving an order without changing the shop.

## Import your own Excel files

Use Python 3.9 or newer. Open a terminal in the extracted folder. On macOS run

```sh
python3 -m pip install -r requirements.txt
python3 stockguard.py
```

On Windows run

```powershell
py -m pip install -r requirements.txt
py stockguard.py
```

Open the address printed in the terminal if the browser does not open. Select **Upload Excel** and choose the four workbooks in [samples](samples/) as a set. Expect 12 products. To try six different products, use all four files in [icon_test](samples/icon_test/) together. Press Ctrl+C in the terminal to stop the server.

| Feature | Browser demo | Local Python app |
|---|:---:|:---:|
| Priorities, calendar and practice exercises | Yes | Yes |
| Word drafts and Excel reports | Yes | Yes |
| Import your own four workbooks | No | Yes |

**Data and decisions.** Samples are fictional. Keep merchant files outside the repository. Browser storage can retain edits and approvals on this device. Check snapshot dates, supplier commitments and quantities before acting. StockGuard never places orders or emails suppliers.

## Maintain the project

Start with [the developer guide](docs/DEVELOPER_GUIDE.md). In **Help & Guide → Developer → Threshold lab**, change the low-stock warning from 10% to 15%. A product at 12% moves from P3 to P1 without changing the live settings.

```sh
python3 -m unittest discover -s tests -v
node tests/test_ui.cjs
```

The optional UI tests use Node.js 18+ and a simulated DOM. The Python tests exercise validation, sample workbooks and local request handlers. See the [release checklist](docs/DEVELOPER_GUIDE.md#release-checklist) before changing the downloadable bundle.
