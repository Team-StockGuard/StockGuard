"""StockGuard · local Excel inventory planner. Run beside StockGuard.html with Python 3.9+."""
from base64 import b64decode
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
import json
import math
import sys
import webbrowser
from zipfile import BadZipFile, ZipFile
import binascii

try:
    from openpyxl import Workbook, load_workbook
except ImportError:
    sys.exit("Install openpyxl first: python3 -m pip install openpyxl")

ROOT = Path(__file__).resolve().parent
SCHEMA = {
    "Stock": ("sku", "item", "on_hand", "unit"),
    "Daily Sales": ("sku", "date", "units_sold", "available"),
    "Suppliers": ("sku", "supplier", "lead_days", "pack_size"),
    "Open Orders": ("order_id", "sku", "quantity", "arrival_date"),
}

def string(value):
    return "" if value is None else str(value).strip()

def number(value, minimum, integer=True):
    try:
        n = float(value)
    except (TypeError, ValueError):
        raise ValueError("A numeric value is required.") from None
    if not math.isfinite(n) or not minimum <= n <= 1000000000 or (integer and not n.is_integer()):
        raise ValueError(f"Enter a valid {'whole number' if integer else 'number'} of {minimum} or more.")
    return int(n) if integer else n

def day(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return date.fromisoformat(string(value))
    except ValueError:
        raise ValueError("Use an Excel date or YYYY-MM-DD.") from None

def records(book, sheet):
    available = {name.strip().lower(): name for name in book.sheetnames}
    if sheet.lower() not in available:
        raise ValueError(f"Missing sheet: {sheet}. Use sample.xlsx as the template.")
    rows = book[available[sheet.lower()]].values
    headers = [string(x).lower() for x in next(rows, ())]
    missing = set(SCHEMA[sheet]) - set(headers)
    if missing:
        raise ValueError(f"{sheet}: missing columns {', '.join(sorted(missing))}.")
    for index, values in enumerate(rows, 2):
        if any(v is not None for v in values):
            record = dict(zip(headers, values))
            if any(not string(record.get(k)) for k in SCHEMA[sheet]):
                raise ValueError(f"{sheet}, row {index}: required cell is empty.")
            yield record, index

def parse_workbook(data):
    with ZipFile(BytesIO(data)) as zipped:
        if sum(entry.file_size for entry in zipped.infolist()) > 40_000_000:
            raise ValueError("The expanded workbook exceeds 40 MB.")
    book = load_workbook(BytesIO(data), read_only=True, data_only=True)
    items, suppliers, sales, order_lines = {}, set(), {}, set()
    stock_dates = []
    where = "Workbook"
    try:
        for sheet in SCHEMA:
            for row, index in records(book, sheet):
                where = f"{sheet}, row {index}"
                sku = string(row["sku"])
                if sheet == "Stock":
                    if sku in items:
                        raise ValueError(f"Duplicate stock SKU {sku}.")
                    items[sku] = dict(sku=sku, name=string(row["item"]), unit=string(row["unit"]),
                                      quantity=number(row["on_hand"], 0), category=string(row.get("category")),
                                      description=string(row.get("description")), countedAt=0, receipts=[])
                    if string(row.get("full_stock")):
                        items[sku]["full"] = number(row["full_stock"], 1)
                    stock_dates.append(day(row["snapshot_date"]) if string(row.get("snapshot_date")) else None)
                    continue
                if sku not in items:
                    raise ValueError(f"{sku} does not appear in Stock.")
                item = items[sku]
                if string(row.get("unit")) and string(row["unit"]).casefold() != item["unit"].casefold():
                    raise ValueError(f"Unit differs from Stock for {sku}.")
                if sheet == "Daily Sales":
                    key = (sku, day(row["date"]))
                    if key in sales:
                        raise ValueError(f"Duplicate daily sales entry for {sku}.")
                    flag = string(row["available"]).lower()
                    if flag not in {"yes","true","1","no","false","0"}:
                        raise ValueError("Use Yes or No in available.")
                    sold = number(row["units_sold"], 0)
                    sales[key] = sold if flag in {"yes","true","1"} else None
                elif sheet == "Suppliers":
                    if sku in suppliers:
                        raise ValueError(f"Duplicate supplier terms for {sku}.")
                    suppliers.add(sku)
                    item.update(supplier=string(row["supplier"]), lead=number(row["lead_days"],0),
                                pack=number(row["pack_size"],1))
                    if item["lead"] > 365:
                        raise ValueError("Lead time must be within 365 days.")
                else:
                    po = string(row["order_id"])
                    if (po,sku) in order_lines:
                        raise ValueError(f"Duplicate inbound line for {po} and {sku}.")
                    order_lines.add((po,sku))
                    item["receipts"].append(dict(po=po, qty=number(row["quantity"],1),
                                                 date=day(row["arrival_date"]).isoformat()))
        where = "Workbook"
        if not items:
            raise ValueError("Stock must contain at least one SKU.")
        if set(items) != suppliers:
            raise ValueError("Missing supplier terms for " + ", ".join(sorted(set(items)-suppliers)) + ".")
        latest_sales = max((d for _,d in sales), default=None)
        explicit_dates = {d for d in stock_dates if d is not None}
        if explicit_dates and (len(explicit_dates) != 1 or None in stock_dates):
            raise ValueError("Use the same snapshot_date for every Stock row, or leave all blank.")
        review = next(iter(explicit_dates)) if explicit_dates else (latest_sales or date.today())
        if latest_sales and latest_sales > review:
            raise ValueError("Daily Sales contains dates after the Stock snapshot_date.")
        date_basis = "stock_snapshot" if explicit_dates else ("latest_sales_assumed" if latest_sales else "today_assumed")
        for sku,item in items.items():
            item["history"] = [sales.get((sku,review-timedelta(days=i))) for i in range(6,-1,-1)]
            known = [n for n in item["history"] if n is not None]
            item["daily"] = sum(known)/len(known) if known else None
        return dict(items=list(items.values()), asOf=review.isoformat(), dateBasis=date_basis,
                    salesThrough=latest_sales.isoformat() if latest_sales else None)
    except ValueError as exc:
        raise ValueError(f"{where}: {exc}") from None
    finally:
        book.close()

def sample_workbook(selected=None):
    """Create the example data in memory, so no third file is needed to run the app."""
    anchor = date.today()
    # Original twelve-product demo catalogue. Histories and SKU names match the HTML preview.
    products = [
        ("PEN-01", "Blue Pen", "Stationery", "pcs", 80, [10]*7, 5, 20, "Paperline Supplies"),
        ("NOTE-01", "A5 Notebook", "Stationery", "pcs", 40, [5]*7, 3, 12, "Paperline Supplies"),
        ("ERASE-01", "White Eraser", "Stationery", "pcs", 60, [2]*7, 4, 10, "Paperline Supplies"),
        ("CAF-01", "House Blend", "Coffee", "bags", 42, [4,6,5,8,6,7,6], 5, 6, "Orchard Roasters"),
        ("CAF-02", "Oat Latte", "Coffee", "cans", 128, [7,6,10,8,9,10,6], 3, 12, "Orchard Roasters"),
        ("SNK-01", "Sea Salt Crisps", "Snacks", "bags", 90, [7,8,11,8,10,11,8], 4, 12, "Daily Pantry"),
        ("SNK-02", "Almond Cookies", "Snacks", "boxes", 88, [4,4,3,6,3,5,3], 5, 6, "Daily Pantry"),
        ("CARE-01", "Hand Wash", "Personal care", "bottles", 34, [2,1,3,2,2,1,3], 5, 6, "Cedar & Co."),
        ("CARE-02", "Lip Balm", "Personal care", "pcs", 30, [2,3,4,3,2,4,3], 3, 6, "Cedar & Co."),
        ("HOME-01", "Linen Candle", "Home", "jars", 23, [1,0,2,1,1,2,0], 6, 4, "Cedar & Co."),
        ("HOME-02", "Cotton Towels", "Home", "sets", 52, [2,3,1,2,2,2,2], 5, 4, "Cedar & Co."),
        ("TAPE-01", "Packing Tape", "Packaging", "rolls", 36, [5,6,7,4,8,6,6], 4, 6, "Paperline Supplies"),
    ]
    data = {
        "Stock": [(sku, name, stock, unit, category, max(1,stock), anchor) for sku, name, category, unit, stock, *_ in products],
        "Daily Sales": [(sku, anchor-timedelta(days=6-i), sold, "Yes")
                        for sku, _, _, _, _, history, *_ in products for i, sold in enumerate(history)],
        "Suppliers": [(sku, supplier, lead, pack) for sku, _, _, _, _, _, lead, pack, supplier in products],
        "Open Orders": [("PO-1042", "PEN-01", 200, anchor+timedelta(days=15))],
    }
    book = Workbook()
    book.remove(book.active)
    for name in (selected,) if selected else SCHEMA:
        sheet = book.create_sheet(name)
        sheet.append((*SCHEMA[name], "category", "full_stock", "snapshot_date") if name == "Stock" else SCHEMA[name])
        for row in data[name]:
            sheet.append(row)
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for column in sheet.columns:
            column_name = column[0].column_letter
            sheet.column_dimensions[column_name].width = min(40, max(16, max(len(str(c.value or "")) for c in column)+3))
    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def parse_four_workbooks(files):
    if not isinstance(files, dict):
        raise ValueError("Select all four Excel files.")
    merged = Workbook()
    merged.remove(merged.active)
    expanded_total = 0
    for key, name in (("stock", "Stock"), ("sales", "Daily Sales"),
                      ("suppliers", "Suppliers"), ("orders", "Open Orders")):
        encoded = files.get(key)
        if not isinstance(encoded, str) or not encoded:
            raise ValueError(f"Choose the {name} Excel file.")
        try:
            content = b64decode(encoded, validate=True)
        except (binascii.Error, ValueError):
            raise ValueError(f"{name}: invalid upload.") from None
        if len(content) > 8_000_000:
            raise ValueError(f"{name}: file exceeds 8 MB.")
        try:
            with ZipFile(BytesIO(content)) as zipped:
                expanded_total += sum(entry.file_size for entry in zipped.infolist())
            if expanded_total > 40_000_000:
                raise ValueError("The four expanded workbooks exceed 40 MB.")
            book = load_workbook(BytesIO(content), read_only=True, data_only=True, keep_links=False)
            try:
                target = merged.create_sheet(name)
                for row in book.active.values:
                    target.append(row)
            finally:
                book.close()
        except (OSError, KeyError, ValueError, BadZipFile) as exc:
            raise ValueError(f"{name}: use a valid, unencrypted .xlsx file. {exc}") from None
    buffer = BytesIO()
    merged.save(buffer)
    return parse_workbook(buffer.getvalue())


def sample_products():
    snapshot = parse_workbook(sample_workbook())
    anchor = date.fromisoformat(snapshot["asOf"])
    return [dict(sku=r["sku"], item=r["name"], stock=r["quantity"], unit=r["unit"],
                 category=r["category"], description=r["description"], history=r["history"],
                 demand=r["daily"], lead_days=r["lead"], pack_size=r["pack"], supplier=r["supplier"],
                 inbound=[dict(po=o["po"], qty=o["qty"], day=(date.fromisoformat(o["date"])-anchor).days)
                          for o in r["receipts"] if date.fromisoformat(o["date"]) >= anchor])
            for r in snapshot["items"]]

class App(BaseHTTPRequestHandler):
    def send(self, status, body, content_type):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path == "/favicon.ico":
            return self.send(204,b"","image/x-icon")
        if self.path == "/":
            body = (ROOT/"StockGuard.html").read_bytes()
            sample = json.dumps(self.server.sample,ensure_ascii=True).replace("<",r"\u003c")
            body = body.replace(b"const bundledSample = null;", f"const bundledSample = {sample};".encode())
            return self.send(200,body,"text/html; charset=utf-8")
        if self.path in ("/README.md", "/docs/USER_GUIDE.md", "/docs/DEVELOPER_GUIDE.md"):
            page = ROOT / self.path[1:]
            if not page.is_file():
                return self.send_error(404, "Extract the complete project to access this guide.")
            return self.send(200, page.read_bytes(), "text/plain; charset=utf-8")
        if self.path == "/sample.xlsx":
            return self.send(200,sample_workbook(),"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        if self.path.startswith("/sample/") and self.path.endswith(".xlsx"):
            key = self.path[len("/sample/"):-len(".xlsx")]
            name = {"stock":"Stock", "sales":"Daily Sales", "suppliers":"Suppliers", "orders":"Open Orders"}.get(key)
            if name:
                return self.send(200,sample_workbook(name),"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        return self.send_error(404)

    def do_POST(self):
        if self.path != "/import":
            return self.send_error(404)
        try:
            if self.headers.get_content_type() != "application/json":
                raise ValueError("Select four Excel files on the StockGuard page.")
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 < size <= 45_000_000:
                raise ValueError("Upload four .xlsx files of up to 8 MB each.")
            result = parse_four_workbooks(json.loads(self.rfile.read(size)).get("files"))
        except ValueError as exc:
            return self.send(400,json.dumps({"error":str(exc)}).encode(),"application/json")
        except Exception:
            return self.send(400,b'{"error":"Cannot read this workbook. Use a valid, unencrypted .xlsx file."}',"application/json")
        self.send(200,json.dumps(result).encode(),"application/json")

if __name__ == "__main__":
    if not (ROOT / "StockGuard.html").is_file():
        sys.exit("Keep StockGuard.html beside stockguard.py. Extract the complete project first.")
    try:
        server = ThreadingHTTPServer(("127.0.0.1",8515), App)
    except OSError:
        server = ThreadingHTTPServer(("127.0.0.1",0), App)
    server.sample = sample_products()
    url = f"http://127.0.0.1:{server.server_port}/"
    print(f"StockGuard is running at {url}  (Ctrl+C to stop)",flush=True)
    if "--no-browser" not in sys.argv:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
