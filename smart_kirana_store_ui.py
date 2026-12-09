"""
Smart Kirana Store  -  Advanced Shop Management (Barcode + Excel)
Pure Python (Tkinter + standard library only, no extra installs).

Run:  python smart_kirana_store_ui.py

What's new
  * QR codes replaced by Code 128 barcodes (the type every retail scanner reads).
  * Scanner page: scan a barcode -> instant product details, stock, sales, expiry.
  * Billing: scan items straight into the bill (USB/Bluetooth scanners type the
    code and press Enter, so they just work). Payment modes, expiry blocking.
  * Every change is saved automatically to  kirana_data.xlsx  (next to this file):
    Products, Customers, Sales, Sale Items, Stock Log + Daily Summary + Low Stock.
    The file is re-loaded on start, so your shop data persists. You may also edit
    it in Excel (close it in Excel before using the app so it can save).
  * Inventory tools: restock, edit price, delete, expiry / low-stock tracking.
  * Shortcuts: F2 = Scanner, F3 = Billing.
"""
import math
import os
import random
import re
import subprocess
import sys
import time
import tkinter as tk
import zipfile
from datetime import date, datetime, timedelta
from functools import lru_cache
from tkinter import filedialog, ttk
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

# ------------------------------------------------------------------ #
#  Constants
# ------------------------------------------------------------------ #
STORE_NAME = "Smart Kirana Store"
GST_RATE = 0.05
STORE_LOCATION = ("Main Road", "Kulittalai", "Karur", "Tamil Nadu")
CATEGORIES = ("Groceries", "Dairy", "Snacks", "Household", "Personal Care")
PAYMENT_MODES = ("Cash", "UPI", "Card")
DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "kirana_data.xlsx")
EXPIRY_WARN_DAYS = 7


# ------------------------------------------------------------------ #
#  Minimal Excel (.xlsx) reader / writer  (zipfile + XML only)
# ------------------------------------------------------------------ #
_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_BAD_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _col_name(n):
    s, n = "", n + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _col_index(ref):
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group():
        n = n * 26 + ord(ch) - 64
    return n - 1


def write_xlsx(path, sheets):
    """sheets = [(name, rows)], first row of each sheet is the header."""
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    ct = [head, '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
    for i in range(len(sheets)):
        ct.append(f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" '
                  'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    ct.append("</Types>")
    root_rels = (head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
                 'Target="xl/workbook.xml"/></Relationships>')
    wb = [head, f'<workbook xmlns="{_NS}" xmlns:r="{_RNS}"><sheets>']
    wb_rels = [head, '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for i, (name, _rows) in enumerate(sheets, 1):
        wb.append(f'<sheet name="{escape(name)}" sheetId="{i}" r:id="rId{i}"/>')
        wb_rels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                       f'Target="worksheets/sheet{i}.xml"/>')
    wb.append("</sheets></workbook>")
    wb_rels.append(f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
                   'Target="styles.xml"/></Relationships>')
    styles = (head + f'<styleSheet xmlns="{_NS}">'
              '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
              '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>'
              '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
              '<fill><patternFill patternType="solid"><fgColor rgb="FF4B3BB5"/><bgColor indexed="64"/></patternFill></fill></fills>'
              '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
              '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
              '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
              '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>'
              '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')

    def sheet_xml(rows):
        ncol = max((len(r) for r in rows), default=1)
        widths = [10] * ncol
        body = []
        for ri, row in enumerate(rows):
            cells = []
            for ci, v in enumerate(row):
                if v is None or v == "":
                    continue
                ref = f"{_col_name(ci)}{ri + 1}"
                style = ' s="1"' if ri == 0 else ""
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    cells.append(f'<c r="{ref}"{style}><v>{repr(v)}</v></c>')
                    ln = len(str(v))
                else:
                    t = escape(_BAD_XML.sub("", str(v)))
                    cells.append(f'<c r="{ref}"{style} t="inlineStr"><is><t xml:space="preserve">{t}</t></is></c>')
                    ln = len(str(v))
                widths[ci] = min(50, max(widths[ci], ln + 3))
            body.append(f'<row r="{ri + 1}">{"".join(cells)}</row>')
        cols = "".join(f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths))
        return (head + f'<worksheet xmlns="{_NS}"><sheetViews><sheetView workbookViewId="0">'
                '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
                f'<cols>{cols}</cols><sheetData>{"".join(body)}</sheetData></worksheet>')

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(ct))
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", "".join(wb))
        z.writestr("xl/_rels/workbook.xml.rels", "".join(wb_rels))
        z.writestr("xl/styles.xml", styles)
        for i, (_n, rows) in enumerate(sheets, 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", sheet_xml(rows))


def read_xlsx(path):
    """Return {sheet name: [rows]} (handles files re-saved by Excel too)."""
    q = lambda tag: f"{{{_NS}}}{tag}"
    out = {}
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        shared = []
        if "xl/sharedStrings.xml" in names:
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall(q("si")):
                shared.append("".join(t.text or "" for t in si.iter(q("t"))))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        for sh in wb.find(q("sheets")):
            target = rels[sh.get(f"{{{_RNS}}}id")].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            rows = []
            for row in ET.fromstring(z.read(target)).iter(q("row")):
                cells = {}
                for c in row.findall(q("c")):
                    t, v = c.get("t"), c.find(q("v"))
                    if t == "inlineStr":
                        val = "".join(x.text or "" for x in c.iter(q("t")))
                    elif v is None or v.text is None:
                        val = None
                    elif t == "s":
                        val = shared[int(v.text)]
                    elif t in ("str", "e"):
                        val = v.text
                    elif t == "b":
                        val = v.text == "1"
                    else:
                        try:
                            f = float(v.text)
                            val = int(f) if f == int(f) else f
                        except ValueError:
                            val = v.text
                    cells[_col_index(c.get("r"))] = val
                if cells:
                    rows.append([cells.get(i) for i in range(max(cells) + 1)])
                else:
                    rows.append([])
            out[sh.get("name")] = rows
    return out


def _pad(r, n):
    return list(r) + [None] * (n - len(r))


def _s(v):
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def _i(v, d=0):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return d


def _f(v, d=0.0):
    try:
        return float(v)
    except (TypeError, ValueError):
        return d


# ------------------------------------------------------------------ #
#  Code 128 barcode encoder (subset B: letters, digits, symbols)
# ------------------------------------------------------------------ #
_C128 = ("212222 222122 222221 121223 121322 131222 122213 122312 132212 221213 "
         "221312 231212 112232 122132 122231 113222 123122 123221 223211 221132 "
         "221231 213212 223112 312131 311222 321122 321221 312212 322112 322211 "
         "212123 212321 232121 111323 131123 131321 112313 132113 132311 211313 "
         "231113 231311 112133 112331 132131 113123 113321 133121 313121 211331 "
         "231131 213113 213311 213131 311123 311321 331121 312113 312311 332111 "
         "314111 221411 431111 111224 111422 121124 121421 141122 141221 112214 "
         "112412 122114 122411 142112 142211 241211 221114 413111 241112 134111 "
         "111242 121142 121241 114212 124112 124211 411212 421112 421211 212141 "
         "214121 412121 111143 111341 131141 114113 114311 411113 411311 113141 "
         "114131 311141 411131 211412 211214 211232 2331112").split()


@lru_cache(maxsize=512)
def make_barcode(text):
    """Return a tuple of booleans (True = dark module) for a Code 128-B barcode."""
    vals = []
    for ch in text:
        if not 32 <= ord(ch) <= 126:
            raise ValueError("Barcode may only use English letters, digits and common symbols.")
        vals.append(ord(ch) - 32)
    chk = (104 + sum(i * v for i, v in enumerate(vals, 1))) % 103
    bars = []
    for code in [104] + vals + [chk, 106]:
        for i, w in enumerate(_C128[code]):
            bars.extend([i % 2 == 0] * int(w))
    return tuple(bars)


def validate_barcode(text):
    text = text.strip()
    if not text:
        raise ValueError("Barcode is empty.")
    if len(text) > 30:
        raise ValueError("Barcode is too long (max 30 characters).")
    make_barcode(text)
    return text


def default_barcode(pid):
    return f"SKS{int(pid):06d}"


def safe_name(name):
    return re.sub(r"[^A-Za-z0-9_-]+", "_", name).strip("_") or "item"


def open_file(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
        return True
    except Exception:
        return False


# ------------------------------------------------------------------ #
#  Business classes
# ------------------------------------------------------------------ #
class Person:
    def __init__(self, name, phone):
        self.name = name
        self.phone = phone

    def display(self):
        return f"{self.name} | {self.phone}"


class Customer(Person):
    def __init__(self, name, phone, customer_id, joined=""):
        super().__init__(name, phone)
        self.customer_id = customer_id
        self.loyalty_points = 0
        self.joined = joined or date.today().isoformat()

    def add_points(self, amount):
        points = int(amount // 100) * 2
        self.loyalty_points += points
        return points


class Employee(Person):
    def __init__(self, name, phone, employee_id, role="Cashier"):
        super().__init__(name, phone)
        self.employee_id = employee_id
        self.role = role


class Product:
    def __init__(self, product_id, name, category, price, stock, barcode="", reorder=5, added=""):
        self.product_id = product_id
        self.name = name
        self.category = category
        self.price = price
        self.stock = stock
        self.barcode = barcode or default_barcode(product_id)
        self.reorder = reorder
        self.added = added or date.today().isoformat()

    def reduce_stock(self, quantity):
        if quantity > self.stock:
            raise ValueError("Not enough stock available.")
        self.stock -= quantity

    def is_low_stock(self):
        return self.stock <= self.reorder

    def days_to_expiry(self):
        return None

    def is_expired(self):
        d = self.days_to_expiry()
        return d is not None and d < 0

    def status(self):
        """(text, tag) where tag is 'low' (red), 'warn' (amber) or 'ok'."""
        d = self.days_to_expiry()
        if d is not None and d < 0:
            return "✖ Expired", "low"
        if self.stock <= 0:
            return "✖ Out of stock", "low"
        if self.is_low_stock():
            return "⚠ Low stock", "low"
        if d is not None and d <= EXPIRY_WARN_DAYS:
            return f"⏳ Expires in {d}d", "warn"
        return "In stock", "ok"


class PerishableProduct(Product):
    def __init__(self, product_id, name, category, price, stock, expiry_date, **kw):
        super().__init__(product_id, name, category, price, stock, **kw)
        self.expiry_date = expiry_date

    def days_to_expiry(self):
        try:
            return (datetime.strptime(self.expiry_date, "%Y-%m-%d").date() - date.today()).days
        except ValueError:
            return None

    def display(self):
        return f"{self.name} | Expiry: {self.expiry_date}"


def expiry_of(item):
    return getattr(item, "expiry_date", "")


class KiranaStore:
    """Shop data + rules. Every change is written to an Excel workbook."""

    def __init__(self, path=DATA_FILE):
        self.path = path
        self.inventory, self.customers, self.sales_history, self.stock_log = [], {}, [], []
        self.error = None
        self.note = ""
        loaded = False
        if os.path.exists(path):
            try:
                self._load()
                loaded = True
                self.note = f"Loaded your data from {os.path.basename(path)}"
            except Exception as err:
                try:
                    os.replace(path, path + ".broken")
                except OSError:
                    pass
                self.inventory, self.customers, self.sales_history, self.stock_log = [], {}, [], []
                self.note = f"Could not read the Excel file ({err}). Started fresh."
        if not loaded:
            self._load_sample_data()
            self.save()
            self.note = self.note or f"Created {os.path.basename(path)} with sample data"

    # ---------- sample data ----------
    def _load_sample_data(self):
        soon = (date.today() + timedelta(days=5)).isoformat()
        self.inventory = [
            Product(1, "Toor Dal (1 kg)", "Groceries", 145, 24),
            Product(2, "Rice (5 kg)", "Groceries", 325, 18),
            Product(3, "Sunflower Oil (1 L)", "Groceries", 148, 12),
            Product(4, "Tea Powder (250 g)", "Groceries", 125, 20),
            PerishableProduct(5, "Milk (500 ml)", "Dairy", 28, 15, soon),
            Product(6, "Biscuits (Pack)", "Snacks", 30, 40),
            Product(7, "Soap", "Personal Care", 45, 30),
            Product(8, "Detergent Powder (1 kg)", "Household", 115, 9),
        ]
        for p in self.inventory:
            self.log(p, p.stock, "Opening stock")
        self.customers["C101"] = Customer("Anitha", "9876543210", "C101")
        self.customers["C102"] = Customer("Murugan", "9123456780", "C102")

    # ---------- Excel persistence ----------
    def _load(self):
        data = read_xlsx(self.path)

        def rows(name):
            return [r for r in data.get(name, [])[1:] if r and r[0] not in (None, "")]

        for r in rows("Products"):
            r = _pad(r, 9)
            kw = dict(barcode=_s(r[1]), reorder=_i(r[7], 5), added=_s(r[8]))
            args = (_i(r[0]), _s(r[2]), _s(r[3]) or CATEGORIES[0], _f(r[4]), _i(r[5]))
            exp = _s(r[6])
            self.inventory.append(PerishableProduct(*args, exp, **kw) if exp else Product(*args, **kw))
        for r in rows("Customers"):
            r = _pad(r, 5)
            c = Customer(_s(r[1]), _s(r[2]), _s(r[0]), _s(r[4]))
            c.loyalty_points = _i(r[3])
            self.customers[c.customer_id] = c
        items = {}
        for r in rows("Sale Items"):
            r = _pad(r, 6)
            items.setdefault(_i(r[0]), []).append((_s(r[2]), _i(r[3]), _f(r[5]), _s(r[1])))
        for r in rows("Sales"):
            r = _pad(r, 12)
            try:
                when = datetime.strptime(f"{_s(r[1])} {_s(r[2])}", "%Y-%m-%d %H:%M:%S")
            except ValueError:
                when = datetime.now()
            bill = _i(r[0])
            self.sales_history.append({
                "bill_no": bill, "time": when, "customer": _s(r[3]), "payment": _s(r[4]) or "Cash",
                "items": _i(r[5]), "units": _i(r[6]), "subtotal": _f(r[7]), "discount": _f(r[8]),
                "gst": _f(r[9]), "total": _f(r[10]), "points": _i(r[11]), "lines": items.get(bill, [])})
        for r in rows("Stock Log"):
            self.stock_log.append(tuple(_pad(r, 6)[:6]))

    def _sheets(self):
        prods = [["Product ID", "Barcode", "Product Name", "Category", "Price (Rs)", "Stock",
                  "Expiry Date", "Reorder Level", "Added On"]]
        for p in self.inventory:
            prods.append([p.product_id, p.barcode, p.name, p.category, p.price, p.stock,
                          expiry_of(p), p.reorder, p.added])
        custs = [["Customer ID", "Name", "Phone", "Loyalty Points", "Joined"]]
        for c in self.customers.values():
            custs.append([c.customer_id, c.name, c.phone, c.loyalty_points, c.joined])
        sales = [["Bill No", "Date", "Time", "Customer ID", "Payment", "Items", "Units",
                  "Subtotal", "Discount", "GST", "Total", "Points Earned"]]
        sitems = [["Bill No", "Barcode", "Product", "Qty", "Unit Price", "Amount"]]
        daily = {}
        for s in self.sales_history:
            sales.append([s["bill_no"], s["time"].strftime("%Y-%m-%d"), s["time"].strftime("%H:%M:%S"),
                          s["customer"], s["payment"], s["items"], s["units"], round(s["subtotal"], 2),
                          round(s["discount"], 2), round(s["gst"], 2), round(s["total"], 2), s["points"]])
            for name, q, amt, code in s["lines"]:
                sitems.append([s["bill_no"], code, name, q, round(amt / q, 2) if q else 0, round(amt, 2)])
            d = daily.setdefault(s["time"].strftime("%Y-%m-%d"), [0, 0, 0.0])
            d[0] += 1
            d[1] += s["units"]
            d[2] += s["total"]
        summary = [["Date", "Bills", "Units Sold", "Revenue (Rs)"]]
        summary += [[k, v[0], v[1], round(v[2], 2)] for k, v in sorted(daily.items())]
        low = [["Barcode", "Product", "Stock", "Reorder Level", "Expiry Date", "Status"]]
        for p in self.inventory:
            text, tag = p.status()
            if tag != "ok":
                low.append([p.barcode, p.name, p.stock, p.reorder, expiry_of(p), text])
        log = [["Date & Time", "Barcode", "Product", "Change", "New Stock", "Reason"]] + [list(x) for x in self.stock_log]
        return [("Products", prods), ("Customers", custs), ("Sales", sales), ("Sale Items", sitems),
                ("Stock Log", log), ("Daily Summary", summary), ("Low Stock", low)]

    def save(self, path=None):
        """Write everything to Excel. Returns True on success; else sets self.error."""
        target = path or self.path
        tmp = target + ".tmp"
        try:
            write_xlsx(tmp, self._sheets())
            os.replace(tmp, target)
            self.error = None
        except OSError as err:
            try:
                os.remove(tmp)
            except OSError:
                pass
            self.error = (f"Could not save {os.path.basename(target)} ({err.strerror or err}). "
                          "Close it in Excel and try again.")
        return self.error is None

    def log(self, item, change, reason):
        self.stock_log.append((datetime.now().strftime("%Y-%m-%d %H:%M:%S"), item.barcode,
                               item.name, change, item.stock, reason))

    # ---------- lookups ----------
    def find_product(self, product_id):
        for item in self.inventory:
            if item.product_id == product_id:
                return item
        return None

    def find_by_barcode(self, code):
        code = str(code).strip().lower()
        for item in self.inventory:
            if item.barcode.lower() == code:
                return item
        return None

    def search(self, keyword):
        k = keyword.lower().strip()
        return [i for i in self.inventory
                if k in i.name.lower() or k in i.barcode.lower() or k in i.category.lower()]

    # ---------- changes ----------
    def add_customer(self, customer_id, name, phone):
        if not customer_id or not name:
            raise ValueError("Customer ID and name are required.")
        if customer_id in self.customers:
            raise ValueError("Customer already exists.")
        if not (phone.isdigit() and len(phone) == 10):
            raise ValueError("Phone must be a 10-digit number.")
        self.customers[customer_id] = Customer(name, phone, customer_id)
        self.save()

    def add_product(self, product_id, name, category, price, stock, expiry="", barcode="", reorder=5):
        if not name:
            raise ValueError("Product name is required.")
        if self.find_product(product_id):
            raise ValueError("This Product ID already exists.")
        if price <= 0 or stock < 0:
            raise ValueError("Price must be > 0 and stock cannot be negative.")
        barcode = validate_barcode(barcode) if barcode.strip() else default_barcode(product_id)
        clash = self.find_by_barcode(barcode)
        if clash:
            raise ValueError(f"This barcode already belongs to {clash.name}.")
        if expiry:
            datetime.strptime(expiry, "%Y-%m-%d")  # ValueError if bad format
            item = PerishableProduct(product_id, name, category, price, stock, expiry,
                                     barcode=barcode, reorder=reorder)
        else:
            item = Product(product_id, name, category, price, stock, barcode=barcode, reorder=reorder)
        self.inventory.append(item)
        self.log(item, stock, "Opening stock")
        self.save()
        return item

    def restock(self, item, qty, reason="Restock"):
        if qty <= 0:
            raise ValueError("Quantity must be at least 1.")
        item.stock += qty
        self.log(item, qty, reason)
        self.save()

    def set_price(self, item, price):
        if price <= 0:
            raise ValueError("Price must be greater than 0.")
        self.log(item, 0, f"Price Rs.{item.price:g} -> Rs.{price:g}")
        item.price = price
        self.save()

    def delete_product(self, item):
        self.inventory.remove(item)
        self.log(item, -item.stock, "Product deleted")
        self.save()

    @staticmethod
    def totals(cart):
        subtotal = sum(p.price * q for p, q in cart)
        discount = subtotal * 0.05 if subtotal >= 500 else 0
        gst = (subtotal - discount) * GST_RATE
        return subtotal, discount, gst, subtotal - discount + gst

    def checkout(self, cart, customer_id="", payment="Cash"):
        for p, q in cart:
            if p.is_expired():
                raise ValueError(f"{p.name} is expired and cannot be sold.")
            if q > p.stock:
                raise ValueError(f"Not enough stock for {p.name}.")
        subtotal, discount, gst, total = self.totals(cart)
        bill_no = max((s["bill_no"] for s in self.sales_history), default=0) + 1
        for p, q in cart:
            p.reduce_stock(q)
            self.log(p, -q, f"Sale #{bill_no}")
        points = 0
        if customer_id in self.customers:
            points = self.customers[customer_id].add_points(total)
        sale = {
            "bill_no": bill_no, "time": datetime.now().replace(microsecond=0),
            "lines": [(p.name, q, p.price * q, p.barcode) for p, q in cart],
            "items": len(cart), "units": sum(q for _, q in cart),
            "subtotal": subtotal, "discount": discount, "gst": gst, "total": total,
            "customer": customer_id, "points": points, "payment": payment,
        }
        self.sales_history.append(sale)
        self.save()
        return sale

    # ---------- analytics ----------
    def category_stock(self):
        return [(c, sum(i.stock for i in self.inventory if i.category == c)) for c in CATEGORIES]

    def alerts(self):
        out = []
        for i in self.inventory:
            text, tag = i.status()
            if tag != "ok":
                out.append((i, text, tag))
        return sorted(out, key=lambda a: a[2] != "low")

    def today_total(self):
        today = date.today()
        return sum(s["total"] for s in self.sales_history if s["time"].date() == today)

    def sales_of(self, item):
        units, revenue = 0, 0.0
        for s in self.sales_history:
            for name, q, amt, code in s["lines"]:
                if (code and code == item.barcode) or (not code and name == item.name):
                    units += q
                    revenue += amt
        return units, revenue

    def top_sellers(self, n=8):
        agg = {}
        for s in self.sales_history:
            for name, q, amt, _c in s["lines"]:
                a = agg.setdefault(name, [0, 0.0])
                a[0] += q
                a[1] += amt
        return sorted(((k, v[0], v[1]) for k, v in agg.items()), key=lambda x: -x[1])[:n]

    def customer_stats(self, cid):
        mine = [s for s in self.sales_history if s["customer"] == cid]
        return len(mine), sum(s["total"] for s in mine)


# ------------------------------------------------------------------ #
#  Theme + animation helpers
# ------------------------------------------------------------------ #
BG = "#0b1020"
PANEL = "#131a33"
PANEL2 = "#1c2550"
FIELD = "#0f1530"
ACCENT = "#7c5cff"
ACCENT2 = "#00d4ff"
GOOD = "#2ee59d"
WARN = "#ffb84d"
BAD = "#ff5d73"
TEXT = "#e8ecff"
MUTED = "#8b95c9"
CAT_COLORS = [ACCENT, ACCENT2, GOOD, WARN, BAD]
TAG_COLORS = {"low": BAD, "warn": WARN, "ok": GOOD}

FONT = ("Segoe UI", 11)
FONT_B = ("Segoe UI", 11, "bold")
FONT_S = ("Segoe UI", 9)
FONT_H1 = ("Segoe UI", 24, "bold")
FONT_BIG = ("Segoe UI", 26, "bold")
MONO = ("Consolas", 11)

_NAMED = {"white": "#ffffff", "black": "#000000"}


def _rgb(h):
    h = _NAMED.get(h, h).lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def lerp_color(a, b, t):
    ra, rb = _rgb(a), _rgb(b)
    return "#%02x%02x%02x" % tuple(int(x + (y - x) * t) for x, y in zip(ra, rb))


def ease_out(t):
    return 1 - (1 - t) ** 3


def ease_in_out(t):
    return 3 * t * t - 2 * t * t * t


def animate(widget, duration, step, done=None, fps=16):
    """Run step(t) for t in 0..1 on widget's event loop."""
    start = time.time()

    def tick():
        try:
            t = min(1.0, (time.time() - start) / duration) if duration > 0 else 1.0
            step(t)
            if t < 1.0:
                widget.after(fps, tick)
            elif done:
                done()
        except tk.TclError:
            pass

    tick()


def animate_number(label, start, end, fmt, duration=1.1, delay=0):
    def run():
        def step(t):
            label.config(text=fmt.format(start + (end - start) * ease_out(t)))

        animate(label, duration, step, done=lambda: label.config(text=fmt.format(end)))

    try:
        label.after(delay, run)
    except tk.TclError:
        pass


def inside(w):
    x, y = w.winfo_pointerxy()
    return (w.winfo_rootx() <= x < w.winfo_rootx() + w.winfo_width()
            and w.winfo_rooty() <= y < w.winfo_rooty() + w.winfo_height())


# ------------------------------------------------------------------ #
#  Reusable animated widgets
# ------------------------------------------------------------------ #
class HoverButton(tk.Label):
    """Flat button with smooth colour fade on hover and a press 'dip'."""

    def __init__(self, parent, text, command, bg=ACCENT, hover=ACCENT2, fg="white",
                 font=FONT_B, padx=20, pady=10):
        super().__init__(parent, text=text, bg=bg, fg=fg, font=font,
                         padx=padx, pady=pady, cursor="hand2")
        self.base, self.hover_c, self.command = bg, hover, command
        self.cur, self._gen = bg, 0
        self.bind("<Enter>", lambda e: self._fade(self.hover_c))
        self.bind("<Leave>", lambda e: self._fade(self.base))
        self.bind("<ButtonPress-1>", lambda e: self._fade(lerp_color(self.base, "#000000", 0.35), 0.08))
        self.bind("<ButtonRelease-1>", self._release)

    def _fade(self, target, dur=0.2):
        start, self._gen = self.cur, self._gen + 1
        gen = self._gen

        def step(t):
            if gen != self._gen:
                return
            self.cur = lerp_color(start, target, ease_out(t))
            self.config(bg=self.cur)

        animate(self, dur, step)

    def _release(self, e):
        self._fade(self.hover_c if inside(self) else self.base, 0.15)
        if inside(self) and self.command:
            self.command()


class GlowEntry(tk.Frame):
    """Entry whose border glows when focused."""

    def __init__(self, parent, width=24, font=FONT):
        super().__init__(parent, bg=PANEL2, padx=2, pady=2)
        self.entry = tk.Entry(self, bg=FIELD, fg=TEXT, insertbackground=ACCENT2,
                              relief="flat", bd=0, font=font, width=width,
                              highlightthickness=0)
        self.entry.pack(fill="x", ipady=7, ipadx=6)
        self.cur, self._gen = PANEL2, 0
        self.entry.bind("<FocusIn>", lambda e: self._glow(ACCENT2))
        self.entry.bind("<FocusOut>", lambda e: self._glow(PANEL2))

    def _glow(self, target):
        start, self._gen = self.cur, self._gen + 1
        gen = self._gen

        def step(t):
            if gen != self._gen:
                return
            self.cur = lerp_color(start, target, ease_out(t))
            self.config(bg=self.cur)

        animate(self, 0.25, step)

    def get(self):
        return self.entry.get().strip()

    def set(self, value):
        self.entry.delete(0, "end")
        self.entry.insert(0, str(value))

    def clear(self):
        self.entry.delete(0, "end")

    def focus(self):
        try:
            self.entry.focus_set()
        except tk.TclError:
            pass


class NavItem(tk.Frame):
    def __init__(self, parent, text, command):
        super().__init__(parent, bg=PANEL, cursor="hand2")
        self.bar = tk.Frame(self, bg=PANEL, width=4)
        self.bar.pack(side="left", fill="y")
        self.lbl = tk.Label(self, text=text, bg=PANEL, fg=MUTED, font=FONT_B,
                            anchor="w", padx=18, pady=11, cursor="hand2")
        self.lbl.pack(side="left", fill="x", expand=True)
        self.command, self.active = command, False
        self.c = [PANEL, MUTED, PANEL]  # bg, fg, bar
        self._gen = 0
        for w in (self, self.lbl):
            w.bind("<Enter>", lambda e: self._hover(True))
            w.bind("<Leave>", lambda e: self._hover(False))
            w.bind("<Button-1>", lambda e: self.command())

    def _hover(self, on):
        if self.active:
            return
        if not on and inside(self):
            return
        self._to((PANEL2, TEXT, PANEL2) if on else (PANEL, MUTED, PANEL))

    def set_active(self, active):
        self.active = active
        self._to((PANEL2, "#ffffff", ACCENT2) if active else (PANEL, MUTED, PANEL), 0.3)

    def _to(self, target, dur=0.2):
        start, self._gen = list(self.c), self._gen + 1
        gen = self._gen

        def step(t):
            if gen != self._gen:
                return
            self.c = [lerp_color(s, e, ease_out(t)) for s, e in zip(start, target)]
            self.config(bg=self.c[0])
            self.lbl.config(bg=self.c[0], fg=self.c[1])
            self.bar.config(bg=self.c[2])

        animate(self, dur, step)


def barcode_photo(code, scale=3, height=120, quiet=10):
    """Tk PhotoImage of the barcode (used to save a real PNG, no PIL needed)."""
    bars = make_barcode(code)
    cols = ["#ffffff"] * (quiet * scale)
    for b in bars:
        cols.extend(["#000000" if b else "#ffffff"] * scale)
    cols.extend(["#ffffff"] * (quiet * scale))
    row = "{" + " ".join(cols) + "}"
    img = tk.PhotoImage(width=len(cols), height=height + 2 * quiet * scale // 2)
    pad_rows = quiet * scale // 2
    white = "{" + " ".join(["#ffffff"] * len(cols)) + "}"
    img.put(" ".join([white] * pad_rows + [row] * height + [white] * pad_rows))
    return img


class BarcodeView(tk.Canvas):
    """Shows a Code 128 barcode on a white tile; replays a laser-scan reveal."""

    def __init__(self, parent, width=300, height=130, bg=PANEL):
        super().__init__(parent, width=width, height=height, bg=bg, highlightthickness=0)
        self.w, self.h = width, height
        self.code, self.runs, self.n, self.reveal, self._gen = None, [], 0, 1.0, 0
        self.draw()

    def set_code(self, code, animate_it=True):
        if not code:
            self._gen += 1
            self.code, self.runs, self.n, self.reveal = None, [], 0, 1.0
            self.draw()
            return
        if code == self.code:
            return
        bars = make_barcode(code)  # may raise ValueError
        self.code, self.n = code, len(bars)
        self.runs, i = [], 0
        while i < len(bars):
            if bars[i]:
                j = i
                while j < len(bars) and bars[j]:
                    j += 1
                self.runs.append((i, j - i))
                i = j
            else:
                i += 1
        if animate_it:
            self.play()
        else:
            self._gen += 1
            self.reveal = 1.0
            self.draw()

    def play(self, dur=0.8):
        self._gen += 1
        gen = self._gen

        def step(t):
            if gen == self._gen:
                self.reveal = ease_in_out(t)
                self.draw()

        def done():
            if gen == self._gen:
                self.reveal = 1.0
                self.draw()

        animate(self, dur, step, done=done)

    def draw(self):
        self.delete("all")
        w, h = self.w, self.h
        if not self.code:
            self.create_rectangle(8, 8, w - 8, h - 8, outline=PANEL2, dash=(4, 4))
            self.create_text(w / 2, h / 2, text="Barcode preview", fill=MUTED, font=FONT_S)
            return
        self.create_rectangle(0, 0, w, h, fill="#ffffff", outline="")
        quiet = 10
        unit = (w - 8) / (self.n + 2 * quiet)
        ox, top, bot = 4 + quiet * unit, 10, h - 28
        limit = self.n * self.reveal
        for s, ln in self.runs:
            if s >= limit:
                break
            ln = min(ln, limit - s)
            self.create_rectangle(ox + s * unit, top, ox + (s + ln) * unit, bot, fill="#000000", outline="")
        txt = self.code if len(self.code) <= 24 else self.code[:23] + "…"
        self.create_text(w / 2, h - 14, text=txt, fill="#000000", font=("Consolas", 10, "bold"))
        if self.reveal < 1:
            x = ox + limit * unit
            self.create_rectangle(x - 7, top - 4, x + 7, bot + 4, fill="#ffb3c0", outline="", stipple="gray50")
            self.create_rectangle(x - 1.5, top - 4, x + 1.5, bot + 4, fill="#ff3355", outline="")


class Hero(tk.Canvas):
    """Gradient banner with a drifting particle network + typewriter title."""

    def __init__(self, parent, title, subtitle, height=150):
        super().__init__(parent, height=height, bg=PANEL, highlightthickness=0)
        self.title_s, self.sub_s = title, subtitle
        self.pts, self.t0 = [], time.time()
        self.w = self.h = 0
        self.bind("<Configure>", self._cfg)
        self.after(33, self._loop)

    def _cfg(self, e):
        self.w, self.h = e.width, e.height
        self.delete("all")
        for i in range(60):  # horizontal gradient
            x0, x1 = self.w * i / 60, self.w * (i + 1) / 60 + 1
            self.create_rectangle(x0, 0, x1, self.h, outline="",
                                  fill=lerp_color("#2a1d7a", "#0a5a85", i / 59), tags="bg")
        self.title_id = self.create_text(32, self.h / 2 - 16, anchor="w", fill="white",
                                         font=FONT_H1, text="", tags="txt")
        self.create_text(32, self.h / 2 + 22, anchor="w", fill="#cfd8ff", font=FONT,
                         text=self.sub_s, tags="txt")
        self.clock_id = self.create_text(self.w - 28, 26, anchor="e", fill="#cfd8ff",
                                         font=FONT_S, text="", tags="txt")
        if not self.pts:
            self.pts = [[random.random() * self.w, random.random() * self.h,
                         random.uniform(-.5, .5), random.uniform(-.4, .4)] for _ in range(38)]

    def _loop(self):
        try:
            if self.w > 10:
                self.delete("fx")
                now = time.time()
                for p in self.pts:
                    p[0] += p[2]
                    p[1] += p[3]
                    if p[0] < 0 or p[0] > self.w:
                        p[2] *= -1
                    if p[1] < 0 or p[1] > self.h:
                        p[3] *= -1
                for i, a in enumerate(self.pts):
                    for b in self.pts[i + 1:]:
                        d = math.hypot(a[0] - b[0], a[1] - b[1])
                        if d < 95:
                            self.create_line(a[0], a[1], b[0], b[1], tags="fx",
                                             fill=lerp_color("#5b6cff", "#1a2a7a", d / 95))
                for p in self.pts:
                    self.create_oval(p[0] - 2, p[1] - 2, p[0] + 2, p[1] + 2,
                                     fill="#9fb4ff", outline="", tags="fx")
                ox = self.w * (0.5 + 0.4 * math.sin(now * 0.6))  # glowing orb
                for r, c in ((70, "#2c3d9a"), (45, "#3b52c9"), (22, "#6f86ff")):
                    self.create_oval(ox - r, self.h / 2 - r, ox + r, self.h / 2 + r,
                                     outline="", fill=c, tags="fx", stipple="gray25")
                self.tag_raise("fx", "bg")
                self.tag_raise("txt")
                n = int((now - self.t0) * 26)
                cursor = "▌" if int(now * 2) % 2 == 0 else " "
                self.itemconfig(self.title_id,
                                text=self.title_s[:n] + (cursor if n < len(self.title_s) + 12 else ""))
                self.itemconfig(self.clock_id,
                                text=datetime.now().strftime("%A, %d %b %Y  •  %I:%M:%S %p"))
            self.after(33, self._loop)
        except tk.TclError:
            pass


class PulseLogo(tk.Canvas):
    def __init__(self, parent):
        super().__init__(parent, width=64, height=64, bg=PANEL, highlightthickness=0)
        self.after(30, self._loop)

    def _loop(self):
        try:
            self.delete("all")
            t = time.time()
            for i in range(3):
                ph = (t * 0.8 + i / 3) % 1
                r = 14 + 18 * ph
                self.create_oval(32 - r, 32 - r, 32 + r, 32 + r,
                                 outline=lerp_color(ACCENT2, PANEL, ph), width=2)
            self.create_oval(18, 18, 46, 46, fill=ACCENT, outline="")
            self.create_text(32, 32, text="K", fill="white", font=("Segoe UI", 14, "bold"))
            self.after(33, self._loop)
        except tk.TclError:
            pass


class StatCard(tk.Frame):
    def __init__(self, parent, title, value, fmt, color, delay=0):
        super().__init__(parent, bg=PANEL, highlightthickness=1,
                         highlightbackground=PANEL2, padx=18, pady=14)
        self.color, self.cur, self._gen = color, PANEL2, 0
        tk.Frame(self, bg=color, height=3).pack(fill="x", pady=(0, 10))
        tk.Label(self, text=title.upper(), bg=PANEL, fg=MUTED, font=FONT_S).pack(anchor="w")
        self.val = tk.Label(self, text=fmt.format(0), bg=PANEL, fg=TEXT, font=FONT_BIG)
        self.val.pack(anchor="w", pady=(4, 0))
        animate_number(self.val, 0, value, fmt, 1.2, delay)
        self.bind("<Enter>", lambda e: self._glow(self.color))
        self.bind("<Leave>", lambda e: (not inside(self)) and self._glow(PANEL2))
        for w in self.winfo_children():
            w.bind("<Enter>", lambda e: self._glow(self.color))
            w.bind("<Leave>", lambda e: (not inside(self)) and self._glow(PANEL2))

    def _glow(self, target):
        start, self._gen = self.cur, self._gen + 1
        gen = self._gen

        def step(t):
            if gen != self._gen:
                return
            self.cur = lerp_color(start, target, ease_out(t))
            self.config(highlightbackground=self.cur)

        animate(self, 0.25, step)


class BarChart(tk.Canvas):
    """Gradient bars that grow in with a stagger."""

    def __init__(self, parent, data, height=240, money=False):
        super().__init__(parent, bg=PANEL, height=height, highlightthickness=0)
        self.data, self.money, self.p = data, money, 0.0
        self.bind("<Configure>", lambda e: self.draw(self.p))
        self.after(300, self.play)

    def play(self):
        def step(t):
            self.p = t
            self.draw(t)

        animate(self, 1.3, step)

    def draw(self, t):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 60 or not self.data:
            return
        n, pad, base, top = len(self.data), 30, h - 32, 26
        mx = max(v for _, v, _ in self.data) or 1
        slot = (w - 2 * pad) / n
        bw = min(74, slot * 0.58)
        for g in range(5):
            y = base - (base - top) * g / 4
            self.create_line(pad - 8, y, w - pad + 8, y, fill=PANEL2)
        for i, (lab, val, col) in enumerate(self.data):
            p = ease_out(min(1, max(0, t * 1.6 - i * 0.12)))
            bh = (base - top) * val / mx * p
            x0 = pad + slot * i + (slot - bw) / 2
            x1 = x0 + bw
            dark = lerp_color(col, PANEL, 0.6)
            segs = 14
            for s in range(segs):
                y1 = base - bh * s / segs
                y0 = base - bh * (s + 1) / segs
                c = lerp_color(dark, col, (s + 1) / segs)
                self.create_rectangle(x0, y0, x1, y1 + 0.6, fill=c, outline=c)
            if p > 0.25:
                txt = f"₹{val * p:,.0f}" if self.money else f"{val * p:,.0f}"
                self.create_text((x0 + x1) / 2, base - bh - 12, text=txt, fill=TEXT, font=FONT_S)
            self.create_text((x0 + x1) / 2, base + 16, text=lab, fill=MUTED, font=FONT_S)


# ------------------------------------------------------------------ #
#  Main application
# ------------------------------------------------------------------ #
class App(tk.Tk):
    PAGES = [("Dashboard", "▦  Dashboard"), ("Scanner", "▥  Scanner"),
             ("Inventory", "▤  Inventory"), ("Billing", "▣  Billing"),
             ("Add Product", "✚  Add Product"), ("Customers", "☻  Customers"),
             ("Sales Report", "◔  Sales Report")]

    def __init__(self):
        super().__init__()
        self.title(f"{STORE_NAME} | {STORE_LOCATION[1]}")
        self.geometry("1280x800")
        self.minsize(1140, 720)
        self.configure(bg=BG)
        self.store = KiranaStore()
        self.cart = {}
        self.toasts = []
        self.scan_log = []
        self.pending_barcode = ""
        self.current = None
        self.page = None
        self.nav = {}
        self._style()
        self._shell()
        self.bind("<F2>", lambda e: self.show("Scanner"))
        self.bind("<F3>", lambda e: self.show("Billing"))
        self.show("Dashboard")
        self._tick_clock()
        self.after(1000, lambda: self.toast(self.store.note or "Ready", "info"))
        self.after(1200, self.saved)
        try:
            self.attributes("-alpha", 0.0)
            animate(self, 0.7, lambda t: self.attributes("-alpha", t),
                    done=lambda: self.attributes("-alpha", 1.0))
        except tk.TclError:
            pass

    # ---------- styling ----------
    def _style(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("Treeview", background=PANEL, fieldbackground=PANEL, foreground=TEXT,
                    rowheight=34, borderwidth=0, font=FONT)
        s.configure("Treeview.Heading", background=PANEL2, foreground=MUTED, relief="flat",
                    font=FONT_B, padding=8)
        s.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "white")])
        s.map("Treeview.Heading", background=[("active", PANEL2)])
        s.configure("TCombobox", fieldbackground=FIELD, background=PANEL2, foreground=TEXT,
                    arrowcolor=TEXT, bordercolor=PANEL2, lightcolor=PANEL2, darkcolor=PANEL2,
                    padding=8)
        s.map("TCombobox", fieldbackground=[("readonly", FIELD)],
              foreground=[("readonly", TEXT)], selectbackground=[("readonly", FIELD)],
              selectforeground=[("readonly", TEXT)])
        s.configure("Vertical.TScrollbar", background=PANEL2, troughcolor=PANEL,
                    bordercolor=PANEL, arrowcolor=MUTED)
        self.option_add("*TCombobox*Listbox.background", FIELD)
        self.option_add("*TCombobox*Listbox.foreground", TEXT)
        self.option_add("*TCombobox*Listbox.selectBackground", ACCENT)
        self.option_add("*TCombobox*Listbox.font", FONT)

    # ---------- shell ----------
    def _shell(self):
        side = tk.Frame(self, bg=PANEL, width=240)
        side.pack(side="left", fill="y")
        side.pack_propagate(False)
        PulseLogo(side).pack(pady=(18, 4))
        tk.Label(side, text=STORE_NAME, bg=PANEL, fg=TEXT, font=("Segoe UI", 13, "bold")).pack()
        tk.Label(side, text=f"{STORE_LOCATION[1]}, {STORE_LOCATION[2]}", bg=PANEL,
                 fg=MUTED, font=FONT_S).pack(pady=(0, 16))
        for i, (key, label) in enumerate(self.PAGES):  # cascading entrance
            item = NavItem(side, label, lambda k=key: self.show(k))
            self.nav[key] = item
            self.after(250 + i * 90, lambda it=item: it.pack(fill="x", pady=1))
        self.clock = tk.Label(side, text="", bg=PANEL, fg=MUTED, font=FONT_S)
        self.clock.pack(side="bottom", pady=(6, 14))
        self.sync = tk.Label(side, text="●  Excel: ready", bg=PANEL, fg=MUTED, font=FONT_S)
        self.sync.pack(side="bottom")
        self.dot = tk.Label(side, text="●  System online", bg=PANEL, fg=GOOD, font=FONT_S)
        self.dot.pack(side="bottom")
        self.content = tk.Frame(self, bg=BG)
        self.content.pack(side="left", fill="both", expand=True)

    def _tick_clock(self):
        self.clock.config(text=datetime.now().strftime("%I:%M:%S %p"))
        pulse = (math.sin(time.time() * 3) + 1) / 2
        self.dot.config(fg=lerp_color(PANEL2, GOOD, 0.4 + 0.6 * pulse))
        self.after(200, self._tick_clock)

    def saved(self):
        """Call after a store change. Shows the Excel sync state; True if saved OK."""
        if self.store.error:
            self.sync.config(text="●  Excel save FAILED", fg=BAD)
            self.toast(self.store.error, "err")
            return False
        self.sync.config(text=f"●  Saved to Excel {datetime.now():%H:%M:%S}", fg=GOOD)
        return True

    # ---------- navigation with slide transition ----------
    def show(self, name, force=False):
        if name == self.current and not force:
            return
        self.current = name
        for k, item in self.nav.items():
            item.set_active(k == name)
        new = tk.Frame(self.content, bg=BG, padx=30, pady=22)
        old, self.page = self.page, new
        builder = {"Dashboard": self.page_dashboard, "Scanner": self.page_scanner,
                   "Inventory": self.page_inventory, "Billing": self.page_billing,
                   "Add Product": self.page_add_product, "Customers": self.page_customers,
                   "Sales Report": self.page_report}[name]
        builder(new)
        new.place(relx=0.07, rely=0, relwidth=1, relheight=1)
        if old is not None:
            old.destroy()
        animate(new, 0.5, lambda t: new.place_configure(relx=0.07 * (1 - ease_out(t))))

    # ---------- small UI helpers ----------
    def header(self, parent, title, sub):
        tk.Label(parent, text=title, bg=BG, fg=TEXT, font=FONT_H1).pack(anchor="w")
        tk.Label(parent, text=sub, bg=BG, fg=MUTED, font=FONT).pack(anchor="w")

    def panel(self, parent, title):
        outer = tk.Frame(parent, bg=PANEL, padx=20, pady=16)
        tk.Label(outer, text=title, bg=PANEL, fg=TEXT, font=("Segoe UI", 13, "bold")).pack(anchor="w", pady=(0, 10))
        return outer

    def toast(self, msg, kind="info"):
        col = {"ok": GOOD, "err": BAD, "warn": WARN, "info": ACCENT2}[kind]
        f = tk.Frame(self, bg=PANEL2, highlightthickness=1, highlightbackground=col)
        tk.Frame(f, bg=col, width=5).pack(side="left", fill="y")
        tk.Label(f, text=msg, bg=PANEL2, fg=TEXT, font=FONT, padx=14, pady=12,
                 wraplength=300, justify="left").pack(side="left")
        y = 20 + len(self.toasts) * 66
        self.toasts.append(f)
        f.place(relx=1, x=400, y=y, anchor="ne")
        f.lift()
        animate(f, 0.5, lambda t: f.place_configure(x=int(400 - 420 * ease_out(t))))

        def leave():
            def gone():
                if f in self.toasts:
                    self.toasts.remove(f)
                f.destroy()

            animate(f, 0.4, lambda t: f.place_configure(x=int(-20 + 420 * t * t)), done=gone)

        self.after(2800, leave)

    def shake(self, widget):
        animate(widget, 0.45, lambda t: widget.place_configure(
            x=int(14 * (1 - t) * math.sin(t * 6 * math.pi))),
                done=lambda: widget.place_configure(x=0))

    def fill_tree(self, tree, rows, stagger=True):
        """rows = [(values, tags)], inserted one by one for a cascade effect."""
        tree.delete(*tree.get_children())
        tree._gen = getattr(tree, "_gen", 0) + 1
        gen = tree._gen

        def add(i):
            try:
                if gen != tree._gen or i >= len(rows):
                    return
                tree.insert("", "end", values=rows[i][0], tags=rows[i][1])
                tree.after(35, lambda: add(i + 1))
            except tk.TclError:
                pass

        if stagger:
            add(0)
        else:
            for v, t in rows:
                tree.insert("", "end", values=v, tags=t)

    def make_tree(self, parent, cols, widths, height=10):
        wrap = tk.Frame(parent, bg=PANEL)
        tree = ttk.Treeview(wrap, columns=cols, show="headings", height=height)
        for c, w in zip(cols, widths):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w")
        sb = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        tree.tag_configure("low", foreground=BAD)
        tree.tag_configure("warn", foreground=WARN)
        tree.tag_configure("ok", foreground=TEXT)
        return wrap, tree

    def form_card(self, parent, title, fields, btn_text, on_submit, width=400):
        """fields: list of (key, label, kind, options). Returns (wrap, card, widgets)."""
        height = 130 + 69 * len(fields)
        wrap = tk.Frame(parent, bg=BG, width=width, height=height)
        card = tk.Frame(wrap, bg=PANEL, padx=22, pady=20)
        card.place(x=0, y=0, relwidth=1)
        tk.Label(card, text=title, bg=PANEL, fg=TEXT, font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(0, 6))
        widgets = {}
        for key, label, kind, opts in fields:
            tk.Label(card, text=label, bg=PANEL, fg=MUTED, font=FONT_S).pack(anchor="w", pady=(7, 3))
            if kind == "combo":
                w = ttk.Combobox(card, values=opts, state="readonly", font=FONT)
                w.set(opts[0])
                w.pack(fill="x", ipady=4)
            else:
                w = GlowEntry(card)
                w.pack(fill="x")
                w.entry.bind("<Return>", lambda e: on_submit(widgets, card))
            widgets[key] = w
        HoverButton(card, btn_text, lambda: on_submit(widgets, card)).pack(fill="x", pady=(16, 0))
        return wrap, card, widgets

    # ---------- dialogs ----------
    def prompt(self, title, label, initial, on_ok):
        win = tk.Toplevel(self, bg=PANEL)
        win.title(title)
        win.geometry("380x200")
        win.transient(self)
        try:
            win.grab_set()
        except tk.TclError:
            pass
        tk.Label(win, text=label, bg=PANEL, fg=TEXT, font=FONT_B, wraplength=340).pack(pady=(22, 8))
        ge = GlowEntry(win, width=24)
        ge.pack(padx=30, fill="x")
        ge.set(initial)
        win.after(100, ge.focus)

        def ok(_e=None):
            val = ge.get()
            win.destroy()
            on_ok(val)

        ge.entry.bind("<Return>", ok)
        row = tk.Frame(win, bg=PANEL)
        row.pack(pady=18)
        HoverButton(row, "OK", ok, padx=24).pack(side="left", padx=5)
        HoverButton(row, "Cancel", win.destroy, bg=PANEL2, hover=BAD, padx=18).pack(side="left", padx=5)

    def confirm(self, title, message, on_yes):
        win = tk.Toplevel(self, bg=PANEL)
        win.title(title)
        win.geometry("380x180")
        win.transient(self)
        try:
            win.grab_set()
        except tk.TclError:
            pass
        tk.Label(win, text=message, bg=PANEL, fg=TEXT, font=FONT, wraplength=330).pack(pady=(28, 10))
        row = tk.Frame(win, bg=PANEL)
        row.pack(pady=14)
        HoverButton(row, "Yes, delete", lambda: (win.destroy(), on_yes()), bg=BAD, hover=WARN, padx=18).pack(side="left", padx=5)
        HoverButton(row, "Cancel", win.destroy, bg=PANEL2, padx=18).pack(side="left", padx=5)

    # ---------- shared product actions ----------
    def add_to_cart(self, it, n=1):
        if it.is_expired():
            self.toast(f"{it.name} is expired. Cannot sell.", "err")
            return False
        want = self.cart.get(it.product_id, 0) + n
        if want > it.stock:
            self.toast(f"Only {it.stock} of {it.name} in stock.", "err")
            return False
        self.cart[it.product_id] = want
        self.toast(f"Added {n} × {it.name}", "ok")
        return True

    def do_restock(self, item, after=None):
        def ok(val):
            try:
                q = int(val)
                self.store.restock(item, q)
            except ValueError as err:
                self.toast("Enter a whole number." if "invalid literal" in str(err) else str(err), "err")
                return
            self.toast(f"+{q} {item.name}. Stock is now {item.stock}.", "ok")
            self.saved()
            if after:
                after()

        self.prompt("Restock", f"Units to add to {item.name}", "10", ok)

    def do_price(self, item, after=None):
        def ok(val):
            try:
                self.store.set_price(item, float(val))
            except ValueError as err:
                self.toast("Enter a valid price." if "could not convert" in str(err) else str(err), "err")
                return
            self.toast(f"{item.name} is now ₹{item.price:,.2f}", "ok")
            self.saved()
            if after:
                after()

        self.prompt("Edit price", f"New price for {item.name} (₹)", f"{item.price:g}", ok)

    def save_barcode(self, item, path=None):
        if path is None:
            path = filedialog.asksaveasfilename(
                parent=self, defaultextension=".png", filetypes=[("PNG image", "*.png")],
                initialfile=f"BARCODE_{item.product_id}_{safe_name(item.name)}.png")
            if not path:
                return False
        try:
            barcode_photo(item.barcode).write(path, format="png")
        except (tk.TclError, OSError, ValueError) as err:
            self.toast(f"Could not save barcode: {err}", "err")
            return False
        return True

    def export_all_barcodes(self):
        folder = filedialog.askdirectory(parent=self, title="Choose a folder for all barcode labels")
        if not folder:
            return
        saved = sum(1 for it in self.store.inventory
                    if self.save_barcode(it, os.path.join(folder, f"BARCODE_{it.product_id}_{safe_name(it.name)}.png")))
        self.toast(f"Saved {saved} barcode(s) to your folder.", "ok" if saved else "err")

    def barcode_popup(self, item):
        win = tk.Toplevel(self, bg=PANEL)
        win.title(f"Barcode - {item.name}")
        win.geometry("440x420")
        win.transient(self)
        tk.Label(win, text=item.name, bg=PANEL, fg=TEXT, font=("Segoe UI", 15, "bold"), wraplength=400).pack(pady=(20, 2))
        tk.Label(win, text=f"ID {item.product_id}  •  {item.category}  •  ₹{item.price:,.0f}",
                 bg=PANEL, fg=MUTED, font=FONT).pack()
        view = BarcodeView(win, 380, 150, bg=PANEL)
        view.pack(pady=16)
        view.set_code(item.barcode)
        view.bind("<Button-1>", lambda e: view.play())
        tk.Label(win, text="Print this label and stick it on the product. Click the barcode to replay the scan.",
                 bg=PANEL, fg=MUTED, font=FONT_S, wraplength=380, justify="center").pack(padx=20)

        def copy():
            self.clipboard_clear()
            self.clipboard_append(item.barcode)
            self.toast("Barcode text copied.", "info")

        def save():
            if self.save_barcode(item):
                self.toast(f"Barcode saved for {item.name}.", "ok")

        row = tk.Frame(win, bg=PANEL)
        row.pack(pady=18)
        HoverButton(row, "Save PNG", save).pack(side="left", padx=4)
        HoverButton(row, "Copy code", copy, bg=PANEL2).pack(side="left", padx=4)
        HoverButton(row, "Close", win.destroy, bg=PANEL2, hover=BAD).pack(side="left", padx=4)

    # ================================================================== #
    #  PAGES
    # ================================================================== #
    def page_dashboard(self, p):
        st = self.store
        Hero(p, f"Welcome to {STORE_NAME}", ", ".join(STORE_LOCATION)).pack(fill="x")
        row = tk.Frame(p, bg=BG)
        row.pack(fill="x", pady=16)
        cards = [("Today's sales", st.today_total(), "₹{:,.0f}", ACCENT),
                 ("Total sales", sum(s["total"] for s in st.sales_history), "₹{:,.0f}", ACCENT2),
                 ("Products", len(st.inventory), "{:,.0f}", GOOD),
                 ("Customers", len(st.customers), "{:,.0f}", WARN)]
        for i, (t, v, f, c) in enumerate(cards):
            row.columnconfigure(i, weight=1, uniform="c")
            StatCard(row, t, v, f, c, delay=i * 150).grid(row=0, column=i, sticky="nsew",
                                                           padx=(0 if i == 0 else 7, 0 if i == 3 else 7))
        bottom = tk.Frame(p, bg=BG)
        bottom.pack(fill="both", expand=True)
        bottom.columnconfigure(0, weight=3)
        bottom.columnconfigure(1, weight=2)
        bottom.rowconfigure(0, weight=1)
        left = self.panel(bottom, "Stock by category")
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        data = [(c.split()[0], v, CAT_COLORS[i]) for i, (c, v) in enumerate(st.category_stock())]
        BarChart(left, data).pack(fill="both", expand=True)
        right = self.panel(bottom, "Alerts: low stock & expiry")
        right.grid(row=0, column=1, sticky="nsew")
        alerts = st.alerts()
        if not alerts:
            tk.Label(right, text="✔  Everything is well stocked and fresh", bg=PANEL, fg=GOOD, font=FONT).pack(anchor="w", pady=10)
        for i, (item, text, tag) in enumerate(alerts[:6]):
            r = tk.Frame(right, bg=PANEL2, padx=12, pady=7)
            tk.Label(r, text=item.name, bg=PANEL2, fg=TEXT, font=FONT).pack(side="left")
            tk.Label(r, text=f"{text} ({item.stock})", bg=TAG_COLORS[tag], fg="white" if tag == "low" else "#2b1a00",
                     font=FONT_S, padx=8, pady=2).pack(side="right")
            self.after(500 + i * 180, lambda r=r: r.pack(fill="x", pady=3))
        if len(alerts) > 6:
            tk.Label(right, text=f"+ {len(alerts) - 6} more in Inventory", bg=PANEL, fg=MUTED, font=FONT_S).pack(anchor="w")

    # ------------------------------------------------------------------ #
    def page_scanner(self, p):
        st = self.store
        self.header(p, "Barcode Scanner", "Scan a product barcode to see its details instantly  (shortcut: F2)")
        body = tk.Frame(p, bg=BG)
        body.pack(fill="both", expand=True, pady=(14, 0))
        body.columnconfigure(0, weight=2, uniform="s")
        body.columnconfigure(1, weight=3, uniform="s")
        body.rowconfigure(0, weight=1)

        # ----- left: scan box + history -----
        left = self.panel(body, "Scan here")
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        scan = GlowEntry(left, width=26, font=("Consolas", 14))
        scan.pack(fill="x")
        tk.Label(left, text="Click the box, then scan. USB / Bluetooth scanners type the code and press Enter. "
                            "You can also type a code by hand.", bg=PANEL, fg=MUTED, font=FONT_S,
                 wraplength=300, justify="left").pack(anchor="w", pady=(8, 10))
        sim_row = tk.Frame(left, bg=PANEL)
        sim_row.pack(fill="x", pady=(0, 10))
        sim = ttk.Combobox(sim_row, values=[f"{i.barcode} · {i.name}" for i in st.inventory],
                           state="readonly", font=FONT_S)
        sim.pack(side="left", fill="x", expand=True, ipady=3)
        tk.Label(left, text="Recent scans", bg=PANEL, fg=MUTED, font=FONT_S).pack(anchor="w")
        wrap, hist = self.make_tree(left, ("Time", "Barcode", "Result"), (70, 110, 130), height=8)
        wrap.pack(fill="both", expand=True, pady=(4, 0))

        # ----- right: details -----
        right = self.panel(body, "Product details")
        right.grid(row=0, column=1, sticky="nsew")
        detail = tk.Frame(right, bg=PANEL)
        detail.pack(fill="both", expand=True)

        def clear_detail():
            for c in detail.winfo_children():
                c.destroy()

        def placeholder():
            clear_detail()
            tk.Label(detail, text="▥\n\nWaiting for a scan…", bg=PANEL, fg=MUTED,
                     font=("Segoe UI", 16)).pack(expand=True)

        def refresh_hist():
            rows = [((t, c, r), ("ok" if r != "Not found" else "low",)) for t, c, r in reversed(self.scan_log[-30:])]
            self.fill_tree(hist, rows, False)

        def show_details(it):
            clear_detail()
            status, tag = it.status()
            head = tk.Frame(detail, bg=PANEL)
            head.pack(fill="x")
            title = tk.Label(head, text=it.name, bg=PANEL, fg=TEXT, font=("Segoe UI", 18, "bold"))
            title.pack(side="left")
            tk.Label(head, text=status, bg=TAG_COLORS[tag], fg="#06281c" if tag == "ok" else "white",
                     font=FONT_S, padx=10, pady=3).pack(side="right")
            animate(title, 0.5, lambda t: title.config(fg=lerp_color(ACCENT2, TEXT, ease_out(t))))
            bc = BarcodeView(detail, 340, 120, bg=PANEL)
            bc.pack(pady=12)
            bc.set_code(it.barcode)
            grid = tk.Frame(detail, bg=PANEL)
            grid.pack(fill="x")
            sold, revenue = st.sales_of(it)
            d = it.days_to_expiry()
            facts = [("Product ID", it.product_id), ("Category", it.category),
                     ("Price", f"₹{it.price:,.2f}"), ("In stock", f"{it.stock} units"),
                     ("Reorder level", it.reorder),
                     ("Expiry", "—" if d is None else f"{expiry_of(it)}  ({d} days)"),
                     ("Units sold", sold), ("Revenue", f"₹{revenue:,.2f}")]
            for i, (k, v) in enumerate(facts):
                r, c = divmod(i, 2)
                cell = tk.Frame(grid, bg=PANEL2, padx=12, pady=7)
                cell.grid(row=r, column=c, sticky="nsew", padx=4, pady=3)
                tk.Label(cell, text=k.upper(), bg=PANEL2, fg=MUTED, font=FONT_S).pack(anchor="w")
                tk.Label(cell, text=str(v), bg=PANEL2, fg=TEXT, font=FONT_B).pack(anchor="w")
            grid.columnconfigure(0, weight=1, uniform="f")
            grid.columnconfigure(1, weight=1, uniform="f")
            btns = tk.Frame(detail, bg=PANEL)
            btns.pack(fill="x", pady=(12, 0))
            HoverButton(btns, "Add to bill", lambda: self.add_to_cart(it), padx=14).pack(side="left")
            HoverButton(btns, "Restock", lambda: self.do_restock(it, lambda: show_details(it)),
                        bg=PANEL2, padx=14).pack(side="left", padx=6)
            HoverButton(btns, "Edit price", lambda: self.do_price(it, lambda: show_details(it)),
                        bg=PANEL2, padx=14).pack(side="left")
            HoverButton(btns, "Label", lambda: self.barcode_popup(it), bg=PANEL2, padx=14).pack(side="left", padx=6)

        def show_missing(code):
            clear_detail()
            tk.Label(detail, text="✖", bg=PANEL, fg=BAD, font=("Segoe UI", 40)).pack(pady=(40, 0))
            tk.Label(detail, text="No product with this barcode", bg=PANEL, fg=TEXT,
                     font=("Segoe UI", 15, "bold")).pack()
            tk.Label(detail, text=code, bg=PANEL, fg=MUTED, font=("Consolas", 13)).pack(pady=6)

            def go():
                self.pending_barcode = code
                self.show("Add Product", force=True)

            HoverButton(detail, "Add it as a new product", go).pack(pady=16)

        def do_scan(code):
            code = code.strip()
            if not code:
                return
            it = st.find_by_barcode(code)
            self.scan_log.append((datetime.now().strftime("%H:%M:%S"), code, it.name if it else "Not found"))
            refresh_hist()
            if it:
                show_details(it)
                self.toast(f"Scanned: {it.name}", "ok")
            else:
                show_missing(code)
                self.toast(f"Unknown barcode {code}", "err")

        def on_enter(_e=None):
            code = scan.get()
            scan.clear()
            do_scan(code)
            scan.focus()
            return "break"

        def simulate():
            if sim.get():
                do_scan(sim.get().split(" · ")[0])

        HoverButton(sim_row, "Simulate", simulate, bg=PANEL2, padx=12, pady=5, font=FONT_S).pack(side="left", padx=(8, 0))
        scan.entry.bind("<Return>", on_enter)
        placeholder()
        refresh_hist()
        self.after(200, scan.focus)

    # ------------------------------------------------------------------ #
    def page_inventory(self, p):
        st = self.store
        self.header(p, "Inventory", "Search by name, barcode or category. Select a row to manage it.")
        bar = tk.Frame(p, bg=BG)
        bar.pack(fill="x", pady=(14, 10))
        tk.Label(bar, text="Search", bg=BG, fg=MUTED, font=FONT).pack(side="left", padx=(0, 10))
        ge = GlowEntry(bar, width=36)
        ge.pack(side="left")
        count = tk.Label(bar, text="", bg=BG, fg=MUTED, font=FONT)
        count.pack(side="right")
        wrap, tree = self.make_tree(p, ("ID", "Barcode", "Product", "Category", "Price", "Stock", "Expiry", "Status"),
                                    (45, 110, 220, 110, 80, 60, 100, 130), height=12)
        wrap.pack(fill="both", expand=True)

        def refresh(stagger=False):
            items = st.search(ge.get())
            rows = []
            for it in items:
                text, tag = it.status()
                rows.append(((it.product_id, it.barcode, it.name, it.category, f"₹{it.price:,.0f}",
                              it.stock, expiry_of(it) or "—", text), (tag,)))
            self.fill_tree(tree, rows, stagger)
            count.config(text=f"{len(items)} item(s)")

        def chosen():
            sel = tree.selection()
            if not sel:
                self.toast("Select a product row first.", "warn")
                return None
            return st.find_product(int(tree.item(sel[0])["values"][0]))

        def delete():
            it = chosen()
            if it:
                def yes():
                    self.cart.pop(it.product_id, None)
                    st.delete_product(it)
                    self.toast(f"{it.name} deleted.", "warn")
                    self.saved()
                    refresh()

                self.confirm("Delete product", f"Delete {it.name} from inventory? This cannot be undone.", yes)

        row = tk.Frame(p, bg=BG)
        row.pack(fill="x", pady=(12, 0))
        acts = [("Restock", lambda: (lambda it: it and self.do_restock(it, refresh))(chosen()), PANEL2, ACCENT),
                ("Edit price", lambda: (lambda it: it and self.do_price(it, refresh))(chosen()), PANEL2, ACCENT),
                ("View barcode", lambda: (lambda it: it and self.barcode_popup(it))(chosen()), PANEL2, ACCENT2),
                ("Delete", delete, PANEL2, BAD)]
        for text, cmd, bgc, hv in acts:
            HoverButton(row, text, cmd, bg=bgc, hover=hv, padx=16, pady=8).pack(side="left", padx=(0, 8))
        HoverButton(row, "Export all barcodes", self.export_all_barcodes, bg=PANEL2, padx=16, pady=8).pack(side="right")
        ge.entry.bind("<KeyRelease>", lambda e: refresh(False))
        refresh(True)

    # ------------------------------------------------------------------ #
    def page_billing(self, p):
        st = self.store
        self.header(p, "Billing", "Scan items straight into the bill  (shortcut: F3)")
        body = tk.Frame(p, bg=BG)
        body.pack(fill="both", expand=True, pady=(14, 0))
        body.columnconfigure(0, weight=2, uniform="b")
        body.columnconfigure(1, weight=3, uniform="b")
        body.rowconfigure(0, weight=1)

        # ----- left: add item -----
        left = self.panel(body, "Add item")
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        tk.Label(left, text="Scan barcode", bg=PANEL, fg=MUTED, font=FONT_S).pack(anchor="w", pady=(0, 3))
        scan = GlowEntry(left, width=24, font=("Consolas", 13))
        scan.pack(fill="x")
        tk.Label(left, text="or choose manually", bg=PANEL, fg=MUTED, font=FONT_S).pack(anchor="w", pady=(12, 3))
        names = [f"{i.product_id} · {i.name}" for i in st.inventory]
        combo = ttk.Combobox(left, values=names, state="readonly", font=FONT)
        combo.pack(fill="x", ipady=4)
        info = tk.Label(left, text="Select a product to see price and stock", bg=PANEL, fg=MUTED,
                        font=FONT, justify="left", anchor="w", wraplength=300)
        info.pack(fill="x", pady=10)
        qty = {"v": 1}
        qrow = tk.Frame(left, bg=PANEL)
        qrow.pack(pady=4)
        qlbl = tk.Label(qrow, text="1", bg=PANEL, fg=TEXT, font=("Segoe UI", 22, "bold"), width=4)

        def set_qty(v):
            qty["v"] = max(1, v)
            qlbl.config(text=str(qty["v"]))
            animate(qlbl, 0.25, lambda t: qlbl.config(fg=lerp_color(ACCENT2, TEXT, ease_out(t))))

        HoverButton(qrow, "−", lambda: set_qty(qty["v"] - 1), bg=PANEL2, padx=16, pady=6).pack(side="left")
        qlbl.pack(side="left", padx=6)
        HoverButton(qrow, "+", lambda: set_qty(qty["v"] + 1), bg=PANEL2, padx=16, pady=6).pack(side="left")

        def selected():
            if not combo.get():
                return None
            return st.find_product(int(combo.get().split(" · ")[0]))

        def on_select(_e=None):
            it = selected()
            if it:
                text, tag = it.status()
                extra = f"\nExpires: {expiry_of(it)}" if expiry_of(it) else ""
                info.config(text=f"₹{it.price:,.0f} each   •   {it.stock} in stock   •   {text}{extra}",
                            fg=TAG_COLORS[tag])

        combo.bind("<<ComboboxSelected>>", on_select)

        def add_selected():
            it = selected()
            if not it:
                self.toast("Pick a product first.", "warn")
                return
            if self.add_to_cart(it, qty["v"]):
                set_qty(1)
                refresh_cart()

        HoverButton(left, "Add to bill  →", add_selected).pack(fill="x", pady=(14, 0))

        def on_scan(_e=None):
            code = scan.get()
            scan.clear()
            if code:
                it = st.find_by_barcode(code)
                if not it:
                    self.toast(f"No product with barcode {code}.", "err")
                elif self.add_to_cart(it, qty["v"]):
                    combo.set(f"{it.product_id} · {it.name}")
                    on_select()
                    set_qty(1)
                    refresh_cart()
            scan.focus()
            return "break"

        scan.entry.bind("<Return>", on_scan)

        # ----- right: cart -----
        right = self.panel(body, "Current bill")
        right.grid(row=0, column=1, sticky="nsew")
        wrap, tree = self.make_tree(right, ("Product", "Qty", "Amount"), (230, 60, 110), height=6)
        wrap.pack(fill="both", expand=True)
        tot_frame = tk.Frame(right, bg=PANEL)
        tot_frame.pack(fill="x", pady=(12, 6))
        lbls = {}
        for r, (k, t, big) in enumerate((("sub", "Subtotal", 0), ("disc", "Discount (5% ≥ ₹500)", 0),
                                         ("gst", "GST (5%)", 0), ("total", "TOTAL", 1))):
            tk.Label(tot_frame, text=t, bg=PANEL, fg=TEXT if big else MUTED,
                     font=FONT_B if big else FONT).grid(row=r, column=0, sticky="w", pady=2)
            lbls[k] = tk.Label(tot_frame, text="₹0.00", bg=PANEL, fg=ACCENT2 if big else TEXT,
                               font=("Segoe UI", 18, "bold") if big else FONT)
            lbls[k].grid(row=r, column=1, sticky="e")
            lbls[k]._v = 0.0
        tot_frame.columnconfigure(1, weight=1)
        crow = tk.Frame(right, bg=PANEL)
        crow.pack(fill="x", pady=6)
        tk.Label(crow, text="Customer ID", bg=PANEL, fg=MUTED, font=FONT).pack(side="left", padx=(0, 8))
        cust = GlowEntry(crow, width=10)
        cust.pack(side="left")
        pay = ttk.Combobox(crow, values=PAYMENT_MODES, state="readonly", font=FONT, width=7)
        pay.set(PAYMENT_MODES[0])
        pay.pack(side="right", ipady=2)
        tk.Label(crow, text="Pay by", bg=PANEL, fg=MUTED, font=FONT).pack(side="right", padx=(0, 8))
        btns = tk.Frame(right, bg=PANEL)
        btns.pack(fill="x", pady=(8, 0))

        def cart_pairs():
            pairs = []
            for pid, q in list(self.cart.items()):
                pr = st.find_product(pid)
                if pr is None:
                    self.cart.pop(pid, None)
                else:
                    pairs.append((pr, q))
            return pairs

        def refresh_cart():
            pairs = cart_pairs()
            self.fill_tree(tree, [((pr.name, q, f"₹{pr.price * q:,.2f}"), ("ok",)) for pr, q in pairs], False)
            vals = dict(zip(("sub", "disc", "gst", "total"), st.totals(pairs)))
            for k, lab in lbls.items():
                animate_number(lab, lab._v, vals[k], "₹{:,.2f}", 0.6)
                lab._v = vals[k]

        def remove_sel():
            for sel in tree.selection():
                name = tree.item(sel)["values"][0]
                for pr in st.inventory:
                    if pr.name == name:
                        self.cart.pop(pr.product_id, None)
            refresh_cart()

        def clear_cart():
            self.cart.clear()
            refresh_cart()

        def checkout():
            pairs = cart_pairs()
            if not pairs:
                self.toast("Cart is empty. Scan or add items first.", "warn")
                return
            cid = cust.get()
            if cid and cid not in st.customers:
                self.toast(f"Customer {cid} not found. Bill saved without points.", "warn")
                cid = ""
            try:
                sale = st.checkout(pairs, cid, pay.get())
            except ValueError as err:
                self.toast(str(err), "err")
                return
            self.cart.clear()
            cust.clear()
            refresh_cart()
            on_select()
            self.toast(f"Bill #{sale['bill_no']} paid  •  ₹{sale['total']:,.2f}", "ok")
            self.saved()
            self.receipt(sale)

        HoverButton(btns, "Remove selected", remove_sel, bg=PANEL2, hover=BAD).pack(side="left")
        HoverButton(btns, "Clear", clear_cart, bg=PANEL2, hover=WARN).pack(side="left", padx=8)
        HoverButton(btns, "Checkout  ✔", checkout, bg=GOOD, hover=ACCENT2, fg="#06281c").pack(side="right")
        refresh_cart()
        self.after(200, scan.focus)

    def receipt(self, sale):
        win = tk.Toplevel(self, bg=PANEL)
        win.title(f"Receipt #{sale['bill_no']}")
        win.geometry("400x580")
        win.transient(self)
        txt = tk.Text(win, bg=FIELD, fg=TEXT, font=MONO, relief="flat", bd=0, padx=18, pady=16, wrap="none")
        txt.pack(fill="both", expand=True, padx=16, pady=(16, 8))
        txt.tag_configure("c", justify="center", foreground=ACCENT2, font=("Consolas", 13, "bold"))
        txt.tag_configure("m", foreground=MUTED)
        txt.tag_configure("t", foreground=GOOD, font=("Consolas", 14, "bold"))
        W = 38
        lines = [(STORE_NAME.center(W), "c"), (", ".join(STORE_LOCATION[:2]).center(W), "m"),
                 (f"Bill #{sale['bill_no']}  {sale['time']:%d-%m-%Y %H:%M}".center(W), "m"), ("-" * W, "m")]
        for n, q, a, _b in sale["lines"]:
            lines.append((f"{n[:22]:<22} x{q:<3}{a:>9.2f}", ""))
        lines += [("-" * W, "m"), (f"{'Subtotal':<26}{sale['subtotal']:>10.2f}", ""),
                  (f"{'Discount':<26}{sale['discount']:>10.2f}", ""),
                  (f"{'GST (5%)':<26}{sale['gst']:>10.2f}", ""),
                  (f"{'TOTAL':<20}{'Rs.' + format(sale['total'], '.2f'):>16}", "t"),
                  (f"Paid by {sale['payment']}", "m")]
        if sale["points"]:
            lines.append((f"+{sale['points']} loyalty points added", "m"))
        lines += [("", ""), ("Thank you! Visit again.".center(W), "c")]

        def type_line(i):
            try:
                if i < len(lines):
                    txt.insert("end", lines[i][0] + "\n", lines[i][1])
                    win.after(90, lambda: type_line(i + 1))
                else:
                    txt.config(state="disabled")
            except tk.TclError:
                pass

        type_line(0)
        HoverButton(win, "Close", win.destroy).pack(pady=(0, 16))

    # ------------------------------------------------------------------ #
    def page_add_product(self, p):
        st = self.store
        self.header(p, "Add Product", "Every product gets a printable barcode. Scan a manufacturer barcode or let us generate one.")
        row = tk.Frame(p, bg=BG)
        row.pack(fill="both", expand=True, pady=(14, 0))
        state = {"job": None, "gal": 0}

        # ---------- form ----------
        def submit(w, card):
            try:
                pid = int(w["id"].get())
                price = float(w["price"].get())
                stock = int(w["stock"].get())
                st.add_product(pid, w["name"].get(), w["cat"].get(), price, stock,
                               w["exp"].get(), w["barcode"].get())
            except ValueError as err:
                msg = str(err)
                if "invalid literal" in msg or "could not convert" in msg:
                    msg = "Enter valid numbers for ID, price and stock."
                elif "does not match format" in msg:
                    msg = "Expiry must be YYYY-MM-DD."
                self.toast(msg, "err")
                self.shake(card)
                return
            self.toast(f"{w['name'].get()} added and saved to Excel.", "ok")
            self.saved()
            for k in ("barcode", "name", "price", "stock", "exp"):
                w[k].clear()
            w["id"].set(max(i.product_id for i in st.inventory) + 1)
            update_preview()
            refresh_gallery(new_id=pid)
            w["barcode"].focus()

        fields = [("id", "Product ID", "entry", None),
                  ("barcode", "Barcode (scan here, or leave blank to auto-generate)", "entry", None),
                  ("name", "Product name", "entry", None),
                  ("cat", "Category", "combo", CATEGORIES), ("price", "Price (₹)", "entry", None),
                  ("stock", "Stock", "entry", None),
                  ("exp", "Expiry date YYYY-MM-DD (optional)", "entry", None)]
        wrap, card, w = self.form_card(row, "New product", fields, "Add to inventory", submit, width=400)
        wrap.pack(side="left", anchor="n")
        w["id"].set(max(i.product_id for i in st.inventory) + 1)

        def barcode_enter(_e):  # a scanner's Enter should move on, not submit
            w["name"].focus()
            return "break"

        w["barcode"].entry.bind("<Return>", barcode_enter)
        if self.pending_barcode:
            w["barcode"].set(self.pending_barcode)
            self.pending_barcode = ""
            self.after(200, w["name"].focus)
        else:
            self.after(200, w["barcode"].focus)

        right = tk.Frame(row, bg=BG)
        right.pack(side="left", fill="both", expand=True, padx=(18, 0))

        # ---------- live preview ----------
        prev_panel = self.panel(right, "Live barcode preview")
        prev_panel.pack(fill="x")
        prow = tk.Frame(prev_panel, bg=PANEL)
        prow.pack(fill="x")
        preview = BarcodeView(prow, 260, 110, bg=PANEL)
        preview.pack(side="left")
        info = tk.Frame(prow, bg=PANEL)
        info.pack(side="left", fill="both", expand=True, padx=(16, 0))
        hint = tk.Label(info, text="", bg=PANEL, fg=MUTED, font=FONT, wraplength=190,
                        justify="left", anchor="w")
        hint.pack(anchor="w")

        def live_code():
            bc = w["barcode"].get()
            if bc:
                return bc
            if w["name"].get():
                try:
                    return default_barcode(int(w["id"].get()))
                except ValueError:
                    return None
            return None

        def update_preview():
            state["job"] = None
            try:
                code = live_code()
                if code is None:
                    preview.set_code(None)
                    hint.config(text="Scan or type a barcode, or enter a name to auto-generate one.", fg=MUTED)
                    return
                preview.set_code(code)
                hint.config(text=f"{code}\n{w['name'].get() or '—'}  •  ₹{w['price'].get() or 0}", fg=TEXT)
            except ValueError as err:
                preview.set_code(None)
                hint.config(text=str(err), fg=BAD)
            except tk.TclError:
                pass

        def schedule(_e=None):
            if state["job"]:
                preview.after_cancel(state["job"])
            state["job"] = preview.after(300, update_preview)

        for k in ("id", "barcode", "name", "price", "stock", "exp"):
            w[k].entry.bind("<KeyRelease>", schedule, add="+")
        w["cat"].bind("<<ComboboxSelected>>", schedule, add="+")
        update_preview()

        # ---------- gallery: one barcode tile per product ----------
        gal_panel = self.panel(right, "Barcode for every product")
        gal_panel.pack(fill="both", expand=True, pady=(12, 0))
        top = tk.Frame(gal_panel, bg=PANEL)
        top.pack(fill="x", pady=(0, 8))
        tk.Label(top, text="Click a tile to enlarge, save or copy it.", bg=PANEL, fg=MUTED,
                 font=FONT_S).pack(side="left")
        HoverButton(top, "Export all PNG", self.export_all_barcodes, bg=PANEL2, padx=12, pady=5,
                    font=FONT_S).pack(side="right")
        gal = tk.Frame(gal_panel, bg=PANEL)
        gal.pack(fill="both", expand=True)
        canvas = tk.Canvas(gal, bg=PANEL, highlightthickness=0, height=200)
        sb = ttk.Scrollbar(gal, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        inner = tk.Frame(canvas, bg=PANEL)
        win_id = canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(win_id, width=e.width))
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        for c in range(2):
            inner.columnconfigure(c, weight=1, uniform="tile")

        def wheel(e):
            try:
                canvas.yview_scroll(-1 if (e.delta > 0 or e.num == 4) else 1, "units")
            except tk.TclError:
                pass

        def bind_wheel(_e):
            canvas.bind_all("<MouseWheel>", wheel)
            canvas.bind_all("<Button-4>", wheel)
            canvas.bind_all("<Button-5>", wheel)

        def unbind_wheel(_e):
            for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                canvas.unbind_all(ev)

        gal.bind("<Enter>", bind_wheel)
        gal.bind("<Leave>", lambda e: (not inside(gal)) and unbind_wheel(e))

        def make_tile(item, idx, is_new, gen):
            if gen != state["gal"]:
                return
            try:
                tile = tk.Frame(inner, bg=PANEL2, padx=8, pady=8, cursor="hand2",
                                highlightthickness=2, highlightbackground=PANEL2)
                view = BarcodeView(tile, 210, 84, bg=PANEL2)
                view.pack()
                nm = item.name if len(item.name) <= 24 else item.name[:23] + "…"
                l1 = tk.Label(tile, text=nm, bg=PANEL2, fg=TEXT, font=FONT_B, cursor="hand2")
                l1.pack(pady=(6, 0))
                l2 = tk.Label(tile, text=f"ID {item.product_id}  •  ₹{item.price:,.0f}", bg=PANEL2,
                              fg=MUTED, font=FONT_S, cursor="hand2")
                l2.pack()
                if is_new:
                    tk.Label(tile, text="NEW", bg=GOOD, fg="#06281c", font=FONT_S, padx=6).pack(pady=(4, 0))
                tile.grid(row=idx // 2, column=idx % 2, padx=5, pady=5, sticky="nsew")
                view.set_code(item.barcode)
                view.config(cursor="hand2")
                cur = {"c": PANEL2, "g": 0}

                def glow(target):
                    start, cur["g"] = cur["c"], cur["g"] + 1
                    g = cur["g"]

                    def step(t):
                        if g == cur["g"]:
                            cur["c"] = lerp_color(start, target, ease_out(t))
                            tile.config(highlightbackground=cur["c"])

                    animate(tile, 0.25, step)

                for wdg in (tile, view, l1, l2):
                    wdg.bind("<Button-1>", lambda e, it=item: self.barcode_popup(it))
                    wdg.bind("<Enter>", lambda e: glow(ACCENT2))
                    wdg.bind("<Leave>", lambda e: (not inside(tile)) and glow(PANEL2))
                if is_new:
                    cur["c"] = GOOD
                    tile.config(highlightbackground=GOOD)
                    self.after(2200, lambda: (not inside(tile)) and glow(PANEL2))
            except tk.TclError:
                pass

        def refresh_gallery(new_id=None):
            state["gal"] += 1
            gen = state["gal"]
            for c in inner.winfo_children():
                c.destroy()
            canvas.yview_moveto(0)
            for idx, item in enumerate(reversed(st.inventory)):  # newest first
                delay = min(idx, 12) * 90
                self.after(delay, lambda it=item, i=idx: make_tile(it, i, it.product_id == new_id, gen))

        refresh_gallery()

    # ------------------------------------------------------------------ #
    def page_customers(self, p):
        st = self.store
        self.header(p, "Customers", "Loyalty members earn 2 points for every ₹100 spent")
        row = tk.Frame(p, bg=BG)
        row.pack(fill="both", expand=True, pady=(14, 0))

        def next_id():
            nums = [int(c[1:]) for c in st.customers if c[1:].isdigit()]
            return f"C{max(nums) + 1}" if nums else "C101"

        def submit(w, card):
            try:
                st.add_customer(w["id"].get(), w["name"].get(), w["phone"].get())
            except ValueError as err:
                self.toast(str(err), "err")
                self.shake(card)
                return
            self.toast(f"Welcome, {w['name'].get()}! {w['id'].get()} added.", "ok")
            self.saved()
            w["name"].clear()
            w["phone"].clear()
            w["id"].set(next_id())
            refresh()

        wrap, card, w = self.form_card(row, "New customer", [("id", "Customer ID", "entry", None),
                                                             ("name", "Name", "entry", None),
                                                             ("phone", "Phone (10 digits)", "entry", None)],
                                       "Add customer", submit, width=380)
        wrap.pack(side="left", anchor="n")
        w["id"].set(next_id())
        right = self.panel(row, "Members")
        right.pack(side="left", fill="both", expand=True, padx=(18, 0))
        wrap2, tree = self.make_tree(right, ("ID", "Name", "Phone", "Points", "Visits", "Spent"),
                                     (60, 140, 110, 60, 60, 90), height=10)
        wrap2.pack(fill="both", expand=True)

        def refresh():
            rows = []
            for c in st.customers.values():
                visits, spent = st.customer_stats(c.customer_id)
                rows.append(((c.customer_id, c.name, c.phone, c.loyalty_points, visits, f"₹{spent:,.0f}"), ("ok",)))
            self.fill_tree(tree, rows, True)

        refresh()

    # ------------------------------------------------------------------ #
    def page_report(self, p):
        st = self.store
        self.header(p, "Sales Report", "Live analytics. Everything is also in the Excel workbook.")
        h = st.sales_history
        total = sum(s["total"] for s in h)
        tools = tk.Frame(p, bg=BG)
        tools.pack(fill="x", pady=(10, 0))

        def open_excel():
            if not (st.save() and open_file(st.path)):
                self.toast(st.error or f"Open this file manually:\n{st.path}", "warn")
            else:
                self.toast("Opening the Excel workbook…", "info")

        def save_copy():
            path = filedialog.asksaveasfilename(
                parent=self, defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")],
                initialfile=f"kirana_backup_{date.today():%Y%m%d}.xlsx")
            if path:
                if st.save(path):
                    self.toast("Backup copy saved.", "ok")
                else:
                    self.toast(st.error, "err")

        HoverButton(tools, "Open Excel file", open_excel, padx=16, pady=7).pack(side="left")
        HoverButton(tools, "Save a backup copy", save_copy, bg=PANEL2, padx=16, pady=7).pack(side="left", padx=8)
        tk.Label(tools, text=st.path, bg=BG, fg=MUTED, font=FONT_S).pack(side="right")
        row = tk.Frame(p, bg=BG)
        row.pack(fill="x", pady=14)
        cards = [("Total sales", total, "₹{:,.2f}", ACCENT), ("Today's sales", st.today_total(), "₹{:,.2f}", ACCENT2),
                 ("Total bills", len(h), "{:,.0f}", GOOD),
                 ("Average bill", total / len(h) if h else 0, "₹{:,.2f}", WARN)]
        for i, (t, v, f, c) in enumerate(cards):
            row.columnconfigure(i, weight=1, uniform="r")
            StatCard(row, t, v, f, c, delay=i * 150).grid(row=0, column=i, sticky="nsew",
                                                           padx=(0 if i == 0 else 7, 0 if i == 3 else 7))
        bottom = tk.Frame(p, bg=BG)
        bottom.pack(fill="both", expand=True)
        bottom.columnconfigure(0, weight=3)
        bottom.columnconfigure(1, weight=2)
        bottom.rowconfigure(0, weight=1)
        left = self.panel(bottom, "Recent bills")
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        if h:
            data = [(f"#{s['bill_no']}", s["total"], CAT_COLORS[i % 5]) for i, s in enumerate(h[-8:])]
            BarChart(left, data, money=True).pack(fill="both", expand=True)
        else:
            lbl = tk.Label(left, text="No sales yet.\nScan items in Billing to watch this chart come alive.",
                           bg=PANEL, fg=MUTED, font=FONT)
            lbl.pack(expand=True)
            animate(lbl, 2.4, lambda t: lbl.config(fg=lerp_color(PANEL2, MUTED, (math.sin(t * 12) + 1) / 2)))
        right = self.panel(bottom, "Top sellers")
        right.grid(row=0, column=1, sticky="nsew")
        wrap, tree = self.make_tree(right, ("Product", "Units", "Revenue"), (170, 60, 90), height=8)
        wrap.pack(fill="both", expand=True)
        self.fill_tree(tree, [((n, u, f"₹{r:,.0f}"), ("ok",)) for n, u, r in st.top_sellers()], True)


def main():
    App().mainloop()


if __name__ == "__main__":
    main()