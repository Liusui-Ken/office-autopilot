"""Merge messy sales exports into one clean, formatted Excel report.

Real exports rarely line up: different column names, a title block above the header, totals rows,
blank lines, "$1,234.50" stored as text, day-first dates from one branch and month-first from
another, the same order exported twice. This module fixes what it safely can, and lists every row
it changed or dropped (with file and row number) so nothing disappears silently.
"""

from __future__ import annotations

import csv
import io
import re
from collections import Counter
from copy import copy
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from io import BytesIO
from pathlib import Path
from typing import BinaryIO

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from .safe import keep_as_text

FIELDS = ["order_id", "date", "customer", "product", "quantity", "unit_price", "region"]
REQUIRED = ["date", "product", "quantity", "unit_price"]
LABELS = {
    "order_id": "Order ID",
    "date": "Date",
    "customer": "Customer",
    "product": "Product",
    "quantity": "Quantity",
    "unit_price": "Unit price",
    "region": "Region",
}

# Header spellings seen in the wild, compared after lower-casing and removing non-letters.
SYNONYMS: dict[str, set[str]] = {
    "order_id": {"orderid", "order", "orderno", "ordernumber", "order#", "invoice", "invoiceno", "id", "ref", "reference", "transactionid"},
    "date": {"date", "orderdate", "purchasedon", "purchasedate", "saledate", "invoicedate", "created", "createdat", "day"},
    "customer": {"customer", "customername", "client", "clientname", "buyer", "account", "company"},
    "product": {"product", "item", "sku", "skuproduct", "productname", "itemname", "description", "article"},
    # Not "amount": in most exports that is money (the line total), and multiplying it by the price
    # inflates revenue with nothing to show it went wrong.
    "quantity": {"qty", "quantity", "units", "unitssold", "pcs", "count"},
    "unit_price": {"unitprice", "price", "priceeach", "unitcost", "rate", "pricecurrency", "price$", "priceusd"},
    "region": {"region", "area", "branch", "store", "channel", "territory", "market", "location"},
}


def _norm(s: object) -> str:
    return re.sub(r"[^a-z#$]", "", str(s).lower())


@dataclass
class Issue:
    source: str
    row: int | None  # row number as the person sees it in Excel/CSV (1-based, including header rows)
    problem: str
    action: str


@dataclass
class SourceInfo:
    name: str
    header_row: int
    mapping: dict[str, str]  # canonical field -> original column name
    rows_read: int = 0
    rows_kept: int = 0
    day_first: bool | None = None
    currencies: set[str] = field(default_factory=set)  # symbols seen in prices or the price header


@dataclass
class ReportResult:
    data: pd.DataFrame
    issues: list[Issue] = field(default_factory=list)
    sources: list[SourceInfo] = field(default_factory=list)

    @property
    def summary(self) -> dict[str, object]:
        d = self.data
        if d.empty:
            return {"revenue": 0.0, "orders": 0, "units": 0, "avg_order": 0.0, "first": None, "last": None, "top_region": None}
        orders = d[["source", "order_id"]].drop_duplicates().shape[0]  # each file numbers its own orders
        by_region = d.groupby("region")["revenue"].sum().sort_values(ascending=False)
        return {
            "revenue": float(d["revenue"].sum()),
            "orders": int(orders),
            "units": int(d["quantity"].sum()),
            "avg_order": float(d["revenue"].sum() / orders) if orders else 0.0,
            "first": d["date"].min().date(),
            "last": d["date"].max().date(),
            "top_region": by_region.index[0] if len(by_region) else None,
        }


# ---------------------------------------------------------------- reading


def _is_excel(name: str) -> bool:
    return name.lower().endswith((".xlsx", ".xlsm", ".xls"))


def _looks_big5(raw: bytes) -> bool:
    """Excel on Traditional Chinese Windows saves CSV as Big5. Western accents ("Crème") can also
    decode as Big5 pairs, but there the byte after an accented letter is a plain letter; in real
    Chinese text most characters' second byte is high (0xA1-0xFE) too."""
    try:
        text = raw.decode("cp950")
    except UnicodeDecodeError:
        return False
    if any("" <= ch <= "" for ch in text):  # user-defined area: not real text
        return False
    pairs = re.findall(rb"[\x81-\xfe][\x40-\x7e\xa1-\xfe]", raw)
    return bool(pairs) and sum(p[1] >= 0xA1 for p in pairs) >= len(pairs) / 3


def _decode(raw: bytes) -> str:
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")  # Excel's "Unicode text"
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        pass
    if _looks_big5(raw):
        return raw.decode("cp950")
    return raw.decode("cp1252", errors="replace")  # Excel's "CSV" on Western Windows


def _read_csv(src: str | Path | BinaryIO) -> pd.DataFrame:
    raw = src.read() if hasattr(src, "read") else Path(src).read_bytes()
    text = _decode(raw) if isinstance(raw, bytes) else raw
    # Decide the separator from the first lines that use one, so a title line ("Sales Q3") on
    # line 1 doesn't decide it. Decimal commas ("10,50") appear only in data rows, so each line
    # votes for the separator it uses most (a comma wins a tie), and the most votes win.
    lines = [ln for ln in text.splitlines()[:20] if any(c in ln for c in ",;\t")]
    votes = Counter(max(",;\t", key=ln.count) for ln in lines)
    sep = votes.most_common(1)[0][0] if votes else ","
    rows = list(csv.reader(io.StringIO(text), delimiter=sep))
    width = max((len(r) for r in rows), default=0)
    return pd.DataFrame([r + [""] * (width - len(r)) for r in rows], dtype=object)


OLD_XLS = "This is the old Excel format (.xls). Open it in Excel, choose File > Save As > Excel Workbook (.xlsx), and use that file."


def read_any(src: str | Path | BinaryIO, name: str | None = None) -> pd.DataFrame:
    """Read a CSV or the first Excel sheet with no header assumptions, everything as text."""
    name = name or str(getattr(src, "name", src))
    if name.lower().endswith(".xls"):
        raise ValueError(OLD_XLS)
    if _is_excel(name):
        return pd.read_excel(src, header=None, dtype=object)
    return _read_csv(src)


def _read_xlsx(src: str | Path | BinaryIO, hidden: list[str] | None = None) -> dict[str, pd.DataFrame]:
    """Every visible sheet (hidden ones are named in `hidden`), cell by cell from row 1, so row numbers match Excel. A money format on a number
    cell ("#,##0.00 €") is the only place its currency shows; those are kept in
    `table.attrs["currencies"]` as {column index: symbols}."""
    wb = load_workbook(src, read_only=True, data_only=True)
    out = {}
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            if hidden is not None:
                hidden.append(ws.title)
            continue
        ws.reset_dimensions()  # some programs write a wrong size into the file
        rows, marks = [], {}
        for r in ws.iter_rows(min_row=1, min_col=1):
            vals = []
            for j, c in enumerate(r):
                if isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                    found = currencies_in_format(c.number_format)
                    if found:
                        marks.setdefault(j, set()).update(found)
                vals.append(c.value)
            rows.append(vals)
        while rows and all(v is None or v == "" for v in rows[-1]):
            rows.pop()
        width = max((len(r) for r in rows), default=0)
        table = pd.DataFrame([r + [None] * (width - len(r)) for r in rows], dtype=object)
        table.attrs["currencies"] = marks
        out[ws.title] = table
    wb.close()
    return out


def unique_names(names: list[str]) -> list[str]:
    """Files with the same name (from different folders) stay apart: 'sales.csv', 'sales.csv (2)'."""
    seen: dict[str, int] = {}
    out = []
    for n in names:
        k = seen[n] = seen.get(n, 0) + 1
        out.append(n if k == 1 else f"{n} ({k})")
    return out


def read_sheets(src: str | Path | BinaryIO, name: str, file_name: str | None = None, hidden: list[str] | None = None) -> list[tuple[str, pd.DataFrame]]:
    """Every sheet with data, as (display name, table). A workbook with one sheet keeps the file name.
    `file_name` is the real name when `name` is a display name like 'sales.xlsx (2)'."""
    kind = (file_name or name).lower()
    if not _is_excel(kind):
        return [(name, _read_csv(src))]
    if kind.endswith(".xls"):
        raise ValueError(OLD_XLS)
    sheets = _read_xlsx(src, hidden)
    filled = [(s, df) for s, df in sheets.items() if not df.dropna(how="all").empty]
    if len(filled) <= 1:
        return [(name, filled[0][1] if filled else next(iter(sheets.values())))]
    return [(f"{name} › {s}", df) for s, df in filled]


def guess_mapping(headers: list[object]) -> dict[str, str]:
    """Match canonical fields to column names. Each column is used at most once."""
    mapping: dict[str, str] = {}
    used: set[str] = set()
    for f in FIELDS:
        for h in headers:
            hs = str(h)
            if hs in used or not hs.strip() or hs == "nan":
                continue
            n = _norm(hs)
            if n in SYNONYMS[f] or n.replace("#", "") in SYNONYMS[f]:
                mapping[f] = hs
                used.add(hs)
                break
    return mapping


def find_header(raw: pd.DataFrame, scan: int = 15) -> int:
    """Index of the header row: the first of the top rows that looks most like column names."""
    best, best_hits = 0, -1
    for i in range(min(scan, len(raw))):
        hits = len(guess_mapping(list(raw.iloc[i].values)))
        if hits > best_hits:
            best, best_hits = i, hits
        if hits >= 4:
            break
    return best


# ---------------------------------------------------------------- value parsing

# Currency marks people type next to amounts: "$", "US$", "C$", "€", "NT$", "USD", "CHF"...
_MONEY_MARKS = re.compile(r"(?i)\b(?:usd|eur|gbp|jpy|twd|chf|cad|aud|nzd|sgd|hkd|cny|rmb|inr|krw|mxn|rub)\b|nt\$|[a-z]{0,2}\$|[€£¥₹₩₽¢]")
_SPACES = re.compile(r"[\s  '’]")  # also 1'234.50 (Swiss) and 1 234,50 (French)
_SCIENTIFIC = re.compile(r"^[-+]?\d+(\.\d+)?[eE][-+]?\d+$")


def _bare(v: object) -> str:
    return _SPACES.sub("", _MONEY_MARKS.sub("", str(v)))


def parse_number(v: object, decimal_comma: bool | None = None) -> float | None:
    """'$1,234.50', '1.234,50 €', '(12)', ' 7 ' -> float. None when it isn't a number.

    Anything else in the cell ("1:30", "2 x 3", "12 CR") makes it not a number, rather than
    quietly dropping characters and reading 130 or 23. `decimal_comma` is the column's convention
    from `detect_decimal_comma`; None falls back to reading each value on its own.
    """
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = _bare(v).replace("−", "-")
    if _SCIENTIFIC.match(s):
        return float(s)
    m = re.fullmatch(r"(\()?([-+])?([\d.,]*\d[\d.,]*)(-)?(\))?", s)
    if not m or bool(m.group(1)) != bool(m.group(5)):
        return None
    neg = bool(m.group(1)) or m.group(2) == "-" or bool(m.group(4))
    s = m.group(3)
    if decimal_comma is True:
        s = s.replace(".", "").replace(",", ".", 1) if s.count(",") <= 1 else ""
    elif decimal_comma is False:
        s = s.replace(",", "")
    elif "," in s and "." in s:
        # Whichever separator comes last is the decimal point.
        s = s.replace(",", "") if s.rfind(".") > s.rfind(",") else s.replace(".", "").replace(",", ".")
    elif "," in s:
        # "1,234" is a thousands separator; "12,5" and "0,125" are decimal commas.
        s = s.replace(",", "") if re.fullmatch(r"[1-9]\d{0,2}(,\d{3})+", s) else s.replace(",", ".")
    elif s.count(".") > 1:
        # "1.234.567" can only be thousands.
        s = s.replace(".", "") if re.fullmatch(r"[1-9]\d{0,2}(\.\d{3})+", s) else ""
    try:
        x = float(s)
    except ValueError:
        return None
    return -x if neg else x


def detect_decimal_comma(values: list[object]) -> bool | None:
    """How a column writes decimals. "12,50" or "0,125" proves a decimal comma, "12.50" or "0.125"
    a decimal point. A column with only "1.299" or "1,299" proves neither; a euro sign after the
    amount ("1.299 €") is then taken as the European convention. None when nothing decides."""
    eu = us = 0
    euro_after = False
    for v in values:
        if not isinstance(v, str):
            continue
        euro_after |= bool(re.search(r"\d\s*(€|eur\b)", v, re.I))
        s = _bare(v).strip("()+-")
        if re.search(r"\d,\d{1,2}$|\d,\d{4,}$|\.\d{3},\d|^0,\d", s):
            eu += 1
        elif re.search(r"\d\.\d{1,2}$|\d\.\d{4,}$|,\d{3}\.\d|^0\.\d", s):
            us += 1
    if eu and not us:
        return True
    if us and not eu:
        return False
    return True if not eu and euro_after else None


def ambiguous_number(v: object) -> bool:
    """"1.299" or "1,299" with nothing else to go on: one thousand two hundred, or one point three?"""
    return isinstance(v, str) and bool(re.fullmatch(r"[1-9]\d{0,2}[.,]\d{3}", _bare(v).strip("()+-")))


_DATE_FORMATS = ["%Y-%m-%d", "%Y/%m/%d", "%d.%m.%Y", "%d %b %Y", "%b %d, %Y", "%d-%b-%Y", "%B %d, %Y", "%d %B %Y", "%d-%b-%y", "%d.%m.%y"]
# A time after the date ("14:30", "2:30 PM", "T14:30:00.000+0000"): the sale's date is the part before it.
_TIME = re.compile(r"(?:[T ]|,\s*)\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*(?:[ap]\.?m\.?)?\s*(?:z|utc|gmt|[+-]\d{2}:?\d{2})?$", re.I)


def detect_day_first(values: list[object]) -> bool | None:
    """For slash dates like 03/07/2026: True if any first part is > 12, False if any second part is."""
    first = second = False
    for v in values:
        m = re.match(r"^\s*(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", str(v))
        if m:
            first |= int(m.group(1)) > 12
            second |= int(m.group(2)) > 12
    if first and not second:
        return True
    if second and not first:
        return False
    return None


def parse_date(v: object, day_first: bool | None) -> date | None:
    if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == "":
        return None
    if isinstance(v, (datetime, pd.Timestamp)):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and 20000 < float(v) < 80000:  # Excel serial day number
        return date(1899, 12, 30) + timedelta(days=int(v))
    s = str(v).strip()
    if re.fullmatch(r"\d{5}(\.0+)?", s) and 20000 < float(s) < 80000:  # the same, saved to CSV as text
        return date(1899, 12, 30) + timedelta(days=int(float(s)))
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", s)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        y = y + 2000 if y < 100 else y
        if day_first is None and a <= 12 and b <= 12:
            day_first = False  # ambiguous everywhere in this file: assume US order, flagged by the caller
        d, mo = (a, b) if day_first else (b, a)
        try:
            return date(y, mo, d)
        except ValueError:
            return None
    s = _TIME.sub("", s).strip()
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


# One name per currency, whichever way it is written. "C$" and "$" are different money.
_CODES = {"usd": "$", "eur": "€", "gbp": "£", "jpy": "¥", "cny": "CN¥", "rmb": "CN¥", "twd": "NT$", "chf": "CHF", "cad": "C$", "aud": "A$", "nzd": "NZ$", "sgd": "S$", "hkd": "HK$", "inr": "₹", "krw": "₩", "mxn": "MX$", "rub": "₽"}
_DOLLARS = {"": "$", "us": "$", "c": "C$", "ca": "C$", "a": "A$", "au": "A$", "nt": "NT$", "hk": "HK$", "s": "S$", "sg": "S$", "nz": "NZ$", "mx": "MX$", "r": "R$"}
_CURRENCY_RE = re.compile(r"\b([a-z]{1,2})\$|(\$)|([€£¥₹₩₽])|\b(" + "|".join(_CODES) + r")\b", re.I)


def currencies_in(v: object) -> set[str]:
    """'$1,129.00' -> {'$'}, '1.234,50 €' -> {'€'}, 'Price (EUR)' -> {'€'}, 'C$12' -> {'C$'}, 'CHF 9' -> {'CHF'}."""
    found = set()
    for prefix, dollar, symbol, code in _CURRENCY_RE.findall(str(v)):
        if prefix or dollar:
            found.add(_DOLLARS.get(prefix.lower(), f"{prefix.upper()}$"))
        else:
            found.add(symbol or _CODES[code.lower()])
    return found


def currencies_in_format(fmt: str | None) -> set[str]:
    """An Excel number format's currency: '#,##0.00 "€"', '[$€-407] #,##0.00' -> {'€'}.
    '[$-409]' is only a language code (used on dates), not a dollar."""
    f = re.sub(r"\[\$([^\]-]*)[^\]]*\]", lambda m: f" {m.group(1)} ", fmt or "")
    f = re.sub(r"\[[^\]]*\]", " ", f)  # colours and conditions: [Red], [>=100]
    return currencies_in(f.replace('"', " ").replace("\\", " "))


def region_from_name(name: str) -> str:
    """'online_store_q3_2026.xlsx' -> 'Online Store': the file name, minus periods and filler words."""
    words = re.split(r"[\s_\-.]+", Path(name).stem)
    keep = [w for w in words if w and not re.fullmatch(r"(q[1-4]|h[12]|\d+|fy\d*|branch|export|sales|report|data|final|v\d+)", w, re.I)]
    return " ".join(keep).title() or "Unknown"


def _text(v: object) -> str:
    """Cell text with spaces tidied and invisible control characters (which Excel refuses) removed."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return re.sub(r"\s+", " ", ILLEGAL_CHARACTERS_RE.sub("", str(v))).strip()


# ---------------------------------------------------------------- cleaning


def clean_source(raw: pd.DataFrame, name: str, mapping: dict[str, str] | None = None, default_region: str | None = None) -> tuple[pd.DataFrame, SourceInfo, list[Issue]]:
    hdr = find_header(raw)
    headers = [ILLEGAL_CHARACTERS_RE.sub("", str(h)) for h in raw.iloc[hdr].values]
    body = raw.iloc[hdr + 1 :].reset_index(drop=True)
    body.columns = headers
    # A mapping chosen for another sheet of the same workbook may name columns this one lacks.
    if not mapping or not all(c in headers for c in mapping.values()):
        mapping = guess_mapping(headers)
    mapping = dict(mapping)
    info = SourceInfo(name=name, header_row=hdr + 1, mapping=mapping)
    issues: list[Issue] = []

    missing = [f for f in REQUIRED if f not in mapping]
    if missing:
        issues.append(Issue(name, None, f"No column found for {', '.join(LABELS[f] for f in missing)}", "File skipped. Map the columns by hand and run again."))
        return pd.DataFrame(columns=FIELDS + ["source", "source_row"]), info, issues

    # Each column read once: building a missing column again for every row made big files take minutes.
    columns = {f: body[mapping[f]] if f in mapping else pd.Series([None] * len(body), dtype=object) for f in FIELDS}
    col = columns.__getitem__
    info.currencies = currencies_in(mapping["unit_price"]).union(*(currencies_in(v) for v in col("unit_price").values if isinstance(v, str)))
    # Also a money format on the price cells in Excel, and a separate "Currency" column (USD, EUR...).
    info.currencies |= raw.attrs.get("currencies", {}).get(headers.index(mapping["unit_price"]), set())
    for h in headers:
        if _norm(h) in {"currency", "curr", "ccy", "currencycode"}:
            info.currencies = info.currencies.union(*(currencies_in(v) for v in body[h].values if _text(v)))
    info.day_first = detect_day_first(list(col("date").values))
    if info.day_first is None and any(re.match(r"^\s*\d{1,2}/\d{1,2}/", str(v)) for v in col("date").values):
        issues.append(Issue(name, None, "Dates like 03/04 could be day-first or month-first", "Read as month/day (US). Check this file's dates."))
    # Blank regions: if every filled-in row of this file says the same thing ("Online"), use that;
    # otherwise fall back to a name taken from the file name ("north_branch_q3" -> "North").
    filled = {_text(v).casefold(): _text(v) for v in col("region").values if _text(v)}
    region_default = default_region or (next(iter(filled.values())) if len(filled) == 1 else region_from_name(name))

    # Each column keeps one convention: "1.299" next to "999,00" is one thousand two hundred.
    dc_qty = detect_decimal_comma(list(col("quantity").values))
    dc_price = detect_decimal_comma(list(col("unit_price").values))
    out = []
    no_region: list[int] = []
    values = {f: list(columns[f].values) for f in FIELDS}
    all_rows = body.values.tolist()
    for i in range(len(body)):
        excel_row = hdr + 2 + i
        cells = {f: values[f][i] for f in FIELDS}
        texts = [_text(v) for v in all_rows[i]]
        if not any(texts):
            continue  # blank line: dropped quietly, nothing to report
        info.rows_read += 1
        # A cell that is exactly "Total" / "Subtotal" / "Grand total" marks a totals line, not a sale.
        if any(re.fullmatch(r"(grand |sub)?totals?:?", t, re.I) for t in texts):
            issues.append(Issue(name, excel_row, "Totals row", "Dropped (the report calculates its own totals)."))
            continue
        d = parse_date(cells["date"], info.day_first)
        qty = parse_number(cells["quantity"], dc_qty)
        price = parse_number(cells["unit_price"], dc_price)
        product = _text(cells["product"])
        problems = []
        if d is None:
            problems.append(f"unreadable date {_text(cells['date'])!r}" if _text(cells["date"]) else "no date")
        if qty is None:
            problems.append(f"quantity {_text(cells['quantity'])!r} is not a number" if _text(cells["quantity"]) else "no quantity")
        if price is None:
            problems.append(f"price {_text(cells['unit_price'])!r} is not a number" if _text(cells["unit_price"]) else "no price")
        if not product:
            problems.append("no product")
        for f, dc in (("quantity", dc_qty), ("unit_price", dc_price)):
            if dc is None and ambiguous_number(cells[f]):
                problems.append(f"{LABELS[f].lower()} {_text(cells[f])!r} could be read two ways (thousands or decimals)")
        if problems:
            issues.append(Issue(name, excel_row, "; ".join(problems).capitalize(), "Row dropped."))
            continue
        if qty is not None and qty <= 0:
            issues.append(Issue(name, excel_row, f"Quantity {qty:g} is zero or negative (return or correction?)", "Kept as is; check it."))
        region = _text(cells["region"]) or region_default
        if not _text(cells["region"]):
            no_region.append(excel_row)
        out.append(
            {
                "order_id": _text(cells["order_id"]) or f"{Path(name).stem}-{excel_row}",
                "auto_id": not _text(cells["order_id"]),
                "date": pd.Timestamp(d),
                "customer": _text(cells["customer"]) or "(unknown)",
                "product": product,
                "quantity": float(qty),
                "unit_price": float(price),
                "region": region,  # one spelling per region is chosen after all files are merged
                "source": name,
                "source_row": excel_row,
            }
        )
    if no_region:
        shown = ", ".join(map(str, no_region[:12])) + ("…" if len(no_region) > 12 else "")
        issues.append(Issue(name, None, f"No region on {len(no_region)} rows ({shown})", f"Filled with {region_default!r}" + (" (the only region in this file)." if len(filled) == 1 else " from the file name.")))
    df = pd.DataFrame(out, columns=FIELDS + ["auto_id", "source", "source_row"])
    return df, info, issues


def drop_duplicates(data: pd.DataFrame) -> tuple[pd.DataFrame, list[Issue]]:
    """Drop orders that were exported twice, and nothing else.

    - In one file, the same order number means the same order. Its lines that sit together are one
      block; two lattes are two identical lines and both count. A line in a later block that repeats
      a line of an earlier block of the same order was exported twice.
    - Between two files, shared order numbers mean an overlapping export only if most of them hold
      the same sale (date, customer, product, quantity, price). Otherwise each file numbers its own
      orders (two shops' tills both starting at 1001) and everything is kept.
    Rows with no order number get one made from the file name and row, so they only match when the
    same file is added twice.
    """
    # Plain lists, one pass: grouping in pandas took half a minute on 40,000 single-line orders.
    issues: list[Issue] = []
    src, oid, row, auto = (data[c].tolist() for c in ("source", "order_id", "source_row", "auto_id"))
    line = list(zip(data["date"], data["customer"], data["product"], data["quantity"], data["unit_price"]))
    drop: set[int] = set()  # positions

    earlier: dict[tuple, dict[tuple, list[int]]] = {}  # (file, order) -> line -> rows not yet matched
    k = 0
    while k < len(line):
        end = k
        while end < len(line) and src[end] == src[k] and oid[end] == oid[k]:
            end += 1  # one block: the order's lines that sit together
        seen = earlier.setdefault((src[k], oid[k]), {})
        mine: dict[tuple, list[int]] = {}
        for p in range(k, end):
            if seen.get(line[p]):
                issues.append(Issue(src[p], int(row[p]), f"Duplicate of order {oid[p]} (same file, row {seen[line[p]].pop(0)})", "Dropped."))
                drop.add(p)
            else:
                mine.setdefault(line[p], []).append(int(row[p]))
        for ln, rows in mine.items():
            seen.setdefault(ln, []).extend(rows)
        k = end

    orders: dict[str, dict[str, list[int]]] = {}  # file -> order -> positions
    for p in range(len(line)):
        if p not in drop:
            orders.setdefault(src[p], {}).setdefault(oid[p], []).append(p)
    lines = lambda ps: tuple(sorted(line[p] for p in ps))  # noqa: E731
    shown = lambda ids: ", ".join(ids[:5]) + ("…" if len(ids) > 5 else "")  # noqa: E731
    names = list(orders)
    gone: set[tuple[str, str]] = set()
    for j, t in enumerate(names):
        for s in names[:j]:
            shared = [o for o in orders[t] if o in orders[s] and (t, o) not in gone]
            if not shared:
                continue
            same = [o for o in shared if lines(orders[t][o]) == lines(orders[s][o])]
            differ = [o for o in shared if o not in same]
            if len(same) > len(differ):  # an overlapping export: drop the repeats
                for o in same:
                    gone.add((t, o))
                    first = int(row[orders[s][o][0]])
                    for p in orders[t][o]:
                        issues.append(Issue(t, int(row[p]), f"Duplicate of order {o} ({s} row {first})", "Dropped."))
                        drop.add(p)
                if differ:
                    issues.append(Issue(t, None, f"Orders {shown(differ)} are also in {s} but with different lines", "Kept both versions. Check which one is right and delete the other."))
            elif not auto[orders[t][shared[0]][0]]:
                issues.append(Issue(t, None, f"Order numbers {shown(shared)} are also used in {s} for different sales", "Counted as separate orders (each file seems to number its own)."))
    return data.drop(index=data.index[sorted(drop)]).copy(), issues


def build_report(files: list[tuple[str, str | Path | BinaryIO]], mappings: dict[str, dict[str, str]] | None = None) -> ReportResult:
    """Clean and merge files given as (display name, path or file object)."""
    frames, sources, issues = [], [], []
    for (original, src), name in zip(files, unique_names([n for n, _ in files])):
        try:
            hidden: list[str] = []
            sheets = read_sheets(src, name, original, hidden)
        except Exception as e:  # unreadable file: report it, carry on with the rest
            issues.append(Issue(name, None, f"Could not read the file ({e.__class__.__name__}: {e})", "File skipped."))
            continue
        for h in hidden:
            issues.append(Issue(name, None, f"Sheet '{h}' is hidden", "Left out. Unhide it in Excel if it belongs in the report."))
        for label, raw in sheets:
            if raw.dropna(how="all").empty:
                issues.append(Issue(label, None, "The file is empty", "File skipped."))
                continue
            m = (mappings or {}).get(label) or (mappings or {}).get(name) or (mappings or {}).get(original)
            df, info, iss = clean_source(raw, label, m)
            frames.append(df)
            sources.append(info)
            issues.extend(iss)
    used = {s.name: s.currencies for s in sources if s.currencies}
    if len(set().union(*used.values())) > 1:
        seen = "; ".join(f"{n}: {' '.join(sorted(c))}" for n, c in used.items())
        issues.append(Issue("(all files)", None, f"Prices are in different currencies ({seen})", "Added together as they are. Convert to one currency before relying on the totals."))

    data = pd.concat([f for f in frames if not f.empty], ignore_index=True) if any(not f.empty for f in frames) else pd.DataFrame(columns=FIELDS + ["source", "source_row"])
    if not data.empty:
        data, dup_issues = drop_duplicates(data)
        issues.extend(dup_issues)
        # Same region spelled differently ("north", "North ", "NORTH") collapses to one spelling:
        # the most common mixed-case one if there is one, otherwise Title Case, except short codes
        # that are always written in capitals ("US", "EU", "APAC"), which stay as they are.
        variants: dict[str, dict[str, int]] = {}
        for reg in data["region"]:
            v = variants.setdefault(reg.casefold(), {})
            v[reg] = v.get(reg, 0) + 1

        def spelling(v: dict[str, int]) -> str:
            mixed = [s for s in v if not s.isupper() and not s.islower()]
            if mixed:
                return max(mixed, key=lambda s: v[s])
            top = max(v, key=lambda s: v[s])
            if all(s.isupper() for s in v) and len(re.sub(r"[^A-Za-z]", "", top)) <= 4:
                return top
            return top.title()

        canon = {k: spelling(v) for k, v in variants.items()}
        data["region"] = data["region"].map(lambda r: canon[r.casefold()])
        data["revenue"] = (data["quantity"] * data["unit_price"]).round(2)
        data["month"] = data["date"].dt.to_period("M").astype(str)
        data = data.sort_values(["date", "order_id"]).reset_index(drop=True)
    else:
        data["revenue"] = pd.Series(dtype=float)
        data["month"] = pd.Series(dtype=str)

    for s in sources:
        s.rows_kept = int((data["source"] == s.name).sum()) if not data.empty else 0
    return ReportResult(data=data, issues=issues, sources=sources)


# ---------------------------------------------------------------- Excel output

ACCENT = "1F6FEB"
HEAD = PatternFill("solid", fgColor="1F2937")
BAND = PatternFill("solid", fgColor="F3F4F6")
THIN = Side(style="thin", color="D1D5DB")
MONEY = '#,##0.00;[Red]-#,##0.00'


def _font(**kw) -> Font:
    # A font without a name makes Excel fall back to the system default (a serif on many PCs).
    return Font(name="Calibri", **kw)


def _plain_fonts(wb) -> None:
    """Cells left on the theme font show in the system's East Asian font on some PCs: pin them to Calibri."""
    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for c in row:
                if c.value is not None and (c.font.scheme or not c.font.name):
                    f = copy(c.font)
                    f.scheme = None
                    f.name = "Calibri"
                    c.font = f


def _autofit(ws, min_w: int = 8, max_w: int = 48) -> None:
    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                n = len(c.value.strftime("%Y-%m-%d")) if isinstance(c.value, (datetime, date)) else len(str(c.value))
                widths[c.column] = max(widths.get(c.column, 0), n)
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(min_w, min(max_w, w + 2))


def _header(ws, row: int, values: list[str], col: int = 1) -> None:
    for j, v in enumerate(values):
        c = ws.cell(row=row, column=col + j, value=v)
        c.font = _font(bold=True, color="FFFFFF")
        c.fill = HEAD
        c.alignment = Alignment(horizontal="center", vertical="center")


def write_excel(result: ReportResult, title: str = "Sales report") -> bytes:
    """The formatted workbook: Summary, Data, Issues and Sources sheets."""
    d = result.data
    s = result.summary
    wb = Workbook()
    own_formulas: set[str] = set()  # the totals row; every other formula-looking cell is input text

    # ----- Summary
    ws = wb.active
    ws.title = "Summary"
    ws.sheet_view.showGridLines = False
    ws["A1"] = title
    ws["A1"].font = _font(size=18, bold=True)
    period = f"{s['first']:%d %b %Y} – {s['last']:%d %b %Y}" if s["first"] else "No data"
    ws["A2"] = f"{period} · {len(result.sources)} source files · generated {datetime.now():%Y-%m-%d %H:%M}"
    ws["A2"].font = _font(color="6B7280")
    kpis = [("Revenue", s["revenue"], MONEY), ("Orders", s["orders"], "#,##0"), ("Units", s["units"], "#,##0"), ("Average order", s["avg_order"], MONEY), ("Top region", s["top_region"] or "–", None)]
    for j, (label, value, fmt) in enumerate(kpis):
        col = 1 + j * 2
        lc = ws.cell(row=4, column=col, value=label)
        lc.font = _font(color="6B7280", size=9)
        vc = ws.cell(row=5, column=col, value=value)
        vc.font = _font(size=16, bold=True, color=ACCENT)
        if fmt:
            vc.number_format = fmt

    row = 8
    if not d.empty:
        pivot = d.pivot_table(index="region", columns="month", values="revenue", aggfunc="sum", fill_value=0)
        pivot["Total"] = pivot.sum(axis=1)
        pivot = pivot.sort_values("Total", ascending=False)
        ws.cell(row=row - 1, column=1, value="Revenue by region and month").font = _font(bold=True, size=12)
        months = [m for m in pivot.columns if m != "Total"]
        _header(ws, row, ["Region", *[pd.Period(m).strftime("%b %Y") for m in months], "Total"])
        for i, (region, r) in enumerate(pivot.iterrows()):
            ws.cell(row=row + 1 + i, column=1, value=region)
            for j, m in enumerate([*months, "Total"]):
                c = ws.cell(row=row + 1 + i, column=2 + j, value=float(r[m]))
                c.number_format = MONEY
                if m == "Total":
                    c.font = _font(bold=True)
        tot_row = row + 1 + len(pivot)
        ws.cell(row=tot_row, column=1, value="Total").font = _font(bold=True)
        for j in range(len(months) + 1):
            letter = get_column_letter(2 + j)
            c = ws.cell(row=tot_row, column=2 + j, value=f"=SUM({letter}{row + 1}:{letter}{tot_row - 1})")
            own_formulas.add(c.coordinate)
            c.number_format = MONEY
            c.font = _font(bold=True)
            c.border = Border(top=THIN)

        # Monthly revenue chart, one bar series per region, from the table above.
        chart = BarChart()
        chart.type = "col"
        chart.grouping = "stacked"
        chart.overlap = 100
        chart.title = "Monthly revenue by region"
        chart.y_axis.numFmt = "#,##0"
        # openpyxl leaves the axes' "delete" flag unset, which Excel reads as hidden: no months, no amounts.
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.height, chart.width = 8, 18
        data_ref = Reference(ws, min_col=1, max_col=1 + len(months), min_row=row + 1, max_row=tot_row - 1)
        chart.add_data(data_ref, from_rows=True, titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=2, max_col=1 + len(months), min_row=row, max_row=row))
        ws.add_chart(chart, f"A{tot_row + 3}")

        top_row = tot_row + 21
        ws.cell(row=top_row - 1, column=1, value="Top 10 products").font = _font(bold=True, size=12)
        _header(ws, top_row, ["Product", "Units", "Revenue", "Share"])
        top = d.groupby("product").agg(units=("quantity", "sum"), revenue=("revenue", "sum")).sort_values("revenue", ascending=False).head(10)
        total = d["revenue"].sum()
        for i, (prod, r) in enumerate(top.iterrows()):
            rr = top_row + 1 + i
            ws.cell(row=rr, column=1, value=prod)
            ws.cell(row=rr, column=2, value=float(r["units"])).number_format = "#,##0"
            ws.cell(row=rr, column=3, value=float(r["revenue"])).number_format = MONEY
            ws.cell(row=rr, column=4, value=float(r["revenue"] / total) if total else 0).number_format = "0.0%"
            if i % 2:
                for cc in range(1, 5):
                    ws.cell(row=rr, column=cc).fill = BAND
    _autofit(ws, max_w=28)
    ws.column_dimensions["A"].width = 30

    # ----- Data (as a real Excel table with filters)
    wd = wb.create_sheet("Data")
    cols = ["date", "order_id", "customer", "product", "region", "quantity", "unit_price", "revenue", "source", "source_row"]
    heads = ["Date", "Order ID", "Customer", "Product", "Region", "Quantity", "Unit price", "Revenue", "Source file", "Source row"]
    wd.append(heads)
    for r in d[cols].itertuples(index=False):
        wd.append([r[0].to_pydatetime().date(), *r[1:]])
    for row_cells in wd.iter_rows(min_row=2):
        row_cells[0].number_format = "yyyy-mm-dd"
        row_cells[5].number_format = "#,##0"
        row_cells[6].number_format = MONEY
        row_cells[7].number_format = MONEY
    if len(d):
        t = Table(displayName="SalesData", ref=f"A1:{get_column_letter(len(heads))}{len(d) + 1}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        wd.add_table(t)
    wd.freeze_panes = "A2"
    _autofit(wd)

    # ----- Issues
    wi = wb.create_sheet("Issues")
    _header(wi, 1, ["Source file", "Row", "Problem", "What was done"])
    for i, it in enumerate(result.issues):
        wi.append([it.source, it.row, it.problem, it.action])
        if i % 2:
            for cc in range(1, 5):
                wi.cell(row=i + 2, column=cc).fill = BAND
    if not result.issues:
        wi.append(["", "", "No problems found.", ""])
    wi.freeze_panes = "A2"
    _autofit(wi, max_w=70)

    # ----- Sources
    wsrc = wb.create_sheet("Sources")
    _header(wsrc, 1, ["File", "Header row", "Rows read", "Rows kept", "Dates", *[LABELS[f] for f in FIELDS]])
    for src in result.sources:
        wsrc.append([src.name, src.header_row, src.rows_read, src.rows_kept, {True: "day/month", False: "month/day", None: "auto"}[src.day_first], *[src.mapping.get(f, "—") for f in FIELDS]])
    _autofit(wsrc)

    # Region and product names, rows, problems and column names all come from the input files.
    keep_as_text(ws, own_formulas)
    for sheet in (wd, wi, wsrc):
        keep_as_text(sheet)

    _plain_fonts(wb)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
