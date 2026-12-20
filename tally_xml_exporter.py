import calendar
import csv
import hashlib
import os
import re
import shutil
import tempfile
import threading
import time
import tkinter as tk
import traceback
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from tkinter import filedialog, messagebox, ttk
from xml.sax.saxutils import escape

import pandas as pd
import requests


ACCOUNTING_VOUCHER_TYPES = {
    "Sales",
    "Purchase",
    "Journal",
    "Receipt",
    "Payment",
    "Debit Note",
    "Credit Note",
    "Contra",
}

PREDEFINED_VOUCHER_TYPES = {
    "Contra",
    "Payment",
    "Receipt",
    "Journal",
    "Sales",
    "Purchase",
    "Debit Note",
    "Credit Note",
    "Memorandum",
    "Reversing Journal",
    "Delivery Note",
    "Receipt Note",
    "Rejections In",
    "Rejections Out",
    "Stock Journal",
    "Physical Stock",
    "Material In",
    "Material Out",
    "Sales Order",
    "Purchase Order",
    "Job Work In Order",
    "Job Work Out Order",
    "Payroll",
    "Attendance",
}

ACCOUNTING_BASE_VOUCHER_TYPES = {
    "Contra",
    "Payment",
    "Receipt",
    "Journal",
    "Sales",
    "Purchase",
    "Debit Note",
    "Credit Note",
    "Memorandum",
    "Reversing Journal",
}

INVENTORY_BASE_VOUCHER_TYPES = {
    "Delivery Note",
    "Receipt Note",
    "Rejections In",
    "Rejections Out",
    "Stock Journal",
    "Physical Stock",
    "Material In",
    "Material Out",
}

ORDER_BASE_VOUCHER_TYPES = {
    "Sales Order",
    "Purchase Order",
    "Job Work In Order",
    "Job Work Out Order",
}

PAYROLL_BASE_VOUCHER_TYPES = {
    "Payroll",
    "Attendance",
}

BS_PRIMARY_GROUPS = {
    "Capital Account", "Reserves & Surplus",
    "Loans (Liability)", "Bank OD A/c", "Secured Loans", "Unsecured Loans",
    "Current Liabilities", "Duties & Taxes", "Provisions", "Sundry Creditors",
    "Fixed Assets",
    "Investments",
    "Current Assets", "Stock-in-hand", "Deposits (Asset)", "Loans & Advances (Asset)", "Bank Accounts", "Cash-in-hand", "Sundry Debtors",
    "Misc. Expenses (ASSET)",
    "Suspense Account",
    "Branch / Divisions",
}

PL_PRIMARY_GROUPS = {
    "Sales Accounts",
    "Purchase Accounts",
    "Direct Incomes",
    "Indirect Incomes",
    "Direct Expenses",
    "Indirect Expenses",
}

PRIMARY_GROUPS = BS_PRIMARY_GROUPS | PL_PRIMARY_GROUPS

CURRENCY_SYMBOL_FALLBACKS = {
    "INR": "₹",
    "INDIAN RUPEE": "₹",
    "RUPEE": "₹",
    "RUPEES": "₹",
    "RS": "₹",
    "RS.": "₹",
    "USD": "$",
    "US DOLLAR": "$",
    "DOLLAR": "$",
    "EUR": "€",
    "EURO": "€",
    "GBP": "£",
    "POUND": "£",
    "POUND STERLING": "£",
    "AED": "د.إ",
    "DIRHAM": "د.إ",
    "": "",
}

VOUCHER_COLUMNS = [
    "Date",
    "VoucherTypeName",
    "BaseVoucherType",
    "VoucherNumber",
    "LedgerName",
    "MasterID",
    "Amount",
    "DrCr",
    "DebitAmount",
    "CreditAmount",
    "ParentLedger",
    "PrimaryGroup",
    "Nature",
    "NatureOfGroup",
    "PAN",
    "PartyLedgerName",
    "PartyGSTIN",
    "LedgerGSTIN",
    "VoucherNarration",
    "IsOptional",
    "CompanyName",
    "FromDate",
    "ToDate",
]

# ContraLedger and VoucherMasterID were added in v1.3.0 at the end, so older reports keep their columns.
CONTRA_COLUMNS = ["ContraLedger", "VoucherMasterID"]
ALL_VOUCHER_COLUMNS = VOUCHER_COLUMNS + ["VoucherCategory"] + CONTRA_COLUMNS
VOUCHER_COLUMNS = VOUCHER_COLUMNS + CONTRA_COLUMNS

LEDGER_COLUMNS = [
    "MasterID",
    "Name",
    "PrimaryGroup",
    "Nature",
    "NatureOfGroup",
    "PAN",
    "StartingFrom",
    "CurrencyName",
    "StateName",
    "Parent",
    "PartyGSTIN",
    "OpeningBalance",
    "ClosingBalance",
    "CompanyName",
    "FromDate",
    "ToDate",
]

STOCK_ITEM_COLUMNS = [
    "Name",
    "Parent",
    "Category",
    "LedgerName",
    "OpeningBalance",
    "OpeningValue",
    "BasicValue",
    "BasicQty",
    "OpeningRate",
    "ClosingBalance",
    "ClosingValue",
    "ClosingRate",
    "CompanyName",
    "FromDate",
    "ToDate",
]

STOCK_VOUCHER_COLUMNS = [
    "Date",
    "VoucherTypeName",
    "VoucherNumber",
    "StockItemName",
    "BilledQty",
    "Rate",
    "Amount",
    "GodownName",
    "BatchName",
    "VoucherNarration",
    "CompanyName",
    "FromDate",
    "ToDate",
]


def strip_ns(tag):
    if not isinstance(tag, str):
        return ""
    return tag.split("}", 1)[-1] if "}" in tag else tag


def clean_text(text):
    if text is None:
        return ""
    text = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", str(text))
    return text.strip()


def one_line(text):
    """Names pasted into Tally from Excel can carry line breaks or tabs; show them as one space.
    Ledger lookups, and anything sent back to Tally, must keep using the raw name."""
    return re.sub(r"\s*[\t\r\n]+\s*", " ", clean_text(text))


def xml_cleanup(xml_text):
    def fix_char_ref(match):
        value = match.group(1)
        try:
            codepoint = int(value[1:], 16) if value.lower().startswith("x") else int(value)
        except Exception:
            return ""
        if codepoint in (9, 10, 13) or (32 <= codepoint <= 55295) or (57344 <= codepoint <= 65533) or (65536 <= codepoint <= 1114111):
            return match.group(0)
        return ""

    xml_text = re.sub(r"&#(x[0-9A-Fa-f]+|\d+);", fix_char_ref, xml_text)
    xml_text = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", xml_text)
    xml_text = re.sub(r"&(?!#\d+;|#x[0-9A-Fa-f]+;|[A-Za-z_:][A-Za-z0-9_.:-]*;)", "&amp;", xml_text)
    xml_text = re.sub(r"<(/?)[A-Za-z_][\w.-]*:([A-Za-z_][\w.-]*)", r"<\1\2", xml_text)
    xml_text = re.sub(r'\s+xmlns:[A-Za-z_][\w.-]*\s*=\s*"[^"]*"', "", xml_text)
    xml_text = re.sub(r"\s+xmlns:[A-Za-z_][\w.-]*\s*=\s*'[^']*'", "", xml_text)
    return xml_text


def parse_xml_root(xml_text):
    return ET.fromstring(xml_cleanup(xml_text))


def direct_children(elem, local_name):
    wanted = local_name.upper()
    return [child for child in list(elem) if strip_ns(child.tag).upper() == wanted]


def direct_child_text(elem, local_name):
    for child in list(elem):
        if strip_ns(child.tag).upper() == local_name.upper():
            return one_line(child.text)
    return ""


def first_descendant_text(elem, local_name):
    for child in elem.iter():
        if strip_ns(child.tag).upper() == local_name.upper():
            value = one_line(child.text)
            if value:
                return value
    return ""


def first_non_empty_text(elem, names):
    for name in names:
        value = direct_child_text(elem, name)
        if value:
            return value
    return ""


def normalize_amount_text(value):
    text = clean_text(value).replace(",", "")
    if not text:
        return ""
    matches = list(re.finditer(r"[-+]?\d+(?:\.\d+)?", text))
    if not matches:
        return text
    token = matches[-1].group(0)
    try:
        return f"{Decimal(token):.2f}"
    except InvalidOperation:
        return token


def to_decimal(value, default=Decimal("0.00")):
    value = normalize_amount_text(value)
    if not value:
        return default
    try:
        return Decimal(value)
    except InvalidOperation:
        return default


def to_float(value):
    return float(to_decimal(value))


def format_tally_date(value):
    value = clean_text(value)
    if re.fullmatch(r"\d{8}", value):
        return f"{value[:4]}-{value[4:6]}-{value[6:8]}"
    return value


def canonical_voucher_type_name(value):
    value = clean_text(value)
    lowered = value.lower()
    aliases = {
        "rejection in": "Rejections In",
        "rejections in": "Rejections In",
        "rejection out": "Rejections Out",
        "rejections out": "Rejections Out",
    }
    return aliases.get(lowered, value)


def voucher_category_from_base_type(base_v_type):
    if base_v_type in ACCOUNTING_BASE_VOUCHER_TYPES:
        return "Accounting"
    if base_v_type in INVENTORY_BASE_VOUCHER_TYPES:
        return "Inventory"
    if base_v_type in ORDER_BASE_VOUCHER_TYPES:
        return "Orders"
    if base_v_type in PAYROLL_BASE_VOUCHER_TYPES:
        return "Payroll"
    return "Unknown"


def nature_from_primary_group(primary_group):
    pg = clean_text(primary_group).lower()
    if pg in [
        "current assets", "fixed assets", "investments", "misc. expenses (asset)",
        "bank accounts", "cash-in-hand", "deposits (asset)", "loans & advances (asset)",
        "stock-in-hand", "sundry debtors",
    ]:
        return "BS", "Assets"
    if pg in [
        "capital account", "current liabilities", "loans (liability)", "suspense account",
        "branch / divisions", "bank od a/c", "duties & taxes", "provisions",
        "reserves & surplus", "secured loans", "sundry creditors", "unsecured loans",
    ]:
        return "BS", "Liabilities"
    if pg in ["direct incomes", "indirect incomes", "sales accounts"]:
        return "PL", "Income"
    if pg in ["direct expenses", "indirect expenses", "purchase accounts"]:
        return "PL", "Expenses"
    return "Unknown", "Unknown"


def ledger_primary_group(ledger_name, ledger_meta):
    seen = set()
    current = clean_text(ledger_name)
    while current and current not in seen:
        seen.add(current)
        meta = ledger_meta.get(current, {})
        parent = clean_text(meta.get("Parent", ""))
        if not parent:
            return ""
        if parent in PRIMARY_GROUPS:
            return parent
        current = parent
    return ""


class ExportCancelled(Exception):
    pass


class IncompleteChunkError(Exception):
    pass


class ExportRunContext:
    def __init__(self):
        self.cancel_event = threading.Event()
        self.session = requests.Session()

    def cancel(self):
        self.cancel_event.set()
        try:
            self.session.close()
        except Exception:
            pass

    def check_cancelled(self):
        if self.cancel_event.is_set():
            raise ExportCancelled("Operation cancelled by user.")


def post_to_tally(url, xml_text, timeout=120, context=None):
    if context:
        context.check_cancelled()
    client = context.session if context else requests
    response = client.post(
        url,
        data=xml_text.encode("utf-8"),
        headers={"Content-Type": "text/xml; charset=utf-8"},
        timeout=timeout,
    )
    if context:
        context.check_cancelled()
    response.raise_for_status()
    encoding = response.encoding or "utf-8"
    return response.content.decode(encoding, errors="replace")


def parse_tally_date_value(value):
    text = clean_text(value)
    if not text:
        return None
    for fmt in ("%Y%m%d", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%Y", "%d-%B-%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def tally_request_date(value):
    parsed = parse_tally_date_value(value)
    return parsed.strftime("%Y%m%d") if parsed else clean_text(value)


def month_end(value):
    return date(value.year, value.month, calendar.monthrange(value.year, value.month)[1])


def split_period(start_date, end_date, mode):
    chunks = []
    current = start_date
    while current <= end_date:
        if mode == "weekly":
            chunk_end = min(end_date, current + timedelta(days=6))
        elif mode == "daily":
            chunk_end = current
        else:
            chunk_end = min(end_date, month_end(current))
        chunks.append((current, chunk_end))
        current = chunk_end + timedelta(days=1)
    return chunks


def voucher_master_id(voucher):
    text = clean_text(voucher.get("MASTERID")) or direct_child_text(voucher, "MASTERID")
    try:
        return int(text)
    except (TypeError, ValueError):
        return None


def chunk_label(chunk):
    label = f"{format_tally_date(chunk['from_date'])} to {format_tally_date(chunk['to_date'])}"
    if chunk.get("master_from") is not None and chunk.get("master_to") is not None:
        label += f", MasterID {chunk['master_from']}-{chunk['master_to']}"
    if chunk.get("expected_count") is not None:
        label += f", expected vouchers {chunk['expected_count']}"
    return label


def make_date_chunk(from_date, to_date, expected_count=None):
    return {
        "from_date": clean_text(from_date),
        "to_date": clean_text(to_date),
        "master_from": None,
        "master_to": None,
        "expected_count": expected_count,
    }


def create_voucher_diagnostics():
    return {
        "headers": {},
        "type_counts": {},
        "category_counts": {},
        "zero_export_reasons": {},
    }


def voucher_header_key(voucher, voucher_date, voucher_type, voucher_number):
    master_id = clean_text(voucher.get("MASTERID")) or direct_child_text(voucher, "MASTERID")
    if master_id:
        return f"master:{master_id}"
    return "|".join(["fallback", voucher_date, voucher_type, voucher_number, clean_text(voucher.get("VCHKEY"))])


def record_voucher_diagnostic(diag, key, voucher_type, category, export_rows, reason):
    if diag is None:
        return
    is_new = key not in diag["headers"]
    header = diag["headers"].setdefault(key, {
        "voucher_type": voucher_type or "Unknown",
        "category": category or "Unknown",
        "rows": 0,
        "reason": "",
    })
    header["rows"] += export_rows
    if not header["reason"] and reason:
        header["reason"] = reason
    if is_new:
        diag["type_counts"][header["voucher_type"]] = diag["type_counts"].get(header["voucher_type"], 0) + 1
        diag["category_counts"][header["category"]] = diag["category_counts"].get(header["category"], 0) + 1


def finalize_voucher_diagnostics(diag):
    if not diag:
        return {}
    headers = list(diag["headers"].values())
    headers_with_rows = sum(1 for item in headers if item["rows"] > 0)
    headers_without_rows = len(headers) - headers_with_rows
    reason_counts = {}
    for item in headers:
        if item["rows"] == 0:
            reason = item.get("reason") or "No exported ledger rows"
            reason_counts[reason] = reason_counts.get(reason, 0) + 1
    return {
        "header_count": len(headers),
        "headers_with_rows": headers_with_rows,
        "headers_without_rows": headers_without_rows,
        "type_counts": dict(sorted(diag["type_counts"].items(), key=lambda item: (-item[1], item[0]))),
        "category_counts": dict(sorted(diag["category_counts"].items(), key=lambda item: (-item[1], item[0]))),
        "reason_counts": dict(sorted(reason_counts.items(), key=lambda item: (-item[1], item[0]))),
    }


def format_top_counts(counts, limit=8):
    if not counts:
        return "none"
    items = list(counts.items())[:limit]
    text = ", ".join(f"{name}: {count}" for name, count in items)
    if len(counts) > limit:
        text += ", ..."
    return text


def verbose_chunk_logging():
    return os.environ.get("TALLYXML_VERBOSE_CHUNKS") == "1"


def should_log_chunk_detail(display_name):
    if verbose_chunk_logging():
        return True
    match = re.search(r"chunk\s+(\d+)/(\d+)", display_name)
    if not match:
        return False
    index = int(match.group(1))
    total = int(match.group(2))
    if total <= 20:
        return True
    return index <= 5 or index == total or index % 50 == 0


def dataframe_value_counts(df, column):
    if df.empty or column not in df.columns:
        return {}
    counts = df[column].fillna("").replace("", "Blank").value_counts()
    return {str(key): int(value) for key, value in counts.items()}


class CsvBackedTable:
    def __init__(self, path, columns, row_count=0):
        self.path = path
        self.columns = list(columns)
        self.row_count = int(row_count)
        self.offsets = self._build_offsets()

    def __len__(self):
        return self.row_count

    @property
    def empty(self):
        return self.row_count == 0

    def read_page(self, start, end):
        rows = []
        if not self.path or not os.path.exists(self.path) or start >= end:
            return rows
        if self.offsets and start < len(self.offsets):
            return self._read_page_by_offset(start, end)
        with open(self.path, "r", encoding="utf-8-sig", newline="") as handle:
            reader = csv.reader(handle)
            next(reader, None)
            for index, row in enumerate(reader):
                if index < start:
                    continue
                if index >= end:
                    break
                if len(row) < len(self.columns):
                    row = row + [""] * (len(self.columns) - len(row))
                rows.append(row[:len(self.columns)])
        return rows

    def _build_offsets(self):
        offsets = []
        if not self.path or not os.path.exists(self.path):
            return offsets
        try:
            with open(self.path, "r", encoding="utf-8-sig", newline="") as handle:
                handle.readline()
                while True:
                    offset = handle.tell()
                    line = handle.readline()
                    if not line:
                        break
                    offsets.append(offset)
        except OSError:
            return []
        return offsets

    def _read_page_by_offset(self, start, end):
        rows = []
        with open(self.path, "r", encoding="utf-8-sig", newline="") as handle:
            handle.seek(self.offsets[start])
            reader = csv.reader(handle)
            for row in reader:
                if len(rows) >= max(0, end - start):
                    break
                if len(row) < len(self.columns):
                    row = row + [""] * (len(self.columns) - len(row))
                rows.append(row[:len(self.columns)])
        return rows


def create_csv_table_writer(path, columns):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    handle = open(path, "w", encoding="utf-8-sig", newline="")
    writer = csv.DictWriter(handle, fieldnames=list(columns), extrasaction="ignore")
    writer.writeheader()
    return handle, writer


def normalize_export_row(row, columns, company, from_date, to_date):
    output = dict(row)
    output["CompanyName"] = company
    output["FromDate"] = format_tally_date(from_date)
    output["ToDate"] = format_tally_date(to_date)
    normalized = {}
    for column in columns:
        value = output.get(column, "")
        if value is None:
            value = ""
        value = str(value).replace("\r\n", " ").replace("\n", " ").replace("\r", " ")
        normalized[column] = value
    return normalized


def write_rows_to_csv(writer, rows, columns, company, from_date, to_date):
    count = 0
    for row in rows:
        writer.writerow(normalize_export_row(row, columns, company, from_date, to_date))
        count += 1
    return count


def is_real_voucher(elem):
    if strip_ns(elem.tag).upper() != "VOUCHER":
        return False
    if elem.get("VCHKEY") or elem.get("REMOTEID") or elem.get("VCHTYPE"):
        return True
    return bool(
        direct_child_text(elem, "DATE")
        or direct_child_text(elem, "VOUCHERTYPENAME")
        or direct_child_text(elem, "VOUCHERNUMBER")
        or direct_child_text(elem, "MASTERID")
    )


def count_voucher_headers(root):
    return sum(1 for elem in root.iter() if is_real_voucher(elem))


def tally_formula_date(value):
    parsed = parse_tally_date_value(value)
    if not parsed:
        return format_tally_date(value)
    return f"{parsed.day}-{calendar.month_abbr[parsed.month]}-{parsed.year}"


# Tally in Educational mode accepts dates only on the 1st, 2nd and 31st of a month; any other
# SVTODATE is silently dropped and the request runs on a period left over from an earlier
# request. So the period sent to Tally is widened to dates it always accepts, and the exact
# chunk is chosen by a filter comparing dates as yyyymmdd numbers (no date parsing needed).
# On a licensed Tally the result is the same.
def safe_period(from_date, to_date):
    start, end = parse_tally_date_value(from_date), parse_tally_date_value(to_date)
    if not start or not end:
        return tally_request_date(from_date), tally_request_date(to_date)
    if start.day not in (1, 2, 31):
        start = start.replace(day=2)
    if end.day not in (1, 2, 31):
        last = calendar.monthrange(end.year, end.month)[1]
        end = end.replace(day=31) if last == 31 else end.replace(day=last) + timedelta(days=1)
    return start.strftime("%Y%m%d"), end.strftime("%Y%m%d")


def period_filter_xml(from_date, to_date):
    start, end = parse_tally_date_value(from_date), parse_tally_date_value(to_date)
    expr = "Yes"
    if start and end:
        day = "$$Number:($$PyrlYYYYMMDDFormat:$Date:&quot;&quot;)"
        expr = f"{day} &gt;= {start.strftime('%Y%m%d')} AND {day} &lt;= {end.strftime('%Y%m%d')}"
    return f"<SYSTEM TYPE='Formulae' NAME='TXMLInPeriod'>{expr}</SYSTEM>"


def collection_filter_xml(from_date, to_date, master_from=None, master_to=None):
    filters = []
    formulas = []
    if master_from is not None and master_to is not None:
        try:
            master_from = int(master_from)
            master_to = int(master_to)
        except (TypeError, ValueError):
            master_from = None
            master_to = None
        if master_from is not None and master_to is not None:
            filters.append("<FILTER>MasterIdRange</FILTER>")
            formulas.append(
                "<SYSTEM TYPE=\"Formulae\" NAME=\"MasterIdRange\">"
                f"$MasterID &gt;= {master_from} AND $MasterID &lt;= {master_to}"
                "</SYSTEM>"
            )
    else:
        filters.append("<FILTER>TXMLInPeriod</FILTER>")
        formulas.append(period_filter_xml(from_date, to_date))
    return "".join(filters), "".join(formulas)


def build_voucher_probe_request_xml(company, from_date, to_date):
    static_vars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
    if company:
        static_vars.append(f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>")
    sv_from, sv_to = safe_period(from_date, to_date)
    static_vars.append(f"<SVFROMDATE TYPE='Date'>{escape(sv_from)}</SVFROMDATE>")
    static_vars.append(f"<SVTODATE TYPE='Date'>{escape(sv_to)}</SVTODATE>")
    collection_filter, filter_formula = collection_filter_xml(from_date, to_date)
    return (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        "<TYPE>COLLECTION</TYPE><ID>MyVoucherProbe</ID></HEADER><BODY><DESC>"
        f"<STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES>"
        "<TDL><TDLMESSAGE><COLLECTION NAME=\"MyVoucherProbe\"><TYPE>Voucher</TYPE>"
        f"{collection_filter}"
        "<FETCH>Date, MasterID, VoucherTypeName</FETCH>"
        "</COLLECTION>"
        f"{filter_formula}"
        "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )


def build_data_exception_report_xml(company, report_id):
    static_vars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
    if company:
        static_vars.append(f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>")
    return (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        f"<TYPE>DATA</TYPE><ID>{escape(report_id)}</ID></HEADER><BODY><DESC>"
        f"<STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES>"
        "</DESC></BODY></ENVELOPE>"
    )


def check_tally_data_exceptions(url, company, log=None, context=None):
    report_ids = [
        "Data Exceptions",
        "All Exceptions",
        "Repair/Migrate Exceptions",
        "Import Exceptions",
        "Synchronisation Exceptions",
    ]
    exception_markers = (
        "voucher-related exceptions",
        "master-related exceptions",
        "repair/migrate exceptions",
        "import exceptions",
        "synchronisation exceptions",
        "data exceptions exist",
    )
    unsupported_markers = (
        "could not find",
        "unknown report",
        "invalid report",
        "lineerror",
        "does not exist",
    )
    for report_id in report_ids:
        try:
            if context:
                context.check_cancelled()
            xml = post_to_tally(url, build_data_exception_report_xml(company, report_id), timeout=20, context=context)
        except ExportCancelled:
            raise
        except Exception as exc:
            if log:
                log(f"Data exception preflight: report '{report_id}' not available or timed out: {exc}")
            continue
        plain_text = clean_text(re.sub(r"<[^>]+>", " ", xml_cleanup(xml)))
        lowered = plain_text.lower()
        if any(marker in lowered for marker in unsupported_markers):
            if log:
                log(f"Data exception preflight: report '{report_id}' did not return usable exception data.")
            continue
        if any(marker in lowered for marker in exception_markers) and re.search(r"\b[1-9]\d*\b", lowered):
            summary = plain_text[:500] + ("..." if len(plain_text) > 500 else "")
            if log:
                log(f"Data exception preflight: possible exceptions found in '{report_id}': {summary}")
            return report_id, summary
        if log:
            log(f"Data exception preflight: report '{report_id}' returned no obvious exception markers.")
    return None, ""


def probe_vouchers(url, company, from_date, to_date, log=None, context=None):
    if log:
        log(f"Probe started for {format_tally_date(from_date)} to {format_tally_date(to_date)}")
    started = time.perf_counter()
    root = parse_xml_root(post_to_tally(url, build_voucher_probe_request_xml(company, from_date, to_date), timeout=180, context=context))
    counts_by_month = {}
    counts_by_day = {}
    entries = []
    total = 0
    for voucher in root.iter():
        if context:
            context.check_cancelled()
        if not is_real_voucher(voucher):
            continue
        total += 1
        voucher_date = parse_tally_date_value(direct_child_text(voucher, "DATE"))
        master_id = voucher_master_id(voucher)
        if voucher_date:
            key = (voucher_date.year, voucher_date.month)
            counts_by_month[key] = counts_by_month.get(key, 0) + 1
            day_key = voucher_date.strftime("%Y%m%d")
            counts_by_day[day_key] = counts_by_day.get(day_key, 0) + 1
            if master_id is not None:
                entries.append((voucher_date, master_id))
    if log:
        elapsed = time.perf_counter() - started
        month_text = ", ".join(f"{year}-{month:02d}: {count}" for (year, month), count in sorted(counts_by_month.items()))
        peak_day = max(counts_by_day.items(), key=lambda item: item[1], default=None)
        peak_text = f"{format_tally_date(peak_day[0])}: {peak_day[1]}" if peak_day else "none"
        log(f"Probe completed in {elapsed:.1f}s. Voucher headers found: {total}. MasterIDs found: {len(entries)}. Peak day: {peak_text}. Monthly counts: {month_text or 'none'}")
    return total, counts_by_month, counts_by_day, entries


def build_masterid_chunks(entries, start_date, end_date, max_vouchers=1000):
    if not entries:
        return []
    chunks = []
    master_ids = sorted(master_id for _, master_id in entries if master_id is not None)
    for index in range(0, len(master_ids), max_vouchers):
        batch = master_ids[index:index + max_vouchers]
        chunks.append({
            "from_date": start_date.strftime("%Y%m%d"),
            "to_date": end_date.strftime("%Y%m%d"),
            "master_from": min(batch),
            "master_to": max(batch),
            "expected_count": len(batch),
        })
    return chunks


def build_count_date_chunks(counts_by_day, start_date, end_date, max_vouchers=1000):
    chunks = []
    current_start = None
    current_end = None
    current_count = 0

    for day_text in sorted(counts_by_day):
        day = parse_tally_date_value(day_text)
        if not day:
            continue
        day_count = counts_by_day.get(day_text, 0)
        if current_start is None:
            current_start = day
            current_end = day
            current_count = day_count
            continue
        if current_count and current_count + day_count > max_vouchers:
            chunks.append(make_date_chunk(current_start.strftime("%Y%m%d"), current_end.strftime("%Y%m%d"), current_count))
            current_start = day
            current_end = day
            current_count = day_count
        else:
            current_end = day
            current_count += day_count

    if current_start is not None:
        chunks.append(make_date_chunk(current_start.strftime("%Y%m%d"), current_end.strftime("%Y%m%d"), current_count))

    if not chunks:
        return [make_date_chunk(start_date.strftime("%Y%m%d"), end_date.strftime("%Y%m%d"), 0)]

    first_day = parse_tally_date_value(chunks[0]["from_date"])
    last_day = parse_tally_date_value(chunks[-1]["to_date"])
    if first_day and first_day > start_date:
        chunks.insert(0, make_date_chunk(start_date.strftime("%Y%m%d"), (first_day - timedelta(days=1)).strftime("%Y%m%d"), 0))
    if last_day and last_day < end_date:
        chunks.append(make_date_chunk((last_day + timedelta(days=1)).strftime("%Y%m%d"), end_date.strftime("%Y%m%d"), 0))
    return chunks


def probe_summary_from_counts(total, counts_by_day, entries):
    if not counts_by_day:
        return {
            "total": total,
            "master_count": len(entries),
            "first_voucher_date": "",
            "last_voucher_date": "",
            "peak_day": "",
            "peak_day_count": 0,
        }
    days = sorted(counts_by_day)
    peak_day, peak_count = max(counts_by_day.items(), key=lambda item: item[1])
    return {
        "total": total,
        "master_count": len(entries),
        "first_voucher_date": days[0],
        "last_voucher_date": days[-1],
        "peak_day": peak_day,
        "peak_day_count": peak_count,
    }


def probe_coverage_warning(from_date, to_date, summary):
    requested_from = parse_tally_date_value(from_date)
    requested_to = parse_tally_date_value(to_date)
    first_voucher = parse_tally_date_value(summary.get("first_voucher_date"))
    last_voucher = parse_tally_date_value(summary.get("last_voucher_date"))
    if not requested_from or not requested_to or summary.get("total", 0) == 0:
        return ""
    warnings = []
    if first_voucher and first_voucher > requested_from + timedelta(days=31):
        warnings.append(f"first voucher returned is {first_voucher.isoformat()}, much later than requested from-date {requested_from.isoformat()}")
    if last_voucher and last_voucher < requested_to - timedelta(days=31):
        warnings.append(f"last voucher returned is {last_voucher.isoformat()}, much earlier than requested to-date {requested_to.isoformat()}")
    missing_master_ids = summary.get("total", 0) - summary.get("master_count", 0)
    if missing_master_ids > max(10, int(summary.get("total", 0) * 0.01)):
        warnings.append(f"probe found {summary['total']} voucher headers but {missing_master_ids} did not expose MasterID")
    if not warnings:
        return ""
    return "Potential incomplete voucher coverage from Tally: " + "; ".join(warnings) + ". Check active company, selected period, data exceptions, and rewrite/repair status."


# --- Chunked, period-checked requests -------------------------------------------------
# Each request carries a small part that echoes the period Tally actually applied
# (<TXMLPERIOD><TXMLSVFROM>/<TXMLSVTO>). Tally ignores a date it will not accept and keeps the
# period of an earlier request: in Educational mode that happens to most dates and even to
# some 1sts. Rows are picked by the TXMLInPeriod filter, so any applied period that covers
# the chunk gives exact rows; if it does not, the request is sent again with the next
# earlier start / later end date. A per-day voucher count (one light request per three months) plans
# the chunks, skips periods without vouchers and skips the stock pass when no voucher in
# the period carries stock lines.
PERIOD_ECHO_TDL = (
    "<PART NAME='TXMLPeriod'><LINES>TXMLPeriod</LINES><REPEAT>TXMLPeriod : TXMLOneCompany</REPEAT><SCROLLED>Vertical</SCROLLED></PART>"
    "<LINE NAME='TXMLPeriod'><FIELDS>TXMLPF,TXMLPT</FIELDS><XMLTAG>TXMLPERIOD</XMLTAG></LINE>"
    "<FIELD NAME='TXMLPF'><SET>$$PyrlYYYYMMDDFormat:##SVFromDate:&quot;&quot;</SET><XMLTAG>TXMLSVFROM</XMLTAG></FIELD>"
    "<FIELD NAME='TXMLPT'><SET>$$PyrlYYYYMMDDFormat:##SVToDate:&quot;&quot;</SET><XMLTAG>TXMLSVTO</XMLTAG></FIELD>"
    "<COLLECTION NAME='TXMLOneCompany'><TYPE>Company</TYPE><FILTER>TXMLIsCurrentCompany</FILTER></COLLECTION>"
    "<SYSTEM TYPE='Formulae' NAME='TXMLIsCurrentCompany'>$Name = ##SVCurrentCompany</SYSTEM>"
)

DAY_COUNT_TDL = (
    "<REPORT NAME='TXMLDayCountReport'><FORMS>TXMLDayCountReport</FORMS></REPORT><FORM NAME='TXMLDayCountReport'>"
    "<PARTS>TXMLPeriod,TXMLDayCountReport</PARTS><XMLTAG>DATA</XMLTAG></FORM><PART NAME='TXMLDayCountReport'>"
    "<LINES>TXMLDayCountReport</LINES><REPEAT>TXMLDayCountReport : TXMLDayCounts</REPEAT><SCROLLED>Vertical</SCROLLED></PART>"
    "<LINE NAME='TXMLDayCountReport'><FIELDS>TXMLDC0,TXMLDC1,TXMLDC2</FIELDS><XMLTAG>ROW</XMLTAG></LINE>"
    "<FIELD NAME='TXMLDC0'><SET>$TXMLDay</SET><XMLTAG>TXMLDAY</XMLTAG></FIELD>"
    "<FIELD NAME='TXMLDC1'><SET>$TXMLCnt</SET><XMLTAG>TXMLCNT</XMLTAG></FIELD>"
    "<FIELD NAME='TXMLDC2'><SET>$TXMLInv</SET><XMLTAG>TXMLINV</XMLTAG></FIELD>"
    "<COLLECTION NAME='TXMLDayBase'><TYPE>Voucher</TYPE><FETCH>Date</FETCH><FILTER>TXMLInPeriod</FILTER>"
    "<COMPUTE>TXMLDay:$$PyrlYYYYMMDDFormat:$Date:&quot;&quot;</COMPUTE><COMPUTE>TXMLOne:1</COMPUTE>"
    "<COMPUTE>TXMLHasInv:If $$NumItems:AllInventoryEntries &gt; 0 Then 1 Else 0</COMPUTE></COLLECTION>"
    "<COLLECTION NAME='TXMLDayCounts'><SOURCECOLLECTION>TXMLDayBase</SOURCECOLLECTION><BY>TXMLDay:$TXMLDay</BY>"
    "<AGGRCOMPUTE>TXMLCnt:Sum:$TXMLOne</AGGRCOMPUTE><AGGRCOMPUTE>TXMLInv:Sum:$TXMLHasInv</AGGRCOMPUTE></COLLECTION>"
)


def with_period_echo(report_tdl, report_name):
    return report_tdl.replace(f"<PARTS>{report_name}</PARTS>", f"<PARTS>TXMLPeriod,{report_name}</PARTS>", 1) + PERIOD_ECHO_TDL


def report_envelope(report_name, company, sv_from, sv_to, tdl):
    company_var = f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>" if company and company != "Unknown" else ""
    return (
        f"<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST><TYPE>DATA</TYPE><ID>{report_name}</ID></HEADER>"
        f"<BODY><DESC><STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>{company_var}"
        f"<SVFROMDATE TYPE='Date'>{escape(sv_from)}</SVFROMDATE><SVTODATE TYPE='Date'>{escape(sv_to)}</SVTODATE></STATICVARIABLES>"
        f"<TDL><TDLMESSAGE>{tdl}</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )


def sv_from_candidates(from_date):
    """Start dates on or before from_date: the usual safe date, then the 31st, 2nd and 1st of earlier months."""
    dates = [safe_period(from_date, from_date)[0]]
    start = parse_tally_date_value(from_date)
    if not start:
        return dates
    day = start
    for _ in range(3):
        day = day.replace(day=1) - timedelta(days=1)
        while day.day != 31:
            day = day.replace(day=1) - timedelta(days=1)
        for candidate in (day, day.replace(day=2), day.replace(day=1)):
            if candidate.strftime("%Y%m%d") not in dates:
                dates.append(candidate.strftime("%Y%m%d"))
    return dates


def sv_to_candidates(to_date):
    """End dates on or after to_date: the usual safe date, then later 31sts and the 1sts after them."""
    dates = [safe_period(to_date, to_date)[1]]
    end = parse_tally_date_value(to_date)
    if not end:
        return dates
    day = end
    for _ in range(3):
        day = day.replace(day=calendar.monthrange(day.year, day.month)[1])
        while day.day != 31:
            day = day + timedelta(days=1)
            day = day.replace(day=calendar.monthrange(day.year, day.month)[1])
        for candidate in (day, day + timedelta(days=1)):
            if candidate.strftime("%Y%m%d") not in dates:
                dates.append(candidate.strftime("%Y%m%d"))
        day = day + timedelta(days=1)
    return dates


def applied_period(xml_text):
    match = re.search(r"<TXMLPERIOD>\s*<TXMLSVFROM>\s*(\d{8})\s*</TXMLSVFROM>\s*<TXMLSVTO>\s*(\d{8})\s*</TXMLSVTO>", xml_text or "")
    return match.groups() if match else None


def fetch_verified(post, build, from_date, to_date, log=None):
    """post(xml) -> response text; build(sv_from, sv_to) -> request xml for the chunk from_date..to_date."""
    chunk_from, chunk_to = tally_request_date(from_date), tally_request_date(to_date)
    starts, ends = sv_from_candidates(chunk_from), sv_to_candidates(chunk_to)
    i = j = 0
    while True:
        xml = post(build(starts[i], ends[j]))
        got = applied_period(xml)
        if not got:
            return xml
        from_ok, to_ok = got[0] <= chunk_from, got[1] >= chunk_to
        if from_ok and to_ok:
            return xml
        if log:
            log(f"Tally applied {format_tally_date(got[0])} to {format_tally_date(got[1])} for "
                f"{format_tally_date(chunk_from)} to {format_tally_date(chunk_to)}; retrying with other dates.")
        i += 0 if from_ok else 1
        j += 0 if to_ok else 1
        if i >= len(starts) or j >= len(ends):
            raise ValueError(f"Tally did not accept a period covering {format_tally_date(chunk_from)} to "
                             f"{format_tally_date(chunk_to)} (it kept {format_tally_date(got[0])} to {format_tally_date(got[1])}).")


def probe_day_counts(post, company, from_date, to_date, log=None):
    """{yyyymmdd: [vouchers, vouchers with stock lines]} from one light request per three months, or None."""
    start, end = parse_tally_date_value(from_date), parse_tally_date_value(to_date)
    if not start or not end or start > end:
        return None
    days = {}
    started = time.perf_counter()
    try:
        months = split_period(start, end, "monthly")
        for first in range(0, len(months), 3):  # up to three months per request
            m_from, m_to = months[first][0].strftime("%Y%m%d"), months[min(first + 2, len(months) - 1)][1].strftime("%Y%m%d")
            tdl = DAY_COUNT_TDL + period_filter_xml(m_from, m_to) + PERIOD_ECHO_TDL
            xml = fetch_verified(post, lambda sv_from, sv_to: report_envelope("TXMLDayCountReport", company, sv_from, sv_to, tdl), m_from, m_to, log)
            for row in ET.fromstring(xml_cleanup(xml).encode("utf-8")).iter():
                if strip_ns(row.tag).upper() != "ROW":
                    continue
                day = clean_text(direct_child_text(row, "TXMLDAY"))
                vouchers = int(float(clean_text(direct_child_text(row, "TXMLCNT")) or 0))
                with_stock = int(float(clean_text(direct_child_text(row, "TXMLINV")) or 0))
                if len(day) == 8 and vouchers > 0:
                    counts = days.setdefault(day, [0, 0])
                    counts[0] += vouchers
                    counts[1] += with_stock
    except Exception as exc:
        if type(exc).__name__ == "ExportCancelled":
            raise
        if log:
            log(f"Could not count vouchers per day ({exc}); using monthly chunks.")
        return None
    if log:
        log(f"Found {sum(c[0] for c in days.values()):,} voucher(s) on {len(days)} day(s); "
            f"{sum(c[1] for c in days.values()):,} with stock lines ({time.perf_counter() - started:.1f} s).")
    return days


def plan_chunks(days, index, from_date, to_date, chunk_by="Vouchers", chunk_size=5000):
    """[(from, to, vouchers)] for index 0 (all vouchers) or 1 (vouchers with stock lines).
    Periods without vouchers are left out. "Vouchers" groups consecutive days up to chunk_size
    vouchers; a single day with more becomes a chunk of its own. Without counts: monthly."""
    start, end = parse_tally_date_value(from_date), parse_tally_date_value(to_date)
    if not start or not end or start > end:
        return [(tally_request_date(from_date), tally_request_date(to_date), None)]
    if days is None:
        return [(a.strftime("%Y%m%d"), b.strftime("%Y%m%d"), None) for a, b in split_period(start, end, "monthly")]
    mode = (chunk_by or "Vouchers").strip().lower()
    chunks = []
    if mode == "vouchers":
        size = max(100, int(chunk_size or 5000))
        current = None
        for day in sorted(days):
            count = days[day][index]
            if count <= 0:
                continue
            if current and current[2] + count > size:
                chunks.append(tuple(current))
                current = None
            if current is None:
                current = [day, day, count]
            else:
                current[1] = day
                current[2] += count
        if current:
            chunks.append(tuple(current))
        return chunks
    split_mode = {"day": "daily", "week": "weekly"}.get(mode, "monthly")
    for span_start, span_end in split_period(start, end, split_mode):
        count, day = 0, span_start
        while day <= span_end:
            count += days.get(day.strftime("%Y%m%d"), [0, 0])[index]
            day += timedelta(days=1)
        if count > 0:
            chunks.append((span_start.strftime("%Y%m%d"), span_end.strftime("%Y%m%d"), count))
    return chunks
# --- end of chunked, period-checked requests -------------------------------------------


# Chunk settings: CHUNK_BY is "Vouchers" (up to CHUNK_SIZE vouchers per request), "Month", "Week"
# or "Day". The window sets them; the environment variables give the defaults.
CHUNK_BY = os.environ.get("TALLYXML_CHUNK_BY", "Vouchers")
CHUNK_SIZE = int(os.environ.get("TALLYXML_CHUNK_VOUCHERS", "5000") or "5000")
_DAY_COUNT_CACHE = {}


def plan_export_chunks(url, company, from_date, to_date, log=None, context=None, warnings=None, table_name=""):
    """Date chunks from the per-day voucher count (counted once per load and reused for the stock pass)."""
    key = (url, company, tally_request_date(from_date), tally_request_date(to_date))
    if key not in _DAY_COUNT_CACHE:
        if log:
            log("Counting vouchers per day.")
        _DAY_COUNT_CACHE[key] = probe_day_counts(lambda xml_text: post_to_tally(url, xml_text, timeout=600, context=context),
                                                 company, from_date, to_date, log)
    index = 1 if "inventory" in table_name else 0
    planned = plan_chunks(_DAY_COUNT_CACHE[key], index, from_date, to_date, CHUNK_BY, CHUNK_SIZE)
    if log:
        mode = (CHUNK_BY or "Vouchers").strip().lower()
        how = f"up to {max(100, int(CHUNK_SIZE or 5000)):,} vouchers each" if mode == "vouchers" else f"{ {'day': 'daily'}.get(mode, mode + 'ly') }, empty periods skipped"
        if index == 1 and not planned:
            log("No vouchers with stock lines in this period; stock-voucher rows skipped.")
        else:
            log(f"Chunk plan for {table_name or 'rows'}: {len(planned)} chunk(s), {how}.")
    return [make_date_chunk(chunk_from, chunk_to, count) for chunk_from, chunk_to, count in planned]


# --- Balances for the load period ----------------------------------------------------
# Ledger and stock-item balances are computed by Tally for the request period, so it must be
# the load period itself. Tally ignores a date it will not accept and keeps an earlier
# request's period (Educational mode), so each object also reports the period Tally applied
# (TXMLSVFROM / TXMLSVTO). The exact dates are tried first; if Tally refuses them, the
# nearest dates it accepts are used and a warning is logged. A licensed Tally takes the exact dates.
PERIOD_ECHO_COMPUTE = (
    "<COMPUTE>TXMLSVFrom:$$PyrlYYYYMMDDFormat:##SVFromDate:&quot;&quot;</COMPUTE>"
    "<COMPUTE>TXMLSVTo:$$PyrlYYYYMMDDFormat:##SVToDate:&quot;&quot;</COMPUTE>"
)


def _echoed_dates(xml_text):
    got_from = re.search(r"<TXMLSVFROM[^>]*>\s*(\d{8})\s*</TXMLSVFROM>", xml_text or "")
    got_to = re.search(r"<TXMLSVTO[^>]*>\s*(\d{8})\s*</TXMLSVTO>", xml_text or "")
    if not got_from and not got_to and "TXMLSVFROM" not in (xml_text or ""):
        return None
    return (got_from.group(1) if got_from else ""), (got_to.group(1) if got_to else "")


def _nearby_dates(value, step):
    """Dates Tally may accept near value: 31sts, 1sts and 2nds, going back (step -1) or forward (+1)."""
    day = datetime.strptime(value, "%Y%m%d").date()
    found = []
    probe = day
    while len(found) < 6:
        probe += timedelta(days=step)
        if probe.day in (1, 2, 31) and probe.strftime("%Y%m%d") not in found:
            found.append(probe.strftime("%Y%m%d"))
    return found


def fetch_exact_period(post, build, from_date, to_date, log=None):
    """post(xml) -> text; build(sv_from, sv_to) -> request xml whose collection includes PERIOD_ECHO_COMPUTE."""
    exact_from, exact_to = tally_request_date(from_date), tally_request_date(to_date)
    if not (exact_from.isdigit() and len(exact_from) == 8 and exact_to.isdigit() and len(exact_to) == 8):
        return post(build(exact_from, exact_to))
    starts = [exact_from] + _nearby_dates(exact_from, -1)
    ends = [exact_to] + _nearby_dates(exact_to, 1)
    i = j = 0
    while True:
        xml = post(build(starts[i], ends[j]))
        got = _echoed_dates(xml)
        if got is None:
            return xml
        from_ok, to_ok = got[0] == starts[i], got[1] == ends[j]
        if from_ok and to_ok:
            if log and (i or j):
                log(f"WARNING: Tally did not accept the period {format_tally_date(exact_from)} to {format_tally_date(exact_to)}; "
                    f"balances are for {format_tally_date(starts[i])} to {format_tally_date(ends[j])}.")
            return xml
        i += 0 if from_ok else 1
        j += 0 if to_ok else 1
        if i >= len(starts) or j >= len(ends):
            raise ValueError(f"Tally did not accept a period near {format_tally_date(exact_from)} to {format_tally_date(exact_to)}.")
# --- end of balances for the load period ---------------------------------------------


def cache_file_path(company, table_name, from_date, to_date, master_from=None, master_to=None):
    cache_root = os.path.join(os.getcwd(), ".tally_cache")
    key_text = "|".join([
        clean_text(company),
        table_name,
        clean_text(from_date),
        clean_text(to_date),
        clean_text(master_from),
        clean_text(master_to),
        "xml-v11",
    ])
    file_name = hashlib.sha1(key_text.encode("utf-8", errors="ignore")).hexdigest() + ".xml"
    return os.path.join(cache_root, file_name)


def remove_cached_chunk(company, table_name, chunk):
    path = cache_file_path(company, table_name, chunk["from_date"], chunk["to_date"], chunk.get("master_from"), chunk.get("master_to"))
    try:
        if os.path.exists(path):
            os.remove(path)
            return True
    except OSError:
        pass
    return False


def fetch_xml_cached(url, xml_text, company, table_name, chunk, log=None, context=None):
    """xml_text: request XML, or build(sv_from, sv_to) -> request XML, whose response is checked by fetch_verified."""
    label = chunk_label(chunk)

    def request_tally():
        if callable(xml_text):
            return fetch_verified(lambda text: post_to_tally(url, text, context=context), xml_text, chunk["from_date"], chunk["to_date"], log)
        return post_to_tally(url, xml_text, context=context)

    verbose = verbose_chunk_logging()
    if context:
        context.check_cancelled()
    if os.environ.get("TALLYXML_DISABLE_CACHE") == "1":
        if log and verbose:
            log(f"{table_name} {label}: cache disabled; requesting Tally.")
        return request_tally()
    path = cache_file_path(company, table_name, chunk["from_date"], chunk["to_date"], chunk.get("master_from"), chunk.get("master_to"))
    try:
        if os.path.exists(path):
            if log and verbose:
                size_kb = os.path.getsize(path) / 1024
                log(f"{table_name} {label}: cache hit ({size_kb:.1f} KB).")
            with open(path, "r", encoding="utf-8", errors="replace") as handle:
                return handle.read()
    except OSError:
        pass
    last_error = None
    for attempt in range(3):
        try:
            if context:
                context.check_cancelled()
            if log and verbose:
                log(f"{table_name} {label}: requesting Tally (attempt {attempt + 1}/3).")
            started = time.perf_counter()
            xml = request_tally()
            elapsed = time.perf_counter() - started
            if context:
                context.check_cancelled()
            try:
                os.makedirs(os.path.dirname(path), exist_ok=True)
                with open(path, "w", encoding="utf-8") as handle:
                    handle.write(xml)
            except OSError:
                pass
            if log and verbose:
                log(f"{table_name} {label}: received {len(xml) / 1024:.1f} KB in {elapsed:.1f}s and cached.")
            return xml
        except Exception as exc:
            if isinstance(exc, ExportCancelled):
                raise
            last_error = exc
            if log:
                log(f"{table_name} {label}: attempt {attempt + 1}/3 failed: {exc}")
            for _ in range(10 + attempt * 20):
                if context:
                    context.check_cancelled()
                time.sleep(0.1)
    raise last_error


def fetch_chunked_rows(url, company, from_date, to_date, table_name, build_request, parse_chunk, log=None, context=None, warnings=None):
    rows = []
    chunks = plan_export_chunks(url, company, from_date, to_date, log, context, warnings, table_name)
    if log:
        log(f"{table_name}: starting {len(chunks)} chunk(s).")
    incomplete_chunks = 0

    def split_masterid_chunk(chunk, display_name, cause=None):
        master_from = chunk.get("master_from")
        master_to = chunk.get("master_to")
        if master_from is None or master_to is None:
            if cause:
                raise cause
            raise ValueError("Cannot split chunk without a MasterID range.")
        master_from = int(master_from)
        master_to = int(master_to)
        if master_to - master_from <= 5:
            message = (
                "Voucher detail export failed for a very small MasterID range "
                f"({master_from}-{master_to}). This usually points to Tally data health issues "
                "or data exceptions in one of these vouchers. Resolve Tally data exceptions/rewrite data, "
                "then retry this utility."
            )
            if cause:
                raise ValueError(message) from cause
            raise ValueError(message)
        midpoint = (master_from + master_to) // 2
        if log:
            log(f"{table_name}: splitting MasterID range {master_from}-{master_to} into {master_from}-{midpoint} and {midpoint + 1}-{master_to}.")
        left_chunk = dict(chunk)
        left_chunk["master_to"] = midpoint
        left_chunk["expected_count"] = None
        right_chunk = dict(chunk)
        right_chunk["master_from"] = midpoint + 1
        right_chunk["expected_count"] = None
        process_chunk(left_chunk, f"{display_name}.1")
        process_chunk(right_chunk, f"{display_name}.2")

    def process_chunk(chunk, display_name):
        nonlocal incomplete_chunks
        if context:
            context.check_cancelled()
        detail_log = log and should_log_chunk_detail(display_name)
        chunk_from = chunk["from_date"]
        chunk_to = chunk["to_date"]
        try:
            if detail_log:
                log(f"{table_name}: {display_name} started ({chunk_label(chunk)}).")
            xml = fetch_xml_cached(url, lambda sv_from, sv_to: build_request(company, chunk_from, chunk_to, chunk.get("master_from"), chunk.get("master_to"), sv_from, sv_to),
                                   company, table_name, chunk, log, context)
            root = parse_xml_root(xml)
            if context:
                context.check_cancelled()
            status = clean_text(first_descendant_text(root, "STATUS"))
            if status == "0":
                error_text = first_descendant_text(root, "LINEERROR") or "Tally returned STATUS=0"
                raise ValueError(error_text)
            detail_header_count = count_voucher_headers(root)
            chunk_rows = parse_chunk(root, chunk_from, chunk_to)
            expected_count = chunk.get("expected_count")
            if chunk.get("master_from") is not None and expected_count is not None and detail_header_count and detail_header_count < expected_count:
                raise IncompleteChunkError(
                    f"MasterID-filtered response returned {detail_header_count} detail voucher header(s), "
                    f"but probe saw {expected_count} voucher header(s)."
                )
            rows.extend(chunk_rows)
            if detail_log:
                log(f"{table_name}: {display_name} parsed {len(chunk_rows)} row(s) from {detail_header_count} voucher header(s). Total rows: {len(rows)}.")
        except IncompleteChunkError as exc:
            incomplete_chunks += 1
            if detail_log:
                log(f"{table_name}: {display_name} incomplete: {exc}")
                if remove_cached_chunk(company, table_name, chunk):
                    log(f"{table_name}: removed incomplete cached MasterID response for {chunk_label(chunk)}.")
            else:
                remove_cached_chunk(company, table_name, chunk)
            split_masterid_chunk(chunk, display_name)
        except ExportCancelled:
            raise
        except Exception as exc:
            if log:
                log(f"{table_name}: {display_name} failed: {exc}")
            master_from = chunk.get("master_from")
            master_to = chunk.get("master_to")
            if master_from is not None and master_to is not None:
                split_masterid_chunk(chunk, display_name, exc)
                return
            start_date = parse_tally_date_value(chunk_from)
            end_date = parse_tally_date_value(chunk_to)
            if start_date and end_date and start_date < end_date:
                if log:
                    log(f"{table_name}: splitting failed chunk into daily requests.")
                for day_start, day_end in split_period(start_date, end_date, "daily"):
                    if context:
                        context.check_cancelled()
                    day_from = day_start.strftime("%Y%m%d")
                    day_to = day_end.strftime("%Y%m%d")
                    day_chunk = make_date_chunk(day_from, day_to)
                    xml = fetch_xml_cached(url, build_request(company, day_from, day_to, None, None), company, table_name, day_chunk, log, context)
                    day_rows = parse_chunk(parse_xml_root(xml), day_from, day_to)
                    rows.extend(day_rows)
                    if log:
                        log(f"{table_name}: daily chunk {format_tally_date(day_from)} parsed {len(day_rows)} row(s). Total rows: {len(rows)}.")
            else:
                raise

    for index, chunk in enumerate(chunks, start=1):
        process_chunk(chunk, f"chunk {index}/{len(chunks)}")
    if log:
        if incomplete_chunks:
            log(f"{table_name}: fallback summary: {incomplete_chunks} incomplete chunk(s) were split into smaller MasterID ranges.")
        log(f"{table_name}: completed with {len(rows)} row(s).")
    return rows


def fetch_chunked_rows_stream(url, company, from_date, to_date, table_name, build_request, parse_chunk, handle_rows, log=None, context=None, warnings=None):
    total_rows = 0
    chunks = plan_export_chunks(url, company, from_date, to_date, log, context, warnings, table_name)
    if log:
        log(f"{table_name}: starting {len(chunks)} chunk(s).")
    incomplete_chunks = 0

    def split_masterid_chunk(chunk, display_name, cause=None):
        master_from = chunk.get("master_from")
        master_to = chunk.get("master_to")
        if master_from is None or master_to is None:
            if cause:
                raise cause
            raise ValueError("Cannot split chunk without a MasterID range.")
        master_from = int(master_from)
        master_to = int(master_to)
        if master_to - master_from <= 5:
            message = (
                "Voucher detail export failed for a very small MasterID range "
                f"({master_from}-{master_to}). This usually points to Tally data health issues "
                "or data exceptions in one of these vouchers. Resolve Tally data exceptions/rewrite data, "
                "then retry this utility."
            )
            if cause:
                raise ValueError(message) from cause
            raise ValueError(message)
        midpoint = (master_from + master_to) // 2
        if log:
            log(f"{table_name}: splitting MasterID range {master_from}-{master_to} into {master_from}-{midpoint} and {midpoint + 1}-{master_to}.")
        left_chunk = dict(chunk)
        left_chunk["master_to"] = midpoint
        left_chunk["expected_count"] = None
        right_chunk = dict(chunk)
        right_chunk["master_from"] = midpoint + 1
        right_chunk["expected_count"] = None
        process_chunk(left_chunk, f"{display_name}.1")
        process_chunk(right_chunk, f"{display_name}.2")

    def process_chunk(chunk, display_name):
        nonlocal incomplete_chunks, total_rows
        if context:
            context.check_cancelled()
        detail_log = log and should_log_chunk_detail(display_name)
        chunk_from = chunk["from_date"]
        chunk_to = chunk["to_date"]
        try:
            if detail_log:
                log(f"{table_name}: {display_name} started ({chunk_label(chunk)}).")
            xml = fetch_xml_cached(url, lambda sv_from, sv_to: build_request(company, chunk_from, chunk_to, chunk.get("master_from"), chunk.get("master_to"), sv_from, sv_to),
                                   company, table_name, chunk, log, context)
            root = parse_xml_root(xml)
            if context:
                context.check_cancelled()
            status = clean_text(first_descendant_text(root, "STATUS"))
            if status == "0":
                error_text = first_descendant_text(root, "LINEERROR") or "Tally returned STATUS=0"
                raise ValueError(error_text)
            detail_header_count = count_voucher_headers(root)
            chunk_rows = parse_chunk(root, chunk_from, chunk_to)
            expected_count = chunk.get("expected_count")
            if chunk.get("master_from") is not None and expected_count is not None and detail_header_count and detail_header_count < expected_count:
                raise IncompleteChunkError(
                    f"MasterID-filtered response returned {detail_header_count} detail voucher header(s), "
                    f"but probe saw {expected_count} voucher header(s)."
                )
            written = int(handle_rows(chunk_rows) or 0)
            total_rows += written
            if detail_log:
                log(f"{table_name}: {display_name} parsed {len(chunk_rows)} row(s) from {detail_header_count} voucher header(s). Total rows: {total_rows}.")
        except IncompleteChunkError as exc:
            incomplete_chunks += 1
            if detail_log:
                log(f"{table_name}: {display_name} incomplete: {exc}")
                if remove_cached_chunk(company, table_name, chunk):
                    log(f"{table_name}: removed incomplete cached MasterID response for {chunk_label(chunk)}.")
            else:
                remove_cached_chunk(company, table_name, chunk)
            split_masterid_chunk(chunk, display_name)
        except ExportCancelled:
            raise
        except Exception as exc:
            if log:
                log(f"{table_name}: {display_name} failed: {exc}")
            master_from = chunk.get("master_from")
            master_to = chunk.get("master_to")
            if master_from is not None and master_to is not None:
                split_masterid_chunk(chunk, display_name, exc)
                return
            start_date = parse_tally_date_value(chunk_from)
            end_date = parse_tally_date_value(chunk_to)
            if start_date and end_date and start_date < end_date:
                if log:
                    log(f"{table_name}: splitting failed chunk into daily requests.")
                for day_start, day_end in split_period(start_date, end_date, "daily"):
                    if context:
                        context.check_cancelled()
                    day_from = day_start.strftime("%Y%m%d")
                    day_to = day_end.strftime("%Y%m%d")
                    day_chunk = make_date_chunk(day_from, day_to)
                    xml = fetch_xml_cached(url, build_request(company, day_from, day_to, None, None), company, table_name, day_chunk, log, context)
                    day_rows = parse_chunk(parse_xml_root(xml), day_from, day_to)
                    written = int(handle_rows(day_rows) or 0)
                    total_rows += written
                    if log:
                        log(f"{table_name}: daily chunk {format_tally_date(day_from)} parsed {len(day_rows)} row(s). Total rows: {total_rows}.")
            else:
                raise

    for index, chunk in enumerate(chunks, start=1):
        process_chunk(chunk, f"chunk {index}/{len(chunks)}")
    if log:
        if incomplete_chunks:
            log(f"{table_name}: fallback summary: {incomplete_chunks} incomplete chunk(s) were split into smaller MasterID ranges.")
        log(f"{table_name}: completed with {total_rows} row(s).")
    return total_rows


def build_ledger_request_xml(company, sv_from="", sv_to=""):
    static_vars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
    if company:
        static_vars.append(f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>")
    # Opening/closing balances are for this period (see fetch_exact_period).
    if sv_from and sv_to:
        static_vars.append(f"<SVFROMDATE TYPE='Date'>{escape(sv_from)}</SVFROMDATE><SVTODATE TYPE='Date'>{escape(sv_to)}</SVTODATE>")

    return (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        "<TYPE>COLLECTION</TYPE><ID>MyLedgers</ID></HEADER><BODY><DESC>"
        f"<STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES>"
        "<TDL><TDLMESSAGE>"
        "<COLLECTION NAME=\"MyLedgers\"><TYPE>Ledger</TYPE>"
        "<FETCH>Name, Parent, PartyGSTIN, MasterID, StartingFrom, CurrencyName, LedStateName, StateName, OpeningBalance, ClosingBalance, IncomeTaxNumber</FETCH>"
        "<COMPUTE>PrimaryGroup:$_PrimaryGroup</COMPUTE>"
        "<COMPUTE>CurrencyFormalName:$FormalName:Currency:$CurrencyName</COMPUTE>"
        "<COMPUTE>CurrencySymbol:$UnicodeSymbol:Currency:$CurrencyName</COMPUTE>"
        "<COMPUTE>CurrencyOriginalSymbol:$OriginalSymbol:Currency:$CurrencyName</COMPUTE>"
        f"{PERIOD_ECHO_COMPUTE if sv_from and sv_to else ''}"
        "</COLLECTION>"
        "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )


def masterid_filter_xml(master_from=None, master_to=None):
    if master_from is None or master_to is None:
        return "", ""
    try:
        master_from = int(master_from)
        master_to = int(master_to)
    except (TypeError, ValueError):
        return "", ""
    collection_filter = "<FILTER>MasterIdRange</FILTER>"
    formula = f"<SYSTEM TYPE=\"Formulae\" NAME=\"MasterIdRange\">$MasterID &gt;= {master_from} AND $MasterID &lt;= {master_to}</SYSTEM>"
    return collection_filter, formula


# Voucher ledger entries: the WALK collection is exported through a TYPE=Data report
# (Form/Part/Line/Field) instead of a TYPE=Collection object dump. Each field reproduces the
# value the collection export produced (dates yyyymmdd, signed plain amounts), so
# parse_flat_vouchers reads exactly what it read before. The four per-entry ledger values
# (MasterID, Parent, Primary Group, Ledger GSTIN) are no longer looked up by Tally for every
# entry; fill_ledger_lookups adds them from the ledger export (see build_ledger_lookup).
VOUCHER_ROWS_TDL = (
    "<REPORT NAME='TXMLVoucherRowsReport'><FORMS>TXMLVoucherRowsReport</FORMS></REPORT><FORM NAME='TXMLVoucherRowsReport'>"
    "<PARTS>TXMLVoucherRowsReport</PARTS><XMLTAG>DATA</XMLTAG></FORM><PART NAME='TXMLVoucherRowsReport'><LINES>TXMLVoucherRowsReport</LINES>"
    "<REPEAT>TXMLVoucherRowsReport : TXMLFlatVoucherRows</REPEAT><SCROLLED>Vertical</SCROLLED></PART><LINE NAME='TXMLVoucherRowsReport'>"
    "<FIELDS>TXMLF0,TXMLF1,TXMLF2,TXMLF3,TXMLF4,TXMLF5,TXMLF6,TXMLF7,TXMLF8,TXMLF9,TXMLF10,TXMLF11,TXMLF12,TXMLF13,TXMLF14,TXMLF15</FIELDS><XMLTAG>ROW</XMLTAG>"
    "</LINE><FIELD NAME='TXMLF0'><SET>$LedgerName</SET><XMLTAG>LEDGERNAME</XMLTAG></FIELD><FIELD NAME='TXMLF1'><SET>if $$IsEmpty:$Amount then &quot;&quot; "
    "else if ($$IsDebit:$Amount AND NOT (NOT "
    "$$IsEqual:($$String:$Amount:&quot;NoComma&quot;):($$StringFindAndReplace:($$String:$Amount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot;))) OR "
    "(NOT $$IsDebit:$Amount AND (NOT "
    "$$IsEqual:($$String:$Amount:&quot;NoComma&quot;):($$StringFindAndReplace:($$String:$Amount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot;))) then "
    "&quot;-&quot; + $$StringFindAndReplace:($$String:$Amount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot; else "
    "$$StringFindAndReplace:($$String:$Amount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot;</SET><XMLTAG>AMOUNT</XMLTAG></FIELD><FIELD NAME='TXMLF2'>"
    "<SET>$IsDeemedPositive</SET><XMLTAG>ISDEEMEDPOSITIVE</XMLTAG></FIELD><FIELD NAME='TXMLF3'><SET>$$PyrlYYYYMMDDFormat:$TXMLDate:&quot;&quot;</SET>"
    "<XMLTAG>TXMLDATE</XMLTAG></FIELD><FIELD NAME='TXMLF4'><SET>$TXMLVoucherTypeName</SET><XMLTAG>TXMLVOUCHERTYPENAME</XMLTAG></FIELD><FIELD NAME='TXMLF5'>"
    "<SET>$TXMLVoucherNumber</SET><XMLTAG>TXMLVOUCHERNUMBER</XMLTAG></FIELD><FIELD NAME='TXMLF6'><SET>$TXMLPartyLedgerName</SET>"
    "<XMLTAG>TXMLPARTYLEDGERNAME</XMLTAG></FIELD><FIELD NAME='TXMLF7'><SET>$TXMLPartyGSTIN</SET><XMLTAG>TXMLPARTYGSTIN</XMLTAG></FIELD><FIELD "
    "NAME='TXMLF8'><SET>$TXMLVoucherNarration</SET><XMLTAG>TXMLVOUCHERNARRATION</XMLTAG></FIELD><FIELD NAME='TXMLF9'>"
    "<SET>$$StringFindAndReplace:($$String:$TXMLSignedAmount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;-&quot;</SET><XMLTAG>TXMLSIGNEDAMOUNT</XMLTAG>"
    "</FIELD><FIELD NAME='TXMLF10'><SET>$$StringFindAndReplace:($$String:$TXMLDebitAmount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;-&quot;</SET>"
    "<XMLTAG>TXMLDEBITAMOUNT</XMLTAG></FIELD><FIELD NAME='TXMLF11'>"
    "<SET>$$StringFindAndReplace:($$String:$TXMLCreditAmount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;-&quot;</SET><XMLTAG>TXMLCREDITAMOUNT</XMLTAG>"
    "</FIELD><FIELD NAME='TXMLF12'><SET>$TXMLDrCr</SET><XMLTAG>TXMLDRCR</XMLTAG></FIELD><FIELD NAME='TXMLF13'><SET>$TXMLStatusOptional</SET>"
    "<XMLTAG>TXMLSTATUSOPTIONAL</XMLTAG></FIELD><FIELD NAME='TXMLF14'><SET>$TXMLCompanyName</SET><XMLTAG>TXMLCOMPANYNAME</XMLTAG></FIELD><FIELD NAME='TXMLF15'><SET>$TXMLVoucherKey</SET><XMLTAG>TXMLVOUCHERKEY</XMLTAG></FIELD><COLLECTION "
    "NAME='TXMLBaseVouchers'><TYPE>Voucher</TYPE><FETCH>Date, VoucherTypeName, VoucherNumber, Narration, PartyLedgerName, PartyGSTIN, IsOptional</FETCH>"
    "<FILTER>TXMLInPeriod</FILTER></COLLECTION><COLLECTION NAME='TXMLFlatVoucherRows'><SOURCECOLLECTION>TXMLBaseVouchers</SOURCECOLLECTION><WALK>All "
    "Ledger Entries</WALK><FETCH>LedgerName, Amount, IsDeemedPositive, TXMLDate, TXMLVoucherTypeName, TXMLVoucherNumber, TXMLPartyLedgerName, "
    "TXMLPartyGSTIN, TXMLVoucherNarration, TXMLSignedAmount, TXMLDebitAmount, TXMLCreditAmount, TXMLDrCr, TXMLStatusOptional, TXMLCompanyName, TXMLVoucherKey</FETCH><COMPUTE>TXMLVoucherKey:$..MasterID</COMPUTE>"
    "<COMPUTE>TXMLDate:$..Date</COMPUTE><COMPUTE>TXMLVoucherTypeName:$..VoucherTypeName</COMPUTE><COMPUTE>TXMLVoucherNumber:$..VoucherNumber</COMPUTE>"
    "<COMPUTE>TXMLPartyLedgerName:If NOT $$IsEmpty:$..PartyLedgerName Then $..PartyLedgerName Else &quot;N/A&quot;</COMPUTE>"
    "<COMPUTE>TXMLPartyGSTIN:$..PartyGSTIN</COMPUTE><COMPUTE>TXMLVoucherNarration:$..Narration</COMPUTE><COMPUTE>TXMLSignedAmount:If ($IsDeemedPositive OR "
    "$Amount &lt; 0) Then $$Abs:$Amount * -1 Else $$Abs:$Amount</COMPUTE><COMPUTE>TXMLDebitAmount:If ($IsDeemedPositive OR $Amount &lt; 0) Then "
    "$$Abs:$Amount Else 0</COMPUTE><COMPUTE>TXMLCreditAmount:If ($IsDeemedPositive OR $Amount &lt; 0) Then 0 Else $$Abs:$Amount</COMPUTE>"
    "<COMPUTE>TXMLDrCr:If ($IsDeemedPositive OR $Amount &lt; 0) Then &quot;Dr&quot; Else &quot;Cr&quot;</COMPUTE><COMPUTE>TXMLStatusOptional:If "
    "$..IsOptional Then &quot;Yes&quot; Else &quot;No&quot;</COMPUTE><COMPUTE>TXMLCompanyName:##SVCurrentCompany</COMPUTE></COLLECTION>"
)


def build_flat_voucher_request_xml(company, from_date, to_date, master_from=None, master_to=None, sv_from=None, sv_to=None):
    static_vars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
    if company:
        static_vars.append(f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>")
    if not sv_from or not sv_to:
        sv_from, sv_to = safe_period(from_date, to_date)
    static_vars.append(f"<SVFROMDATE TYPE='Date'>{escape(sv_from)}</SVFROMDATE>")
    static_vars.append(f"<SVTODATE TYPE='Date'>{escape(sv_to)}</SVTODATE>")
    collection_filter, filter_formula = masterid_filter_xml(master_from, master_to)
    tdl = with_period_echo(VOUCHER_ROWS_TDL, "TXMLVoucherRowsReport").replace("<FILTER>TXMLInPeriod</FILTER>", "<FILTER>TXMLInPeriod</FILTER>" + collection_filter, 1)

    return (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        "<TYPE>DATA</TYPE><ID>TXMLVoucherRowsReport</ID></HEADER><BODY><DESC>"
        f"<STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES>"
        f"<TDL><TDLMESSAGE>{tdl}{period_filter_xml(from_date, to_date)}{filter_formula}</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )


def build_stock_item_request_xml(company, from_date="", to_date=""):
    static_vars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
    if company:
        static_vars.append(f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>")
    # Pass the period explicitly: without it Tally values stock over whatever period an
    # earlier request left behind (see fetch_exact_period).
    echo = PERIOD_ECHO_COMPUTE if parse_tally_date_value(from_date) and parse_tally_date_value(to_date) else ""
    if echo:
        static_vars.append(f"<SVFROMDATE TYPE='Date'>{escape(tally_request_date(from_date))}</SVFROMDATE>")
        static_vars.append(f"<SVTODATE TYPE='Date'>{escape(tally_request_date(to_date))}</SVTODATE>")

    return (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        "<TYPE>COLLECTION</TYPE><ID>MyStockItems</ID></HEADER><BODY><DESC>"
        f"<STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES>"
        "<TDL><TDLMESSAGE>"
        "<COLLECTION NAME=\"MyStockItems\"><TYPE>StockItem</TYPE>"
        "<FETCH>Name, Parent, Category, LedgerName, OpeningBalance, OpeningValue, BasicValue, BasicQty, OpeningRate</FETCH>"
        "<COMPUTE>ClosingBalance:$_ClosingBalance</COMPUTE>"
        "<COMPUTE>ClosingValue:$_ClosingValue</COMPUTE>"
        "<COMPUTE>ClosingRate:$_ClosingRate</COMPUTE>"
        f"{echo}"
        "</COLLECTION>"
        "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )


# Inventory entries: same WALK, exported as a TYPE=Data report. Amounts are signed
# base-currency values (forex lines included); the rate is the base-currency rate.
INVENTORY_ROWS_TDL = (
    "<REPORT NAME='TXMLInventoryRowsReport'><FORMS>TXMLInventoryRowsReport</FORMS></REPORT><FORM NAME='TXMLInventoryRowsReport'>"
    "<PARTS>TXMLInventoryRowsReport</PARTS><XMLTAG>DATA</XMLTAG></FORM><PART NAME='TXMLInventoryRowsReport'><LINES>TXMLInventoryRowsReport</LINES>"
    "<REPEAT>TXMLInventoryRowsReport : TXMLFlatInventoryRows</REPEAT><SCROLLED>Vertical</SCROLLED></PART><LINE NAME='TXMLInventoryRowsReport'>"
    "<FIELDS>TXMLF0,TXMLF1,TXMLF2,TXMLF3,TXMLF4,TXMLF5,TXMLF6,TXMLF7,TXMLF8,TXMLF9,TXMLF10,TXMLF11,TXMLF12</FIELDS><XMLTAG>ROW</XMLTAG></LINE><FIELD "
    "NAME='TXMLF0'><SET>$StockItemName</SET><XMLTAG>STOCKITEMNAME</XMLTAG></FIELD><FIELD NAME='TXMLF1'><SET>if $$IsEmpty:$BilledQty then &quot;&quot; else "
    "$$StringFindAndReplace:(&quot; &quot; + $$String:$BilledQty:&quot;NoComma&quot;):&quot; (-)&quot;:&quot;-&quot;</SET><XMLTAG>BILLEDQTY</XMLTAG>"
    "</FIELD><FIELD NAME='TXMLF2'><SET>if $$IsEmpty:$Rate then &quot;&quot; else $$String:($$BaseValue:$Rate):&quot;NoComma&quot;</SET>"
    "<XMLTAG>RATE</XMLTAG></FIELD><FIELD NAME='TXMLF3'><SET>if $$IsEmpty:$Amount then &quot;&quot; else if ($$IsDebit:$Amount AND NOT (NOT "
    "$$IsEqual:($$String:$Amount:&quot;NoComma&quot;):($$StringFindAndReplace:($$String:$Amount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot;))) OR "
    "(NOT $$IsDebit:$Amount AND (NOT "
    "$$IsEqual:($$String:$Amount:&quot;NoComma&quot;):($$StringFindAndReplace:($$String:$Amount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot;))) then "
    "&quot;-&quot; + $$StringFindAndReplace:($$String:$Amount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot; else "
    "$$StringFindAndReplace:($$String:$Amount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot;</SET><XMLTAG>AMOUNT</XMLTAG></FIELD><FIELD NAME='TXMLF4'>"
    "<SET>$$PyrlYYYYMMDDFormat:$TXMLDate:&quot;&quot;</SET><XMLTAG>TXMLDATE</XMLTAG></FIELD><FIELD NAME='TXMLF5'><SET>$TXMLVoucherTypeName</SET>"
    "<XMLTAG>TXMLVOUCHERTYPENAME</XMLTAG></FIELD><FIELD NAME='TXMLF6'><SET>$TXMLVoucherNumber</SET><XMLTAG>TXMLVOUCHERNUMBER</XMLTAG></FIELD><FIELD "
    "NAME='TXMLF7'><SET>$TXMLVoucherNarration</SET><XMLTAG>TXMLVOUCHERNARRATION</XMLTAG></FIELD><FIELD NAME='TXMLF8'><SET>$TXMLCompanyName</SET>"
    "<XMLTAG>TXMLCOMPANYNAME</XMLTAG></FIELD><FIELD NAME='TXMLF9'><SET>if $$IsEmpty:$TXMLSignedQty then &quot;&quot; else $$StringFindAndReplace:(&quot; "
    "&quot; + $$String:$TXMLSignedQty:&quot;NoComma&quot;):&quot; (-)&quot;:&quot;-&quot;</SET><XMLTAG>TXMLSIGNEDQTY</XMLTAG></FIELD><FIELD NAME='TXMLF10'>"
    "<SET>if $$IsEmpty:$TXMLSignedAmount then &quot;&quot; else if ($$IsDebit:$TXMLSignedAmount AND NOT (NOT "
    "$$IsEqual:($$String:$TXMLSignedAmount:&quot;NoComma&quot;):($$StringFindAndReplace:($$String:$TXMLSignedAmount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot;))) "
    "OR (NOT $$IsDebit:$TXMLSignedAmount AND (NOT "
    "$$IsEqual:($$String:$TXMLSignedAmount:&quot;NoComma&quot;):($$StringFindAndReplace:($$String:$TXMLSignedAmount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot;))) "
    "then &quot;-&quot; + $$StringFindAndReplace:($$String:$TXMLSignedAmount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot; else "
    "$$StringFindAndReplace:($$String:$TXMLSignedAmount:&quot;NoComma&quot;):&quot;(-)&quot;:&quot;&quot;</SET><XMLTAG>TXMLSIGNEDAMOUNT</XMLTAG></FIELD>"
    "<FIELD NAME='TXMLF11'><SET>$TXMLGodownName</SET><XMLTAG>TXMLGODOWNNAME</XMLTAG></FIELD><FIELD NAME='TXMLF12'><SET>$TXMLBatchName</SET>"
    "<XMLTAG>TXMLBATCHNAME</XMLTAG></FIELD><COLLECTION NAME='TXMLBaseInventoryVouchers'><TYPE>Voucher</TYPE><FETCH>Date, VoucherTypeName, VoucherNumber, "
    "Narration</FETCH><FILTER>TXMLInPeriod</FILTER></COLLECTION><COLLECTION NAME='TXMLFlatInventoryRows'>"
    "<SOURCECOLLECTION>TXMLBaseInventoryVouchers</SOURCECOLLECTION><WALK>All Inventory Entries</WALK><FETCH>StockItemName, BilledQty, Rate, Amount, "
    "TXMLDate, TXMLVoucherTypeName, TXMLVoucherNumber, TXMLVoucherNarration, TXMLCompanyName, TXMLSignedQty, TXMLSignedAmount, TXMLGodownName, "
    "TXMLBatchName</FETCH><COMPUTE>TXMLDate:$..Date</COMPUTE><COMPUTE>TXMLVoucherTypeName:$..VoucherTypeName</COMPUTE>"
    "<COMPUTE>TXMLVoucherNumber:$..VoucherNumber</COMPUTE><COMPUTE>TXMLVoucherNarration:$..Narration</COMPUTE>"
    "<COMPUTE>TXMLCompanyName:##SVCurrentCompany</COMPUTE><COMPUTE>TXMLSignedQty:If $IsDeemedPositive Then $$Abs:$BilledQty Else $$Abs:$BilledQty * "
    "-1</COMPUTE><COMPUTE>TXMLSignedAmount:If $IsDeemedPositive Then $$Abs:$Amount Else $$Abs:$Amount * -1</COMPUTE>"
    "<COMPUTE>TXMLGodownName:$GodownName</COMPUTE><COMPUTE>TXMLBatchName:$BatchName</COMPUTE></COLLECTION>"
)


def build_flat_inventory_entries_request_xml(company, from_date, to_date, master_from=None, master_to=None, sv_from=None, sv_to=None):
    static_vars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
    if company:
        static_vars.append(f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>")
    if not sv_from or not sv_to:
        sv_from, sv_to = safe_period(from_date, to_date)
    static_vars.append(f"<SVFROMDATE TYPE='Date'>{escape(sv_from)}</SVFROMDATE>")
    static_vars.append(f"<SVTODATE TYPE='Date'>{escape(sv_to)}</SVTODATE>")
    collection_filter, filter_formula = masterid_filter_xml(master_from, master_to)
    tdl = with_period_echo(INVENTORY_ROWS_TDL, "TXMLInventoryRowsReport").replace("<FILTER>TXMLInPeriod</FILTER>", "<FILTER>TXMLInPeriod</FILTER>" + collection_filter, 1)

    return (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        "<TYPE>DATA</TYPE><ID>TXMLInventoryRowsReport</ID></HEADER><BODY><DESC>"
        f"<STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES>"
        f"<TDL><TDLMESSAGE>{tdl}{period_filter_xml(from_date, to_date)}{filter_formula}</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )


def get_company_info(host, port, context=None):
    url = f"http://{host}:{port}"
    xml = (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        "<TYPE>COLLECTION</TYPE><ID>MyCompanyInfo</ID></HEADER><BODY><DESC>"
        "<STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT></STATICVARIABLES>"
        "<TDL><TDLMESSAGE>"
        "<COLLECTION NAME=\"MyCompanyInfo\"><TYPE>Company</TYPE>"
        "<FETCH>Name, StartingFrom, EndingAt, Guid</FETCH>"
        "<FILTER>IsActiveCompany</FILTER>"
        "</COLLECTION>"
        "<SYSTEM TYPE=\"Formulae\" NAME=\"IsActiveCompany\">$Name = ##SVCURRENTCOMPANY</SYSTEM>"
        "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )
    response = (context.session if context else requests).post(url, data=xml.encode("utf-8"), timeout=10)
    if context:
        context.check_cancelled()
    response.raise_for_status()
    root = ET.fromstring(xml_cleanup(response.text).encode("utf-8"))

    for cmp in root.iter():
        if strip_ns(cmp.tag).upper() == "COMPANY":
            name = clean_text(cmp.get("NAME")) or direct_child_text(cmp, "NAME")
            start = direct_child_text(cmp, "STARTINGFROM")
            end = direct_child_text(cmp, "ENDINGAT")
            if name:
                return name, start, end

    return "", "", ""


def fetch_tally_metadata(url, company, context=None):
    static_vars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
    if company:
        static_vars.append(f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>")

    vtype_xml = (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        "<TYPE>COLLECTION</TYPE><ID>AllVoucherTypes</ID></HEADER><BODY><DESC>"
        f"<STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES>"
        "<TDL><TDLMESSAGE>"
        "<COLLECTION NAME=\"AllVoucherTypes\"><TYPE>VoucherType</TYPE><FETCH>Name, Parent</FETCH></COLLECTION>"
        "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )

    group_xml = (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        "<TYPE>COLLECTION</TYPE><ID>AllGroups</ID></HEADER><BODY><DESC>"
        f"<STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES>"
        "<TDL><TDLMESSAGE>"
        "<COLLECTION NAME=\"AllGroups\"><TYPE>Group</TYPE><FETCH>Name, Parent, Nature, _PrimaryGroup</FETCH></COLLECTION>"
        "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )

    vtype_map = {}
    group_map = {}

    try:
        root_v = parse_xml_root(post_to_tally(url, vtype_xml, context=context))
        for vt in root_v.iter():
            if strip_ns(vt.tag).upper() == "VOUCHERTYPE":
                name = canonical_voucher_type_name(one_line(vt.get("NAME")) or direct_child_text(vt, "NAME"))
                parent = canonical_voucher_type_name(direct_child_text(vt, "PARENT"))
                if name:
                    vtype_map[name] = parent or name

        root_g = parse_xml_root(post_to_tally(url, group_xml, context=context))
        for grp in root_g.iter():
            if strip_ns(grp.tag).upper() == "GROUP":
                name = direct_child_text(grp, "NAME")
                parent = direct_child_text(grp, "PARENT")
                nature = direct_child_text(grp, "NATURE")
                primary = direct_child_text(grp, "_PRIMARYGROUP")
                if name:
                    group_map[name] = {
                        "Parent": parent,
                        "Nature": nature,
                        "PrimaryGroup": primary,
                    }

        base_types = set(PREDEFINED_VOUCHER_TYPES)
        for _ in range(5):
            for vt_name, parent_name in list(vtype_map.items()):
                if parent_name and parent_name not in base_types and parent_name in vtype_map:
                    vtype_map[vt_name] = vtype_map[parent_name]

        for _ in range(5):
            for _, g_info in group_map.items():
                parent = g_info.get("Parent")
                if parent and not g_info.get("Nature") and parent in group_map:
                    g_info["Nature"] = group_map[parent].get("Nature")
                if parent and not g_info.get("PrimaryGroup") and parent in group_map:
                    g_info["PrimaryGroup"] = group_map[parent].get("PrimaryGroup")
    except ExportCancelled:
        raise
    except Exception:
        pass

    return vtype_map, group_map


def parse_ledgers(root, group_map=None):
    ledger_rows = []
    ledger_lookup = {}
    group_map = group_map or {}

    for elem in root.iter():
        if strip_ns(elem.tag).upper() != "LEDGER":
            continue

        name = one_line(elem.get("NAME")) or direct_child_text(elem, "NAME")
        if not name:
            continue

        parent = direct_child_text(elem, "PARENT")
        g_info = group_map.get(parent, {})
        nature_of_group = g_info.get("Nature", "")
        primary_group = g_info.get("PrimaryGroup", "") or first_non_empty_text(elem, ["PRIMARYGROUP"]) or first_descendant_text(elem, "PRIMARYGROUP")

        row = {
            "MasterID": clean_text(elem.get("MASTERID")) or direct_child_text(elem, "MASTERID"),
            "Name": name,
            "PrimaryGroup": primary_group,
            "Nature": "",
            "NatureOfGroup": nature_of_group,
            "PAN": first_non_empty_text(elem, ["INCOMETAXNUMBER", "PAN"]) or first_descendant_text(elem, "INCOMETAXNUMBER"),
            "StartingFrom": first_non_empty_text(elem, ["STARTINGFROM"]) or first_descendant_text(elem, "STARTINGFROM"),
            "CurrencyNameRaw": first_non_empty_text(elem, ["CURRENCYNAME"]) or first_descendant_text(elem, "CURRENCYNAME"),
            "CurrencyFormalNameRaw": first_non_empty_text(elem, ["CURRENCYFORMALNAME"]) or first_descendant_text(elem, "CURRENCYFORMALNAME"),
            "CurrencySymbolRaw": first_non_empty_text(elem, ["CURRENCYSYMBOL"]) or first_descendant_text(elem, "CURRENCYSYMBOL"),
            "CurrencyOriginalSymbolRaw": first_non_empty_text(elem, ["CURRENCYORIGINALSYMBOL"]) or first_descendant_text(elem, "CURRENCYORIGINALSYMBOL"),
            "StateName": first_non_empty_text(elem, ["LEDSTATENAME", "STATENAME"]) or first_descendant_text(elem, "STATENAME"),
            "Parent": parent,
            "PartyGSTIN": first_non_empty_text(elem, ["PARTYGSTIN", "GSTIN"]) or first_descendant_text(elem, "PARTYGSTIN"),
            "OpeningBalance": to_float(first_non_empty_text(elem, ["OPENINGBALANCE"]) or first_descendant_text(elem, "OPENINGBALANCE")),
            "ClosingBalance": to_float(first_non_empty_text(elem, ["CLOSINGBALANCE"]) or first_descendant_text(elem, "CLOSINGBALANCE")),
        }
        ledger_rows.append(row)
        ledger_lookup[name] = row

    for row in ledger_rows:
        if not row["PrimaryGroup"]:
            row["PrimaryGroup"] = ledger_primary_group(row["Name"], ledger_lookup)

        pg = row["PrimaryGroup"]
        if not row["NatureOfGroup"] and pg:
            pg_info = group_map.get(pg, {})
            row["NatureOfGroup"] = pg_info.get("Nature", "")

        if row["NatureOfGroup"]:
            n_val = row["NatureOfGroup"].lower()
            if n_val in ["assets", "liabilities"]:
                row["Nature"] = "BS"
            elif n_val in ["income", "expenses"]:
                row["Nature"] = "PL"

        if not row["Nature"] and pg:
            row["Nature"], row["NatureOfGroup"] = nature_from_primary_group(pg)

        currency_key = clean_text(row.get("CurrencyFormalNameRaw") or row.get("CurrencyNameRaw")).upper()
        row["CurrencyName"] = CURRENCY_SYMBOL_FALLBACKS.get(currency_key, clean_text(row.get("CurrencySymbolRaw") or row.get("CurrencyOriginalSymbolRaw")))

    return [{column: row.get(column, "") for column in LEDGER_COLUMNS} for row in sorted(ledger_rows, key=lambda item: (int(item.get("MasterID") or 0), item.get("Name", "")))]


LEDGER_LOOKUP_TAGS = {
    "TXMLENTRYLEDGERMASTERID": "MASTERID",
    "TXMLENTRYPARENTLEDGER": "PARENT",
    "TXMLENTRYPRIMARYGROUP": "PRIMARYGROUP",
    "TXMLENTRYLEDGERGSTIN": "PARTYGSTIN",
    "TXMLENTRYLEDGERPAN": "INCOMETAXNUMBER",
}


def build_ledger_lookup(ledger_root):
    """Ledger values per ledger name exactly as stored (untrimmed): names can differ only by a
    trailing space or line break, and Tally's own lookup tells those apart."""
    lookup = {}
    for elem in ledger_root.iter():
        if strip_ns(elem.tag).upper() != "LEDGER":
            continue
        name = elem.get("NAME")
        if name is None or not name.strip():
            child = elem.find("NAME")
            name = child.text if child is not None and child.text else ""
        if not name.strip() or name in lookup:
            continue
        lookup[name] = {tag: direct_child_text(elem, source) for tag, source in LEDGER_LOOKUP_TAGS.items()}
    return lookup


def fill_ledger_lookups(root, lookup):
    """Add the per-entry ledger tags the old collection request computed in Tally."""
    for elem in root.iter():
        if strip_ns(elem.tag).upper() != "ROW":
            continue
        name_elem = elem.find("LEDGERNAME")
        values = lookup.get(name_elem.text if name_elem is not None and name_elem.text else "", {})
        for tag in LEDGER_LOOKUP_TAGS:
            ET.SubElement(elem, tag).text = values.get(tag, "")
    return root


# --- ContraLedger ----------------------------------------------------------------------
# The other side of each voucher line, worked out per voucher. Lines are grouped by the
# voucher's MasterID (VoucherMasterID), never by voucher number, which can repeat or be blank.
# Ledgers on each side are totalled by name.
#   one ledger on each side    -> each line shows the other ledger's name
#   one debit, several credits -> the debit line lists "A 2,50,000.00; B 2,50,000.00",
#                                 each credit line shows the debit ledger (and the mirror case)
#   several on both sides      -> every line shows the whole entry: "Dr X ...; Cr P ..."
# A voucher with lines on one side only gets no contra.
def indian_amount(value):
    text = f"{abs(Decimal(str(value))).quantize(Decimal('0.01'))}"
    whole, fraction = text.split(".")
    if len(whole) > 3:
        head, groups = whole[:-3], []
        while len(head) > 2:
            groups.insert(0, head[-2:])
            head = head[:-2]
        whole = ",".join([head] + groups + [whole[-3:]])
    return f"{whole}.{fraction}"


def set_contra_ledgers(rows):
    groups = {}
    for row in rows:
        row["ContraLedger"] = ""
        if row.get("VoucherMasterID"):
            groups.setdefault(row["VoucherMasterID"], []).append(row)
    for lines in groups.values():
        debits, credits = {}, {}
        for row in lines:
            side = debits if row["Amount"] < 0 else credits
            side[row["LedgerName"]] = side.get(row["LedgerName"], Decimal("0")) + abs(Decimal(str(row["Amount"])))
        if not debits or not credits:
            continue

        def side_text(side, prefix):
            return "; ".join(f"{prefix}{name} {indian_amount(amount)}" for name, amount in side.items())

        if len(debits) > 1 and len(credits) > 1:
            whole_entry = side_text(debits, "Dr ") + "; " + side_text(credits, "Cr ")
            for row in lines:
                row["ContraLedger"] = whole_entry
            continue
        for row in lines:
            other = credits if row["Amount"] < 0 else debits
            row["ContraLedger"] = next(iter(other)) if len(other) == 1 else side_text(other, "")
    return rows
# --- end of ContraLedger ---------------------------------------------------------------


def parse_flat_vouchers(root, ledger_meta, company, from_date, to_date, vtype_map=None, diagnostics=None):
    rows = []
    formatted_from_date = format_tally_date(from_date)
    formatted_to_date = format_tally_date(to_date)
    vtype_map = vtype_map or {}

    for elem in root.iter():
        ledger_name = direct_child_text(elem, "LEDGERNAME")
        raw_amount = to_decimal(direct_child_text(elem, "AMOUNT"))
        amount_value = to_decimal(first_non_empty_text(elem, ["TXMLSIGNEDAMOUNT", "SIGNEDAMOUNT", "AMOUNT"]))
        if not ledger_name or (amount_value == 0 and raw_amount == 0):
            continue

        voucher_type = canonical_voucher_type_name(first_non_empty_text(elem, ["TXMLVOUCHERTYPENAME", "VOUCHERTYPENAME"]))
        base_v_type = canonical_voucher_type_name(vtype_map.get(voucher_type, voucher_type))
        voucher_category = voucher_category_from_base_type(base_v_type)
        voucher_date = format_tally_date(first_non_empty_text(elem, ["TXMLDATE", "DATE"]))
        voucher_number = first_non_empty_text(elem, ["TXMLVOUCHERNUMBER", "VOUCHERNUMBER"])
        voucher_narration = first_non_empty_text(elem, ["TXMLVOUCHERNARRATION", "NARRATION", "VOUCHERNARRATION"])
        party_ledger_name = first_non_empty_text(elem, ["TXMLPARTYLEDGERNAME", "PARTYLEDGERNAME"]) or "N/A"
        voucher_gstin = first_non_empty_text(elem, ["TXMLPARTYGSTIN", "PARTYGSTIN"])
        is_optional = first_non_empty_text(elem, ["TXMLSTATUSOPTIONAL", "STATUSOPTIONAL", "ISOPTIONAL"])
        if is_optional.upper() == "YES":
            is_optional = "Yes"
        elif is_optional.upper() == "NO":
            is_optional = "No"

        base_amount = abs(raw_amount or amount_value)
        # Dr/Cr follows the sign of the raw amount (negative = Dr), as Tally posts it. IsDeemedPositive only
        # gives the side the line was keyed on: a debit-side line keyed with a negative value is a credit.
        if raw_amount != 0:
            is_debit = raw_amount < 0
        else:
            is_debit = direct_child_text(elem, "ISDEEMEDPOSITIVE").upper() == "YES" or amount_value < 0
        signed_amount = base_amount * (Decimal("-1") if is_debit else Decimal("1"))
        dr_cr = "Dr" if signed_amount < 0 else "Cr"
        debit_amount = base_amount if signed_amount < 0 else Decimal("0.00")
        credit_amount = base_amount if signed_amount > 0 else Decimal("0.00")

        meta = ledger_meta.get(ledger_name, {})
        primary_group = first_non_empty_text(elem, ["TXMLENTRYPRIMARYGROUP", "ENTRYPRIMARYGROUP", "PRIMARYGROUP"]) or meta.get("PrimaryGroup", "")
        nature = meta.get("Nature", "")
        nature_of_group = meta.get("NatureOfGroup", "")
        if not nature and primary_group:
            nature, nature_of_group = nature_from_primary_group(primary_group)

        header_key = f"{voucher_date}|{voucher_type}|{voucher_number}|{ledger_name}|{len(rows)}"
        rows.append({
            "Date": voucher_date,
            "VoucherTypeName": voucher_type,
            "BaseVoucherType": base_v_type,
            "VoucherNumber": voucher_number,
            "LedgerName": ledger_name,
            "MasterID": first_non_empty_text(elem, ["TXMLENTRYLEDGERMASTERID", "ENTRYLEDGERMASTERID", "LEDMASTERID"]) or meta.get("MasterID", ""),
            "Amount": float(signed_amount),
            "DrCr": dr_cr,
            "DebitAmount": float(debit_amount),
            "CreditAmount": float(credit_amount),
            "ParentLedger": first_non_empty_text(elem, ["TXMLENTRYPARENTLEDGER", "ENTRYPARENTLEDGER", "PARENTLEDGER"]) or meta.get("Parent", ""),
            "PrimaryGroup": primary_group,
            "Nature": nature,
            "NatureOfGroup": nature_of_group,
            "PAN": direct_child_text(elem, "TXMLENTRYLEDGERPAN"),
            "PartyLedgerName": party_ledger_name,
            "PartyGSTIN": voucher_gstin,
            "LedgerGSTIN": first_non_empty_text(elem, ["TXMLENTRYLEDGERGSTIN", "ENTRYLEDGERGSTIN", "LEDGERGSTIN"]) or meta.get("PartyGSTIN", ""),
            "VoucherNarration": voucher_narration,
            "IsOptional": is_optional or "No",
            "CompanyName": first_non_empty_text(elem, ["TXMLCOMPANYNAME", "COMPANYNAME"]) or company,
            "FromDate": formatted_from_date,
            "ToDate": formatted_to_date,
            "VoucherCategory": voucher_category,
            "VoucherMasterID": direct_child_text(elem, "TXMLVOUCHERKEY"),
        })
        record_voucher_diagnostic(diagnostics, header_key, voucher_type, voucher_category, 1, "")

    return set_contra_ledgers(rows)


def parse_stock_items(root):
    rows = []
    for elem in root.iter():
        if strip_ns(elem.tag).upper() != "STOCKITEM":
            continue
        name = one_line(elem.get("NAME")) or direct_child_text(elem, "NAME")
        if not name:
            continue
        rows.append({
            "Name": name,
            "Parent": direct_child_text(elem, "PARENT"),
            "Category": direct_child_text(elem, "CATEGORY"),
            "LedgerName": direct_child_text(elem, "LEDGERNAME"),
            "OpeningBalance": to_float(direct_child_text(elem, "OPENINGBALANCE")),
            "OpeningValue": to_float(direct_child_text(elem, "OPENINGVALUE")),
            "BasicValue": to_float(direct_child_text(elem, "BASICVALUE")),
            "BasicQty": to_float(direct_child_text(elem, "BASICQTY")),
            "OpeningRate": to_float(direct_child_text(elem, "OPENINGRATE")),
            "ClosingBalance": to_float(direct_child_text(elem, "CLOSINGBALANCE")),
            "ClosingValue": to_float(direct_child_text(elem, "CLOSINGVALUE")),
            "ClosingRate": to_float(direct_child_text(elem, "CLOSINGRATE")),
        })
    return rows


def parse_flat_inventory_entries(root, company):
    rows = []
    for inv in root.iter():
        if strip_ns(inv.tag).upper() not in ("ROW", "INVENTORYENTRY"):
            continue
        item_name = first_non_empty_text(inv, ["STOCKITEMNAME"])
        v_type = first_non_empty_text(inv, ["TXMLVOUCHERTYPENAME", "VOUCHERTYPENAME"])
        if not item_name or "Order" in v_type:
            continue
        rows.append({
            "Date": format_tally_date(first_non_empty_text(inv, ["TXMLDATE", "DATE"])),
            "VoucherTypeName": v_type,
            "VoucherNumber": first_non_empty_text(inv, ["TXMLVOUCHERNUMBER", "VOUCHERNUMBER"]),
            "StockItemName": clean_text(item_name),
            "BilledQty": to_float(first_non_empty_text(inv, ["TXMLSIGNEDQTY", "BILLEDQTY"])),
            "Rate": to_float(first_non_empty_text(inv, ["RATE"])),
            "Amount": to_float(first_non_empty_text(inv, ["TXMLSIGNEDAMOUNT", "AMOUNT"])),
            "GodownName": first_non_empty_text(inv, ["TXMLGODOWNNAME", "GODOWNNAME"]),
            "BatchName": first_non_empty_text(inv, ["TXMLBATCHNAME", "BATCHNAME"]),
            "VoucherNarration": first_non_empty_text(inv, ["TXMLVOUCHERNARRATION", "NARRATION", "VOUCHERNARRATION"]),
            "CompanyName": first_non_empty_text(inv, ["TXMLCOMPANYNAME", "COMPANYNAME"]) or company,
        })
    return rows


def load_tally_data(host, port, company, from_date, to_date, log=None, context=None):
    _DAY_COUNT_CACHE.clear()
    load_started = time.perf_counter()
    warnings = []
    url = f"http://{host}:{port}"
    selected_company = clean_text(company)
    from_date = clean_text(from_date)
    to_date = clean_text(to_date)
    if log:
        log(f"Load started. Target: {url}. Input company='{selected_company or '(auto)'}', from='{from_date or '(auto)'}', to='{to_date or '(auto)'}'.")
    if context:
        context.check_cancelled()

    if not selected_company or not from_date or not to_date:
        if log:
            log("Company/date input incomplete; requesting active company metadata.")
        cmp_name, cmp_start, cmp_end = get_company_info(host, port, context)
        if log:
            log(f"Company metadata received: company='{cmp_name}', starting='{format_tally_date(cmp_start)}', ending='{format_tally_date(cmp_end)}'.")
        if not selected_company:
            selected_company = cmp_name
        if not from_date:
            from_date = cmp_start
        if not to_date:
            to_date = cmp_end

    if log:
        log(f"Using company='{selected_company}', period={format_tally_date(from_date)} to {format_tally_date(to_date)}.")
        log("Running best-effort Tally data exception preflight.")
    exception_report, exception_summary = check_tally_data_exceptions(url, selected_company, log, context)
    if exception_report:
        raise ValueError(
            "Tally data exceptions appear to exist in "
            f"'{exception_report}'. Resolve Tally data exceptions before running voucher export. "
            f"Details: {exception_summary}"
        )

    if log:
        log("Fetching voucher type and group metadata.")
    started = time.perf_counter()
    vtype_map, group_map = fetch_tally_metadata(url, selected_company, context)
    if log:
        log(f"Metadata received in {time.perf_counter() - started:.1f}s. Voucher types: {len(vtype_map)}. Groups: {len(group_map)}.")

    if log:
        log("Fetching ledgers.")
    started = time.perf_counter()
    ledger_root = parse_xml_root(fetch_exact_period(lambda xml_text: post_to_tally(url, xml_text, context=context), lambda sv_from, sv_to: build_ledger_request_xml(selected_company, sv_from, sv_to), from_date, to_date, log))
    ledger_rows = parse_ledgers(ledger_root, group_map)
    ledger_meta = {row["Name"]: row for row in ledger_rows}
    ledger_lookup = build_ledger_lookup(ledger_root)
    if log:
        log(f"Ledgers parsed in {time.perf_counter() - started:.1f}s. Rows: {len(ledger_rows)}.")

    if log:
        log("Fetching accounting/all voucher rows with Tally-side flat ledger-entry TDL and probe-based chunking.")
    voucher_diagnostics = create_voucher_diagnostics()
    voucher_rows = fetch_chunked_rows(
        url,
        selected_company,
        from_date,
        to_date,
        "vouchers_flat",
        build_flat_voucher_request_xml,
        lambda root, chunk_from, chunk_to: parse_flat_vouchers(fill_ledger_lookups(root, ledger_lookup), ledger_meta, selected_company, chunk_from, chunk_to, vtype_map, voucher_diagnostics),
        log,
        context,
        warnings,
    )
    voucher_diagnostic_summary = finalize_voucher_diagnostics(voucher_diagnostics)
    if log:
        log(
            "Voucher diagnostics: "
            f"headers in detail XML: {voucher_diagnostic_summary.get('header_count', 0)}; "
            f"headers with exported rows: {voucher_diagnostic_summary.get('headers_with_rows', 0)}; "
            f"headers without exported rows: {voucher_diagnostic_summary.get('headers_without_rows', 0)}."
        )
        log(f"Voucher diagnostics by category: {format_top_counts(voucher_diagnostic_summary.get('category_counts', {}))}")
        log(f"Voucher diagnostics by type: {format_top_counts(voucher_diagnostic_summary.get('type_counts', {}))}")
        log(f"Voucher diagnostics no-row reasons: {format_top_counts(voucher_diagnostic_summary.get('reason_counts', {}))}")

    if log:
        log("Fetching stock items.")
    started = time.perf_counter()
    stock_item_root = parse_xml_root(fetch_exact_period(lambda xml_text: post_to_tally(url, xml_text, context=context), lambda sv_from, sv_to: build_stock_item_request_xml(selected_company, sv_from, sv_to), from_date, to_date, log))
    stock_item_rows = parse_stock_items(stock_item_root)
    if log:
        log(f"Stock items parsed in {time.perf_counter() - started:.1f}s. Rows: {len(stock_item_rows)}.")

    if log:
        log("Fetching stock voucher rows with Tally-side flat inventory-entry TDL and probe-based chunking.")
    inventory_rows = fetch_chunked_rows(
        url,
        selected_company,
        from_date,
        to_date,
        "inventory_flat",
        build_flat_inventory_entries_request_xml,
        lambda root, chunk_from, chunk_to: parse_flat_inventory_entries(root, selected_company),
        log,
        context,
        warnings,
    )

    if log:
        log("Building final dataframes.")
    try:
        all_voucher_df = pd.DataFrame(voucher_rows)
        if all_voucher_df.empty:
            all_voucher_df = pd.DataFrame(columns=ALL_VOUCHER_COLUMNS)
            voucher_df = pd.DataFrame(columns=VOUCHER_COLUMNS)
        else:
            voucher_df = all_voucher_df[all_voucher_df["VoucherCategory"] == "Accounting"].copy()
        ledger_df = pd.DataFrame(ledger_rows)
        stock_item_df = pd.DataFrame(stock_item_rows)
        inventory_df = pd.DataFrame(inventory_rows)

        formatted_from = format_tally_date(from_date)
        formatted_to = format_tally_date(to_date)

        raw_dfs = {
            "voucher_df": (voucher_df, VOUCHER_COLUMNS),
            "all_voucher_df": (all_voucher_df, ALL_VOUCHER_COLUMNS),
            "ledger_df": (ledger_df, LEDGER_COLUMNS),
            "stock_item_df": (stock_item_df, STOCK_ITEM_COLUMNS),
            "inventory_df": (inventory_df, STOCK_VOUCHER_COLUMNS),
        }
        final_dfs = {}
        for name, (df, columns) in raw_dfs.items():
            if log:
                log(f"Finalizing dataframe '{name}' with {len(df)} row(s).")
            df = df.copy()
            df["CompanyName"] = selected_company
            df["FromDate"] = formatted_from
            df["ToDate"] = formatted_to
            for column in columns:
                if column not in df.columns:
                    df[column] = ""
            final_dfs[name] = df.loc[:, columns]
    except Exception:
        if log:
            log("Dataframe assembly failed:\n" + traceback.format_exc())
        raise

    if log:
        category_counts = dataframe_value_counts(final_dfs["all_voucher_df"], "VoucherCategory")
        log(
            "Load completed in "
            f"{time.perf_counter() - load_started:.1f}s. "
            f"Accounting voucher rows: {len(final_dfs['voucher_df'])}. All voucher rows: {len(final_dfs['all_voucher_df'])}. "
            f"Ledgers: {len(final_dfs['ledger_df'])}. Stock items: {len(final_dfs['stock_item_df'])}. Stock vouchers: {len(final_dfs['inventory_df'])}."
        )
        log(f"All voucher rows by category: {format_top_counts(category_counts)}")

    return {
        "company_name": selected_company,
        "from_date": from_date,
        "to_date": to_date,
        "voucher_df": final_dfs["voucher_df"],
        "all_voucher_df": final_dfs["all_voucher_df"],
        "ledger_df": final_dfs["ledger_df"],
        "stock_item_df": final_dfs["stock_item_df"],
        "inventory_df": final_dfs["inventory_df"],
        "warnings": warnings,
        "voucher_diagnostics": voucher_diagnostic_summary,
    }


def load_tally_data_csv_backed(host, port, company, from_date, to_date, log=None, context=None):
    _DAY_COUNT_CACHE.clear()
    load_started = time.perf_counter()
    warnings = []
    url = f"http://{host}:{port}"
    selected_company = clean_text(company)
    from_date = clean_text(from_date)
    to_date = clean_text(to_date)
    session_dir = tempfile.mkdtemp(prefix="tally_xml_export_")
    if log:
        log(f"Load started. Target: {url}. CSV workspace: {session_dir}.")
    if context:
        context.check_cancelled()

    if not selected_company or not from_date or not to_date:
        if log:
            log("Company/date input incomplete; requesting active company metadata.")
        cmp_name, cmp_start, cmp_end = get_company_info(host, port, context)
        if not selected_company:
            selected_company = cmp_name
        if not from_date:
            from_date = cmp_start
        if not to_date:
            to_date = cmp_end

    if log:
        log(f"Using company='{selected_company}', period={format_tally_date(from_date)} to {format_tally_date(to_date)}.")
        log("Running best-effort Tally data exception preflight.")
    exception_report, exception_summary = check_tally_data_exceptions(url, selected_company, log, context)
    if exception_report:
        raise ValueError(
            "Tally data exceptions appear to exist in "
            f"'{exception_report}'. Resolve Tally data exceptions before running voucher export. "
            f"Details: {exception_summary}"
        )

    if log:
        log("Fetching voucher type and group metadata.")
    started = time.perf_counter()
    vtype_map, group_map = fetch_tally_metadata(url, selected_company, context)
    if log:
        log(f"Metadata received in {time.perf_counter() - started:.1f}s. Voucher types: {len(vtype_map)}. Groups: {len(group_map)}.")

    paths = {
        "voucher_df": os.path.join(session_dir, "vouchers.csv"),
        "all_voucher_df": os.path.join(session_dir, "allvouchers.csv"),
        "ledger_df": os.path.join(session_dir, "ledgers.csv"),
        "stock_item_df": os.path.join(session_dir, "stock_items.csv"),
        "inventory_df": os.path.join(session_dir, "stock_vouchers.csv"),
    }
    handles = []
    try:
        voucher_handle, voucher_writer = create_csv_table_writer(paths["voucher_df"], VOUCHER_COLUMNS)
        all_voucher_handle, all_voucher_writer = create_csv_table_writer(paths["all_voucher_df"], ALL_VOUCHER_COLUMNS)
        ledger_handle, ledger_writer = create_csv_table_writer(paths["ledger_df"], LEDGER_COLUMNS)
        stock_item_handle, stock_item_writer = create_csv_table_writer(paths["stock_item_df"], STOCK_ITEM_COLUMNS)
        inventory_handle, inventory_writer = create_csv_table_writer(paths["inventory_df"], STOCK_VOUCHER_COLUMNS)
        handles = [voucher_handle, all_voucher_handle, ledger_handle, stock_item_handle, inventory_handle]

        if log:
            log("Fetching ledgers.")
        started = time.perf_counter()
        ledger_root = parse_xml_root(fetch_exact_period(lambda xml_text: post_to_tally(url, xml_text, context=context), lambda sv_from, sv_to: build_ledger_request_xml(selected_company, sv_from, sv_to), from_date, to_date, log))
        ledger_rows = parse_ledgers(ledger_root, group_map)
        ledger_meta = {row["Name"]: row for row in ledger_rows}
        ledger_lookup = build_ledger_lookup(ledger_root)
        ledger_count = write_rows_to_csv(ledger_writer, ledger_rows, LEDGER_COLUMNS, selected_company, from_date, to_date)
        if log:
            log(f"Ledgers parsed in {time.perf_counter() - started:.1f}s. Rows: {ledger_count}.")

        if log:
            log("Fetching accounting/all voucher rows with Tally-side flat ledger-entry TDL and probe-based chunking.")
        voucher_diagnostics = create_voucher_diagnostics()
        voucher_count = 0

        def handle_voucher_rows(rows):
            nonlocal voucher_count
            all_count = write_rows_to_csv(all_voucher_writer, rows, ALL_VOUCHER_COLUMNS, selected_company, from_date, to_date)
            accounting_rows = [row for row in rows if row.get("VoucherCategory") == "Accounting"]
            voucher_count += write_rows_to_csv(voucher_writer, accounting_rows, VOUCHER_COLUMNS, selected_company, from_date, to_date)
            return all_count

        all_voucher_count = fetch_chunked_rows_stream(
            url,
            selected_company,
            from_date,
            to_date,
            "vouchers_flat",
            build_flat_voucher_request_xml,
            lambda root, chunk_from, chunk_to: parse_flat_vouchers(fill_ledger_lookups(root, ledger_lookup), ledger_meta, selected_company, chunk_from, chunk_to, vtype_map, voucher_diagnostics),
            handle_voucher_rows,
            log,
            context,
            warnings,
        )
        voucher_diagnostic_summary = finalize_voucher_diagnostics(voucher_diagnostics)

        if log:
            log("Fetching stock items.")
        started = time.perf_counter()
        stock_item_root = parse_xml_root(fetch_exact_period(lambda xml_text: post_to_tally(url, xml_text, context=context), lambda sv_from, sv_to: build_stock_item_request_xml(selected_company, sv_from, sv_to), from_date, to_date, log))
        stock_item_rows = parse_stock_items(stock_item_root)
        stock_item_count = write_rows_to_csv(stock_item_writer, stock_item_rows, STOCK_ITEM_COLUMNS, selected_company, from_date, to_date)
        if log:
            log(f"Stock items parsed in {time.perf_counter() - started:.1f}s. Rows: {stock_item_count}.")

        if log:
            log("Fetching stock voucher rows with Tally-side flat inventory-entry TDL and probe-based chunking.")
        inventory_count = fetch_chunked_rows_stream(
            url,
            selected_company,
            from_date,
            to_date,
            "inventory_flat",
            build_flat_inventory_entries_request_xml,
            lambda root, chunk_from, chunk_to: parse_flat_inventory_entries(root, selected_company),
            lambda rows: write_rows_to_csv(inventory_writer, rows, STOCK_VOUCHER_COLUMNS, selected_company, from_date, to_date),
            log,
            context,
            warnings,
        )
    except Exception:
        for handle in handles:
            try:
                handle.close()
            except Exception:
                pass
        shutil.rmtree(session_dir, ignore_errors=True)
        raise
    finally:
        for handle in handles:
            try:
                handle.flush()
                handle.close()
            except Exception:
                pass

    if log:
        log(
            "Load completed in "
            f"{time.perf_counter() - load_started:.1f}s. "
            f"Accounting voucher rows: {voucher_count}. All voucher rows: {all_voucher_count}. "
            f"Ledgers: {ledger_count}. Stock items: {stock_item_count}. Stock vouchers: {inventory_count}."
        )

    return {
        "company_name": selected_company,
        "from_date": from_date,
        "to_date": to_date,
        "voucher_df": CsvBackedTable(paths["voucher_df"], VOUCHER_COLUMNS, voucher_count),
        "all_voucher_df": CsvBackedTable(paths["all_voucher_df"], ALL_VOUCHER_COLUMNS, all_voucher_count),
        "ledger_df": CsvBackedTable(paths["ledger_df"], LEDGER_COLUMNS, ledger_count),
        "stock_item_df": CsvBackedTable(paths["stock_item_df"], STOCK_ITEM_COLUMNS, stock_item_count),
        "inventory_df": CsvBackedTable(paths["inventory_df"], STOCK_VOUCHER_COLUMNS, inventory_count),
        "warnings": warnings,
        "voucher_diagnostics": voucher_diagnostic_summary,
        "session_dir": session_dir,
    }


class TallyDesktopApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Tally XML Desktop Exporter")
        self.root.geometry("1260x780")

        self.company_var = tk.StringVar()
        self.from_date_var = tk.StringVar()
        self.to_date_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Ready")
        self.stats_var = tk.StringVar(value="Voucher Rows: 0 | All Voucher Rows: 0 | Ledgers: 0 | Stock Items: 0 | Stock Voucher Rows: 0")
        self.export_dir_var = tk.StringVar()
        self.overwrite_var = tk.BooleanVar(value=False)
        self.chunk_by_var = tk.StringVar(value=CHUNK_BY if CHUNK_BY in ("Vouchers", "Month", "Week", "Day") else "Vouchers")
        self.chunk_size_var = tk.StringVar(value=str(CHUNK_SIZE))

        self.tables = {
            "voucher_df": CsvBackedTable("", VOUCHER_COLUMNS, 0),
            "all_voucher_df": CsvBackedTable("", ALL_VOUCHER_COLUMNS, 0),
            "ledger_df": CsvBackedTable("", LEDGER_COLUMNS, 0),
            "stock_item_df": CsvBackedTable("", STOCK_ITEM_COLUMNS, 0),
            "inventory_df": CsvBackedTable("", STOCK_VOUCHER_COLUMNS, 0),
        }

        self.treeviews = {}
        self.page_state = {}
        self.log_file_path = self._create_log_file_path()
        self.current_context = None
        self.current_session_dir = None
        self.is_closing = False
        self._build_ui()
        self._load_export_settings()
        self.chunk_size_entry.configure(state="normal" if self.chunk_by_var.get() == "Vouchers" else "disabled")
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._log(f"Log file: {self.log_file_path}")

    def _create_log_file_path(self):
        log_dir = os.path.join(os.getcwd(), ".tally_logs")
        os.makedirs(log_dir, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return os.path.join(log_dir, f"tally_xml_exporter_{stamp}.log")

    def _settings_file_path(self):
        settings_dir = os.path.join(os.getcwd(), ".tally_settings")
        os.makedirs(settings_dir, exist_ok=True)
        return os.path.join(settings_dir, "desktop_exporter_settings.txt")

    def _load_export_settings(self):
        try:
            path = self._settings_file_path()
            if not os.path.exists(path):
                return
            with open(path, "r", encoding="utf-8") as handle:
                lines = [line.rstrip("\n") for line in handle]
            if lines:
                self.export_dir_var.set(lines[0])
            if len(lines) > 1:
                self.overwrite_var.set(lines[1].strip().lower() in {"1", "true", "yes"})
            if len(lines) > 2 and lines[2].strip() in ("Vouchers", "Month", "Week", "Day"):
                self.chunk_by_var.set(lines[2].strip())
            if len(lines) > 3 and lines[3].strip().isdigit():
                self.chunk_size_var.set(lines[3].strip())
        except OSError:
            pass

    def _save_export_settings(self):
        try:
            with open(self._settings_file_path(), "w", encoding="utf-8") as handle:
                handle.write(f"{self.export_dir_var.get().strip()}\n")
                handle.write("1\n" if self.overwrite_var.get() else "0\n")
                handle.write(f"{self.chunk_by_var.get()}\n{self.chunk_size_var.get().strip()}\n")
        except OSError:
            pass

    def _chunk_setting_changed(self):
        size = self.chunk_size_var.get().strip()
        self.chunk_size_var.set(str(max(100, int(size))) if size.isdigit() else "5000")
        self.chunk_size_entry.configure(state="normal" if self.chunk_by_var.get() == "Vouchers" else "disabled")
        self._save_export_settings()

    def _apply_chunk_settings(self):
        global CHUNK_BY, CHUNK_SIZE
        CHUNK_BY = self.chunk_by_var.get() or "Vouchers"
        size = self.chunk_size_var.get().strip()
        CHUNK_SIZE = max(100, int(size)) if size.isdigit() else 5000

    def choose_export_directory(self):
        folder = filedialog.askdirectory(initialdir=self.export_dir_var.get().strip() or os.getcwd())
        if not folder:
            return
        self.export_dir_var.set(folder)
        self._save_export_settings()

    def _default_export_directory(self):
        return self.export_dir_var.get().strip()

    def _build_ui(self):
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)

        top = ttk.Frame(self.root, padding=12)
        top.grid(row=0, column=0, sticky="nsew")
        top.columnconfigure(0, weight=1)
        top.columnconfigure(1, weight=1)

        connection = ttk.LabelFrame(top, text="Connection", padding=10)
        connection.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        details = ttk.LabelFrame(top, text="Selection", padding=10)
        details.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        ttk.Label(connection, text="Host").grid(row=0, column=0, sticky="w")
        ttk.Label(connection, text="Port").grid(row=1, column=0, sticky="w")
        ttk.Label(connection, text="Company").grid(row=2, column=0, sticky="w")
        ttk.Label(connection, text="From Date").grid(row=3, column=0, sticky="w")
        ttk.Label(connection, text="To Date").grid(row=4, column=0, sticky="w")

        self.host_entry = ttk.Entry(connection, width=28)
        self.host_entry.insert(0, "localhost")
        self.host_entry.grid(row=0, column=1, sticky="ew", pady=2)

        self.port_entry = ttk.Entry(connection, width=28)
        self.port_entry.insert(0, "9000")
        self.port_entry.grid(row=1, column=1, sticky="ew", pady=2)

        self.company_entry = ttk.Entry(connection, width=28)
        self.company_entry.grid(row=2, column=1, sticky="ew", pady=2)

        self.from_entry = ttk.Entry(connection, width=28)
        self.from_entry.grid(row=3, column=1, sticky="ew", pady=2)

        self.to_entry = ttk.Entry(connection, width=28)
        self.to_entry.grid(row=4, column=1, sticky="ew", pady=2)

        ttk.Label(connection, text="Chunks").grid(row=5, column=0, sticky="w")
        chunk_row = ttk.Frame(connection)
        chunk_row.grid(row=5, column=1, sticky="ew", pady=2)
        self.chunk_by_combo = ttk.Combobox(chunk_row, textvariable=self.chunk_by_var, values=("Vouchers", "Month", "Week", "Day"), width=10, state="readonly")
        self.chunk_by_combo.pack(side="left")
        self.chunk_by_combo.bind("<<ComboboxSelected>>", lambda _event: self._chunk_setting_changed())
        self.chunk_size_entry = ttk.Entry(chunk_row, textvariable=self.chunk_size_var, width=8, justify="right")
        self.chunk_size_entry.pack(side="left", padx=(6, 4))
        self.chunk_size_entry.bind("<FocusOut>", lambda _event: self._chunk_setting_changed())
        ttk.Label(chunk_row, text="vouchers per request").pack(side="left")

        button_row = ttk.Frame(connection)
        button_row.grid(row=6, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        self.connect_button = ttk.Button(button_row, text="Connect", command=self.connect_tally)
        self.connect_button.pack(side="left")
        self.load_button = ttk.Button(button_row, text="Load Tables", command=self.load_tables)
        self.load_button.pack(side="left", padx=6)
        self.cancel_button = ttk.Button(button_row, text="Cancel", command=self.cancel_current_operation, state="disabled")
        self.cancel_button.pack(side="left")
        self.progress = ttk.Progressbar(button_row, mode="indeterminate", length=180)
        self.progress.pack(side="left", padx=(10, 0))

        maintenance_row = ttk.Frame(connection)
        maintenance_row.grid(row=7, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        self.clear_cache_button = ttk.Button(maintenance_row, text="Clear Cache", command=self.clear_cache)
        self.clear_cache_button.pack(side="left")
        self.clear_logs_button = ttk.Button(maintenance_row, text="Clear Logs", command=self.clear_logs)
        self.clear_logs_button.pack(side="left", padx=6)

        connection.columnconfigure(1, weight=1)

        ttk.Label(details, text="Detected Company").grid(row=0, column=0, sticky="w")
        ttk.Entry(details, textvariable=self.company_var, state="readonly", width=36).grid(row=0, column=1, sticky="ew", pady=2)
        ttk.Label(details, text="Detected From").grid(row=1, column=0, sticky="w")
        ttk.Entry(details, textvariable=self.from_date_var, state="readonly", width=36).grid(row=1, column=1, sticky="ew", pady=2)
        ttk.Label(details, text="Detected To").grid(row=2, column=0, sticky="w")
        ttk.Entry(details, textvariable=self.to_date_var, state="readonly", width=36).grid(row=2, column=1, sticky="ew", pady=2)
        ttk.Label(details, text="Status").grid(row=3, column=0, sticky="w")
        ttk.Entry(details, textvariable=self.status_var, state="readonly", width=36).grid(row=3, column=1, sticky="ew", pady=2)
        ttk.Label(details, textvariable=self.stats_var).grid(row=4, column=0, columnspan=2, sticky="w", pady=(8, 4))

        ttk.Label(details, text="Export Folder").grid(row=5, column=0, sticky="w")
        export_dir_row = ttk.Frame(details)
        export_dir_row.grid(row=5, column=1, sticky="ew", pady=2)
        export_dir_row.columnconfigure(0, weight=1)
        self.export_dir_entry = ttk.Entry(export_dir_row, textvariable=self.export_dir_var, width=36)
        self.export_dir_entry.grid(row=0, column=0, sticky="ew")
        self.browse_export_dir_button = ttk.Button(export_dir_row, text="Browse", command=self.choose_export_directory)
        self.browse_export_dir_button.grid(row=0, column=1, padx=(6, 0))
        self.export_dir_entry.bind("<FocusOut>", lambda _event: self._save_export_settings())
        ttk.Checkbutton(details, text="Overwrite existing files", variable=self.overwrite_var, command=self._save_export_settings).grid(row=6, column=1, sticky="w", pady=(0, 4))

        export_row = ttk.Frame(details)
        export_row.grid(row=7, column=0, columnspan=2, sticky="ew")
        ttk.Button(export_row, text="Export All CSVs", command=self.export_all_csvs).pack(side="left")
        ttk.Button(export_row, text="Export Vouchers", command=lambda: self.export_single_csv("voucher_df", "vouchers.csv")).pack(side="left", padx=4)
        ttk.Button(export_row, text="Export All Vouchers", command=lambda: self.export_single_csv("all_voucher_df", "allvouchers.csv")).pack(side="left", padx=4)
        ttk.Button(export_row, text="Export Ledgers", command=lambda: self.export_single_csv("ledger_df", "ledgers.csv")).pack(side="left", padx=4)
        ttk.Button(export_row, text="Export Stock Items", command=lambda: self.export_single_csv("stock_item_df", "stock_items.csv")).pack(side="left", padx=4)
        ttk.Button(export_row, text="Export Stock Vouchers", command=lambda: self.export_single_csv("inventory_df", "stock_vouchers.csv")).pack(side="left", padx=4)

        details.columnconfigure(1, weight=1)

        body = ttk.Panedwindow(self.root, orient="vertical")
        body.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))

        notebook_frame = ttk.Frame(body)
        log_frame = ttk.LabelFrame(body, text="Log", padding=8)
        body.add(notebook_frame, weight=5)
        body.add(log_frame, weight=2)

        notebook = ttk.Notebook(notebook_frame)
        notebook.pack(fill="both", expand=True)

        for title, key, columns in [
            ("Vouchers", "voucher_df", VOUCHER_COLUMNS),
            ("All Vouchers", "all_voucher_df", ALL_VOUCHER_COLUMNS),
            ("Ledgers", "ledger_df", LEDGER_COLUMNS),
            ("Stock Items", "stock_item_df", STOCK_ITEM_COLUMNS),
            ("Stock Vouchers", "inventory_df", STOCK_VOUCHER_COLUMNS),
        ]:
            frame = ttk.Frame(notebook, padding=6)
            notebook.add(frame, text=title)
            frame.rowconfigure(1, weight=1)
            frame.columnconfigure(0, weight=1)

            pager = ttk.Frame(frame)
            pager.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
            first_button = ttk.Button(pager, text="First", command=lambda table_key=key: self._set_table_page(table_key, 0))
            prev_button = ttk.Button(pager, text="Previous", command=lambda table_key=key: self._move_table_page(table_key, -1))
            next_button = ttk.Button(pager, text="Next", command=lambda table_key=key: self._move_table_page(table_key, 1))
            last_button = ttk.Button(pager, text="Last", command=lambda table_key=key: self._set_table_page(table_key, "last"))
            page_size_var = tk.StringVar(value="500")
            page_size = ttk.Combobox(pager, textvariable=page_size_var, values=("100", "250", "500", "1000", "2000"), width=6, state="readonly")
            page_label = ttk.Label(pager, text="Rows 0-0 of 0")

            first_button.pack(side="left")
            prev_button.pack(side="left", padx=(4, 0))
            next_button.pack(side="left", padx=(4, 0))
            last_button.pack(side="left", padx=(4, 10))
            ttk.Label(pager, text="Page size").pack(side="left")
            page_size.pack(side="left", padx=(4, 10))
            page_label.pack(side="left")
            page_size.bind("<<ComboboxSelected>>", lambda _event, table_key=key: self._set_table_page(table_key, 0))

            tree = ttk.Treeview(frame, show="headings")
            vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
            hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
            tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
            tree.grid(row=1, column=0, sticky="nsew")
            vsb.grid(row=1, column=1, sticky="ns")
            hsb.grid(row=2, column=0, sticky="ew")
            self._configure_tree(tree, columns)
            self.treeviews[key] = tree
            self.page_state[key] = {
                "page": 0,
                "page_size_var": page_size_var,
                "label": page_label,
                "first": first_button,
                "previous": prev_button,
                "next": next_button,
                "last": last_button,
            }

        self.log_text = tk.Text(log_frame, height=10, wrap="word", state="disabled")
        self.log_text.pack(fill="both", expand=True)

    def _configure_tree(self, tree, columns):
        tree["columns"] = columns
        for column in columns:
            tree.heading(column, text=column)
            tree.column(column, width=130, anchor="w", stretch=True)

    def _log(self, message):
        line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {message}"
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"{line}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")
        try:
            with open(self.log_file_path, "a", encoding="utf-8") as handle:
                handle.write(f"{line}\n")
        except OSError:
            pass

    def _log_from_worker(self, message):
        self._call_ui(lambda msg=message: self._log(msg))

    def _call_ui(self, callback):
        if self.is_closing:
            return
        try:
            self.root.after(0, callback)
        except tk.TclError:
            pass

    def clear_cache(self):
        cache_dir = os.path.join(os.getcwd(), ".tally_cache")
        try:
            if os.path.isdir(cache_dir):
                file_count = sum(len(files) for _, _, files in os.walk(cache_dir))
                shutil.rmtree(cache_dir)
            else:
                file_count = 0
            self._log(f"Cache cleared. Removed {file_count} cached XML file(s).")
            messagebox.showinfo("Cache Cleared", f"Removed {file_count} cached XML file(s).")
        except Exception as exc:
            self._handle_error(f"Clear cache failed: {exc}")

    def clear_logs(self):
        log_dir = os.path.join(os.getcwd(), ".tally_logs")
        deleted = 0
        try:
            if os.path.isdir(log_dir):
                for name in os.listdir(log_dir):
                    if not name.lower().endswith(".log"):
                        continue
                    path = os.path.join(log_dir, name)
                    if os.path.isfile(path):
                        os.remove(path)
                        deleted += 1
            self.log_text.configure(state="normal")
            self.log_text.delete("1.0", "end")
            self.log_text.configure(state="disabled")
            self.log_file_path = self._create_log_file_path()
            self._log(f"Logs cleared. Removed {deleted} log file(s). New log file: {self.log_file_path}")
            messagebox.showinfo("Logs Cleared", f"Removed {deleted} log file(s).")
        except Exception as exc:
            self._handle_error(f"Clear logs failed: {exc}")

    def _set_status(self, message):
        self.status_var.set(message)
        self._log(message)

    def _set_busy(self, busy):
        state = "disabled" if busy else "normal"
        for entry in [self.host_entry, self.port_entry, self.company_entry, self.from_entry, self.to_entry]:
            entry.configure(state=state)
        self.connect_button.configure(state=state)
        self.load_button.configure(state=state)
        self.clear_cache_button.configure(state=state)
        self.clear_logs_button.configure(state=state)
        self.export_dir_entry.configure(state=state)
        self.browse_export_dir_button.configure(state=state)
        self.cancel_button.configure(state="normal" if busy else "disabled")
        if busy:
            self.progress.start(10)
        else:
            self.progress.stop()

    def cancel_current_operation(self):
        context = self.current_context
        if context:
            self._log("Cancel requested. Closing active HTTP session and stopping after current request returns.")
            context.cancel()
            self.status_var.set("Cancelling...")

    def _on_close(self):
        self.is_closing = True
        self.cancel_current_operation()
        self._cleanup_current_session()
        self.root.destroy()

    def _cleanup_current_session(self):
        if self.current_session_dir:
            shutil.rmtree(self.current_session_dir, ignore_errors=True)
            self.current_session_dir = None

    def _run_background(self, target):
        self._set_busy(True)
        thread = threading.Thread(target=target, daemon=True)
        thread.start()

    def connect_tally(self):
        def work():
            try:
                host = self.host_entry.get().strip() or "localhost"
                port = self.port_entry.get().strip() or "9000"
                company_name, start_date, end_date = get_company_info(host, port)
                if not company_name:
                    raise ValueError("Active company could not be detected from Tally.")
                self._call_ui(lambda: self._apply_connection(company_name, start_date, end_date))
            except Exception as exc:
                message = f"Connect failed: {exc}"
                self._call_ui(lambda message=message: self._handle_error(message))
            finally:
                self._call_ui(lambda: self._set_busy(False))

        self._set_status("Connecting to Tally...")
        self._run_background(work)

    def _apply_connection(self, company_name, start_date, end_date):
        self.company_var.set(company_name)
        self.from_date_var.set(format_tally_date(start_date))
        self.to_date_var.set(format_tally_date(end_date))
        if not self.company_entry.get().strip():
            self.company_entry.insert(0, company_name)
        if not self.from_entry.get().strip():
            self.from_entry.insert(0, start_date)
        if not self.to_entry.get().strip():
            self.to_entry.insert(0, end_date)
        self._set_status(f"Connected to {company_name}")

    def load_tables(self):
        def work():
            context = ExportRunContext()
            self.current_context = context
            try:
                host = self.host_entry.get().strip() or "localhost"
                port = self.port_entry.get().strip() or "9000"
                company = self.company_entry.get().strip()
                from_date = self.from_entry.get().strip()
                to_date = self.to_entry.get().strip()
                self._apply_chunk_settings()
                data = load_tally_data_csv_backed(host, port, company, from_date, to_date, log=self._log_from_worker, context=context)
                self._call_ui(lambda: self._apply_loaded_data(data))
            except ExportCancelled as exc:
                message = str(exc)
                self._call_ui(lambda message=message: self._set_status(message))
            except Exception as exc:
                message = f"Load failed: {exc}"
                self._call_ui(lambda message=message: self._handle_error(message))
            finally:
                try:
                    context.session.close()
                except Exception:
                    pass
                if self.current_context is context:
                    self.current_context = None
                self._call_ui(lambda: self._set_busy(False))

        self._set_status("Loading tables from Tally...")
        self._run_background(work)

    def _apply_loaded_data(self, data):
        old_session_dir = self.current_session_dir
        self.current_session_dir = data.get("session_dir")
        self.company_var.set(data["company_name"])
        self.from_date_var.set(format_tally_date(data["from_date"]))
        self.to_date_var.set(format_tally_date(data["to_date"]))

        for key in self.tables:
            self.tables[key] = data[key]
            self._set_table_page(key, 0)

        self.stats_var.set(
            f"Voucher Rows: {len(data['voucher_df'])} | All Voucher Rows: {len(data['all_voucher_df'])} | Ledgers: {len(data['ledger_df'])} | "
            f"Stock Items: {len(data['stock_item_df'])} | Stock Voucher Rows: {len(data['inventory_df'])}"
        )
        if data.get("warnings"):
            unique_warnings = list(dict.fromkeys(data["warnings"]))
            warning_text = "\n\n".join(unique_warnings)
            diag = data.get("voucher_diagnostics") or {}
            if diag:
                warning_text += (
                    "\n\nVoucher diagnostics:\n"
                    f"Headers in detail XML: {diag.get('header_count', 0)}\n"
                    f"Headers with exported rows: {diag.get('headers_with_rows', 0)}\n"
                    f"Headers without exported rows: {diag.get('headers_without_rows', 0)}\n"
                    f"No-row reasons: {format_top_counts(diag.get('reason_counts', {}), limit=5)}"
                )
            self._set_status(f"Loaded with warnings: {unique_warnings[0]}")
            messagebox.showwarning("Tally Data Warning", warning_text)
        else:
            self._set_status(f"Loaded data for {data['company_name']}")
        if old_session_dir and old_session_dir != self.current_session_dir:
            shutil.rmtree(old_session_dir, ignore_errors=True)

    def _page_size_for(self, key):
        try:
            return max(1, int(self.page_state[key]["page_size_var"].get()))
        except Exception:
            return 500

    def _page_count_for(self, key):
        total = len(self.tables[key])
        page_size = self._page_size_for(key)
        return max(1, (total + page_size - 1) // page_size)

    def _set_table_page(self, key, page):
        if key not in self.tables or key not in self.treeviews:
            return
        page_count = self._page_count_for(key)
        target = page_count - 1 if page == "last" else int(page)
        target = max(0, min(target, page_count - 1))
        self.page_state[key]["page"] = target
        self._populate_tree_page(key)

    def _move_table_page(self, key, delta):
        current = self.page_state.get(key, {}).get("page", 0)
        self._set_table_page(key, current + delta)

    def _populate_tree_page(self, key):
        tree = self.treeviews[key]
        table = self.tables[key]
        state = self.page_state[key]
        tree.delete(*tree.get_children())
        total = len(table)
        if total == 0:
            state["label"].configure(text="Rows 0-0 of 0")
            for button_name in ("first", "previous", "next", "last"):
                state[button_name].configure(state="disabled")
            return

        page_size = self._page_size_for(key)
        page_count = self._page_count_for(key)
        page = max(0, min(state.get("page", 0), page_count - 1))
        state["page"] = page
        start = page * page_size
        end = min(start + page_size, total)
        for row in table.read_page(start, end):
            tree.insert("", "end", values=row)
        state["label"].configure(text=f"Rows {start + 1}-{end} of {total} | Page {page + 1} of {page_count}")
        state["first"].configure(state="normal" if page > 0 else "disabled")
        state["previous"].configure(state="normal" if page > 0 else "disabled")
        state["next"].configure(state="normal" if page + 1 < page_count else "disabled")
        state["last"].configure(state="normal" if page + 1 < page_count else "disabled")

    def _require_data(self):
        if all(df.empty for df in self.tables.values()):
            messagebox.showwarning("No data", "Load data from Tally before exporting.")
            return False
        return True

    def _write_csv_checked(self, table, path):
        folder = os.path.dirname(path)
        if folder:
            os.makedirs(folder, exist_ok=True)
        if os.path.exists(path) and not self.overwrite_var.get():
            raise FileExistsError(f"File already exists and overwrite is disabled: {path}")
        if isinstance(table, CsvBackedTable):
            if os.path.abspath(table.path) == os.path.abspath(path):
                return
            if os.path.exists(path):
                os.remove(path)
            shutil.copyfile(table.path, path)
        else:
            table.to_csv(path, index=False, encoding="utf-8-sig")

    def export_single_csv(self, key, default_name):
        if self.tables[key].empty:
            messagebox.showwarning("No data", "This table is empty.")
            return
        export_dir = self._default_export_directory()
        if export_dir:
            path = os.path.join(export_dir, default_name)
        else:
            path = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV files", "*.csv")],
                initialfile=default_name,
            )
            if not path:
                return
        try:
            self._write_csv_checked(self.tables[key], path)
            self._set_status(f"Saved {os.path.basename(path)}")
            messagebox.showinfo("Export complete", f"Saved:\n{path}")
        except Exception as exc:
            self._handle_error(f"Export failed: {exc}")

    def export_all_csvs(self):
        if not self._require_data():
            return
        folder = self._default_export_directory() or filedialog.askdirectory()
        if not folder:
            return

        file_map = {
            "voucher_df": "vouchers.csv",
            "all_voucher_df": "allvouchers.csv",
            "ledger_df": "ledgers.csv",
            "stock_item_df": "stock_items.csv",
            "inventory_df": "stock_vouchers.csv",
        }
        try:
            for key, filename in file_map.items():
                if self.tables[key].empty:
                    continue
                self._write_csv_checked(self.tables[key], os.path.join(folder, filename))
        except Exception as exc:
            self._handle_error(f"Export failed: {exc}")
            return

        self._set_status(f"Exported all CSVs to {folder}")
        messagebox.showinfo("Export complete", f"All CSVs saved to:\n{folder}")

    def _handle_error(self, message):
        self._set_status(message)
        messagebox.showerror("Tally XML Exporter", message)


if __name__ == "__main__":
    root = tk.Tk()
    app = TallyDesktopApp(root)
    root.mainloop()
