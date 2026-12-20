import calendar
import hashlib
import os
import re
import time
from datetime import date, datetime, timedelta
import requests
import pandas as pd
import xml.etree.ElementTree as ET
from decimal import Decimal, InvalidOperation
from xml.sax.saxutils import escape

HOST = "localhost"
PORT = "9000"
COMPANY = ""
FROM_DATE = ""
TO_DATE = ""

# How much each request to Tally asks for: "Vouchers" (up to CHUNK_SIZE vouchers per request),
# "Month", "Week" or "Day". Smaller chunks keep each request short; the total time stays about the same.
CHUNK_BY = "Vouchers"
CHUNK_SIZE = 5000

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

PRIMARY_GROUPS = {
    "Capital Account", "Reserves & Surplus", "Loans (Liability)", "Bank OD A/c",
    "Secured Loans", "Unsecured Loans", "Current Liabilities", "Duties & Taxes",
    "Provisions", "Sundry Creditors", "Fixed Assets", "Investments", "Current Assets",
    "Stock-in-hand", "Deposits (Asset)", "Loans & Advances (Asset)", "Bank Accounts",
    "Cash-in-hand", "Sundry Debtors", "Misc. Expenses (ASSET)", "Suspense Account",
    "Branch / Divisions", "Sales Accounts", "Purchase Accounts", "Direct Incomes",
    "Indirect Incomes", "Direct Expenses", "Indirect Expenses",
}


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


def direct_child_text(elem, local_name):
    for child in list(elem):
        if strip_ns(child.tag).upper() == local_name.upper():
            return one_line(child.text)
    return ""


def direct_children(elem, local_name):
    return [c for c in list(elem) if strip_ns(c.tag).upper() == local_name.upper()]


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


def format_tally_date(value):
    value = clean_text(value)
    if re.fullmatch(r"\d{8}", value):
        return f"{value[:4]}-{value[4:6]}-{value[6:8]}"
    return value


def canonical_voucher_type_name(value):
    value = clean_text(value)
    aliases = {
        "rejection in": "Rejections In",
        "rejections in": "Rejections In",
        "rejection out": "Rejections Out",
        "rejections out": "Rejections Out",
    }
    return aliases.get(value.lower(), value)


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
    if pg in ["current assets", "fixed assets", "investments", "misc. expenses (asset)", "bank accounts", "cash-in-hand", "deposits (asset)", "loans & advances (asset)", "stock-in-hand", "sundry debtors"]:
        return "BS", "Assets"
    if pg in ["capital account", "current liabilities", "loans (liability)", "suspense account", "branch / divisions", "bank od a/c", "duties & taxes", "provisions", "reserves & surplus", "secured loans", "sundry creditors", "unsecured loans"]:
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


def post_to_tally(url, xml_text):
    response = requests.post(url, data=xml_text.encode("utf-8"), headers={"Content-Type": "text/xml; charset=utf-8"}, timeout=120)
    response.raise_for_status()
    return response.text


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


def split_period(start_date, end_date, mode):
    chunks = []
    current = start_date
    while current <= end_date:
        if mode == "weekly":
            chunk_end = min(end_date, current + timedelta(days=6))
        elif mode == "daily":
            chunk_end = current
        else:
            chunk_end = min(end_date, date(current.year, current.month, calendar.monthrange(current.year, current.month)[1]))
        chunks.append((current, chunk_end))
        current = chunk_end + timedelta(days=1)
    return chunks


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


def fetch_xml_cached(url, build, company, table_name, from_date, to_date):
    """build(sv_from, sv_to) -> request xml; the response is checked by fetch_verified."""
    def fetch():
        return fetch_verified(lambda xml_text: post_to_tally(url, xml_text), build, from_date, to_date)
    if os.environ.get("TALLYXML_DISABLE_CACHE") == "1":
        return fetch()
    cache_root = os.path.join(os.getcwd(), ".tally_cache")
    key_text = "|".join([clean_text(company), table_name, clean_text(from_date), clean_text(to_date), "xml-v8"])
    path = os.path.join(cache_root, hashlib.sha1(key_text.encode("utf-8", errors="ignore")).hexdigest() + ".xml")
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8", errors="replace") as handle:
            return handle.read()
    last_error = None
    for attempt in range(3):
        try:
            xml = fetch()
            os.makedirs(cache_root, exist_ok=True)
            with open(path, "w", encoding="utf-8") as handle:
                handle.write(xml)
            return xml
        except Exception as exc:
            last_error = exc
            time.sleep(1 + attempt * 2)
    raise last_error


# Voucher ledger entries: the same WALK collection as before, exported through a TYPE=Data
# report (Form/Part/Line/Field) instead of a TYPE=Collection object dump. Each field reproduces
# the collection's raw XML value, so parse_flat_voucher_rows reads exactly what it read before.
# The four per-entry Ledger lookups are no longer asked of Tally: fill_ledger_lookups adds them
# from the ledger export. Tally does far less work and the response is about half the size.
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


def build_flat_voucher_request_xml(company, from_date, to_date, sv_from=None, sv_to=None):
    if not sv_from or not sv_to:
        sv_from, sv_to = safe_period(from_date, to_date)
    tdl = with_period_echo(VOUCHER_ROWS_TDL, "TXMLVoucherRowsReport") + period_filter_xml(from_date, to_date)
    return report_envelope("TXMLVoucherRowsReport", company, sv_from, sv_to, tdl)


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


def parse_xml_root(xml_text):
    cleaned = xml_cleanup(xml_text)
    return ET.fromstring(cleaned.encode("utf-8"))


def get_company_info(host, port):
    url = f"http://{host}:{port}"
    xml = (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        "<TYPE>COLLECTION</TYPE><ID>MyCompanyInfo</ID></HEADER><BODY><DESC>"
        "<STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT></STATICVARIABLES>"
        "<TDL><TDLMESSAGE>"
        "<COLLECTION NAME=\"MyCompanyInfo\"><TYPE>Company</TYPE><FETCH>Name, StartingFrom, EndingAt</FETCH><FILTER>IsActiveCompany</FILTER></COLLECTION>"
        "<SYSTEM TYPE=\"Formulae\" NAME=\"IsActiveCompany\">$Name = ##SVCURRENTCOMPANY</SYSTEM>"
        "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )
    root = parse_xml_root(post_to_tally(url, xml))
    for cmp in root.iter():
        if strip_ns(cmp.tag).upper() == "COMPANY":
            name = clean_text(cmp.get("NAME")) or direct_child_text(cmp, "NAME")
            start = direct_child_text(cmp, "STARTINGFROM")
            end = direct_child_text(cmp, "ENDINGAT")
            if name:
                return name, start, end
    return "", "", ""


def fetch_tally_metadata(url, company):
    static_vars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
    if company:
        static_vars.append(f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>")
    voucher_xml = (
        f"<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST><TYPE>COLLECTION</TYPE><ID>AllVTypes</ID></HEADER>"
        f"<BODY><DESC><STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES><TDL><TDLMESSAGE>"
        f"<COLLECTION NAME=\"AllVTypes\"><TYPE>VoucherType</TYPE><FETCH>Name, Parent</FETCH></COLLECTION>"
        f"</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )
    group_xml = (
        f"<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST><TYPE>COLLECTION</TYPE><ID>AllGroups</ID></HEADER>"
        f"<BODY><DESC><STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES><TDL><TDLMESSAGE>"
        f"<COLLECTION NAME=\"AllGroups\"><TYPE>Group</TYPE><FETCH>Name, Parent, Nature, _PrimaryGroup</FETCH></COLLECTION>"
        f"</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )

    vtype_map, group_map = {}, {}
    voucher_root = parse_xml_root(post_to_tally(url, voucher_xml))
    for vt in voucher_root.iter():
        if strip_ns(vt.tag).upper() == "VOUCHERTYPE":
            name = canonical_voucher_type_name(one_line(vt.get("NAME")) or direct_child_text(vt, "NAME"))
            parent = canonical_voucher_type_name(direct_child_text(vt, "PARENT"))
            if name:
                vtype_map[name] = parent or name

    group_root = parse_xml_root(post_to_tally(url, group_xml))
    for grp in group_root.iter():
        if strip_ns(grp.tag).upper() == "GROUP":
            name = direct_child_text(grp, "NAME")
            parent = direct_child_text(grp, "PARENT")
            nature = direct_child_text(grp, "NATURE")
            primary_group = direct_child_text(grp, "_PRIMARYGROUP")
            if name:
                group_map[name] = {"Parent": parent, "Nature": nature, "PrimaryGroup": primary_group}

    base_types = set(PREDEFINED_VOUCHER_TYPES)
    for _ in range(5):
        for voucher_name, parent_name in list(vtype_map.items()):
            if parent_name and parent_name not in base_types and parent_name in vtype_map:
                vtype_map[voucher_name] = vtype_map[parent_name]
        for _, group_info in group_map.items():
            parent = group_info.get("Parent")
            if parent and not group_info.get("Nature") and parent in group_map:
                group_info["Nature"] = group_map[parent].get("Nature")
            if parent and not group_info.get("PrimaryGroup") and parent in group_map:
                group_info["PrimaryGroup"] = group_map[parent].get("PrimaryGroup")

    return vtype_map, group_map


def parse_ledgers(root, group_map):
    ledger_rows, ledger_lookup = [], {}
    for elem in root.iter():
        if strip_ns(elem.tag).upper() != "LEDGER":
            continue
        name = one_line(elem.get("NAME")) or direct_child_text(elem, "NAME")
        if not name:
            continue
        parent = direct_child_text(elem, "PARENT")
        group_info = group_map.get(parent, {})
        row = {
            "MasterID": clean_text(elem.get("MASTERID")) or direct_child_text(elem, "MASTERID"),
            "Name": name,
            "PrimaryGroup": group_info.get("PrimaryGroup") or first_non_empty_text(elem, ["PRIMARYGROUP"]),
            "Nature": "",
            "NatureOfGroup": group_info.get("Nature", ""),
            "PAN": first_non_empty_text(elem, ["INCOMETAXNUMBER", "PAN"]),
            "Parent": parent,
            "PartyGSTIN": first_non_empty_text(elem, ["PARTYGSTIN", "GSTIN"]),
        }
        ledger_rows.append(row)
        ledger_lookup[name] = row

    for row in ledger_rows:
        if not row["PrimaryGroup"]:
            row["PrimaryGroup"] = ledger_primary_group(row["Name"], ledger_lookup)
        primary_group = row["PrimaryGroup"]
        if not row["NatureOfGroup"] and primary_group:
            row["NatureOfGroup"] = group_map.get(primary_group, {}).get("Nature", "")
        if row["NatureOfGroup"]:
            lowered = row["NatureOfGroup"].lower()
            if lowered in ["assets", "liabilities"]:
                row["Nature"] = "BS"
            elif lowered in ["income", "expenses"]:
                row["Nature"] = "PL"
        if not row["Nature"] and primary_group:
            row["Nature"], row["NatureOfGroup"] = nature_from_primary_group(primary_group)

    return {row["Name"]: row for row in ledger_rows}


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


def parse_flat_voucher_rows(root, ledger_meta, company, from_date, to_date, vtype_map):
    rows = []
    formatted_from_date = format_tally_date(from_date)
    formatted_to_date = format_tally_date(to_date)

    for elem in root.iter():
        ledger_name = direct_child_text(elem, "LEDGERNAME")
        raw_amount = to_decimal(direct_child_text(elem, "AMOUNT"))
        amount_value = to_decimal(first_non_empty_text(elem, ["TXMLSIGNEDAMOUNT", "SIGNEDAMOUNT", "AMOUNT"]))
        if not ledger_name or (amount_value == 0 and raw_amount == 0):
            continue

        voucher_type = canonical_voucher_type_name(first_non_empty_text(elem, ["TXMLVOUCHERTYPENAME", "VOUCHERTYPENAME"]))
        base_voucher_type = canonical_voucher_type_name(vtype_map.get(voucher_type, voucher_type))
        voucher_category = voucher_category_from_base_type(base_voucher_type)
        base_amount = abs(raw_amount or amount_value)
        # Dr/Cr follows the sign of the raw amount (negative = Dr), as Tally posts it. IsDeemedPositive only
        # gives the side the line was keyed on: a debit-side line keyed with a negative value is a credit.
        if raw_amount != 0:
            is_debit = raw_amount < 0
        else:
            is_debit = direct_child_text(elem, "ISDEEMEDPOSITIVE").upper() == "YES" or amount_value < 0
        signed_amount = base_amount * (Decimal("-1") if is_debit else Decimal("1"))

        debit_amount = base_amount if signed_amount < 0 else Decimal("0.00")
        credit_amount = base_amount if signed_amount > 0 else Decimal("0.00")

        meta = ledger_meta.get(ledger_name, {})
        primary_group = first_non_empty_text(elem, ["TXMLENTRYPRIMARYGROUP", "ENTRYPRIMARYGROUP", "PRIMARYGROUP"]) or meta.get("PrimaryGroup", "")
        nature = meta.get("Nature", "")
        nature_of_group = meta.get("NatureOfGroup", "")
        if not nature and primary_group:
            nature, nature_of_group = nature_from_primary_group(primary_group)

        is_optional = first_non_empty_text(elem, ["TXMLSTATUSOPTIONAL", "STATUSOPTIONAL", "ISOPTIONAL"])
        if is_optional.upper() == "YES":
            is_optional = "Yes"
        elif is_optional.upper() == "NO":
            is_optional = "No"

        rows.append({
            "Date": format_tally_date(first_non_empty_text(elem, ["TXMLDATE", "DATE"])),
            "VoucherTypeName": voucher_type,
            "BaseVoucherType": base_voucher_type,
            "VoucherNumber": first_non_empty_text(elem, ["TXMLVOUCHERNUMBER", "VOUCHERNUMBER"]),
            "LedgerName": ledger_name,
            "MasterID": first_non_empty_text(elem, ["TXMLENTRYLEDGERMASTERID", "ENTRYLEDGERMASTERID", "LEDMASTERID"]) or meta.get("MasterID", ""),
            "Amount": float(signed_amount),
            "DrCr": "Dr" if signed_amount < 0 else "Cr",
            "DebitAmount": float(debit_amount),
            "CreditAmount": float(credit_amount),
            "ParentLedger": first_non_empty_text(elem, ["TXMLENTRYPARENTLEDGER", "ENTRYPARENTLEDGER", "PARENTLEDGER"]) or meta.get("Parent", ""),
            "PrimaryGroup": primary_group,
            "Nature": nature,
            "NatureOfGroup": nature_of_group,
            "PAN": direct_child_text(elem, "TXMLENTRYLEDGERPAN"),
            "PartyLedgerName": first_non_empty_text(elem, ["TXMLPARTYLEDGERNAME", "PARTYLEDGERNAME"]) or "N/A",
            "PartyGSTIN": first_non_empty_text(elem, ["TXMLPARTYGSTIN", "PARTYGSTIN"]),
            "LedgerGSTIN": first_non_empty_text(elem, ["TXMLENTRYLEDGERGSTIN", "ENTRYLEDGERGSTIN", "LEDGERGSTIN"]) or meta.get("PartyGSTIN", ""),
            "VoucherNarration": first_non_empty_text(elem, ["TXMLVOUCHERNARRATION", "NARRATION", "VOUCHERNARRATION"]),
            "IsOptional": is_optional or "No",
            "CompanyName": first_non_empty_text(elem, ["TXMLCOMPANYNAME", "COMPANYNAME"]) or company,
            "FromDate": formatted_from_date,
            "ToDate": formatted_to_date,
            "VoucherCategory": voucher_category,
            "VoucherMasterID": direct_child_text(elem, "TXMLVOUCHERKEY"),
        })

    return set_contra_ledgers(rows)


def load_voucher_data(accounting_only=False):
    url = f"http://{HOST}:{PORT}"
    detected_company, detected_from, detected_to = get_company_info(HOST, PORT)
    selected_company = COMPANY or detected_company
    selected_from = FROM_DATE or detected_from
    selected_to = TO_DATE or detected_to

    vtype_map, group_map = fetch_tally_metadata(url, selected_company)
    ledger_request = (
        f"<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST><TYPE>COLLECTION</TYPE><ID>MyLedgers</ID></HEADER>"
        f"<BODY><DESC><STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT><SVCURRENTCOMPANY>{escape(selected_company)}</SVCURRENTCOMPANY></STATICVARIABLES>"
        f"<TDL><TDLMESSAGE><COLLECTION NAME=\"MyLedgers\"><TYPE>Ledger</TYPE>"
        f"<FETCH>Name, Parent, PartyGSTIN, MasterID, StartingFrom, CurrencyName, StateName, OpeningBalance, ClosingBalance, IncomeTaxNumber</FETCH>"
        f"<COMPUTE>PrimaryGroup:$_PrimaryGroup</COMPUTE></COLLECTION></TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )
    ledger_root = parse_xml_root(post_to_tally(url, ledger_request))
    ledger_meta = parse_ledgers(ledger_root, group_map)
    ledger_lookup = build_ledger_lookup(ledger_root)

    voucher_rows = []
    days = probe_day_counts(lambda xml_text: post_to_tally(url, xml_text), selected_company, selected_from, selected_to)
    for chunk_from, chunk_to, _ in plan_chunks(days, 0, selected_from, selected_to, CHUNK_BY, CHUNK_SIZE):
        xml = fetch_xml_cached(url, lambda sv_from, sv_to: build_flat_voucher_request_xml(selected_company, chunk_from, chunk_to, sv_from, sv_to),
                               selected_company, "vouchers_flat", chunk_from, chunk_to)
        root = fill_ledger_lookups(parse_xml_root(xml), ledger_lookup)
        voucher_rows.extend(parse_flat_voucher_rows(root, ledger_meta, selected_company, selected_from, selected_to, vtype_map))

    df = pd.DataFrame(voucher_rows)
    if df.empty:
        columns = VOUCHER_COLUMNS if accounting_only else ALL_VOUCHER_COLUMNS
        return pd.DataFrame(columns=columns)

    if accounting_only:
        df = df[df["VoucherCategory"] == "Accounting"].copy()
        return df[VOUCHER_COLUMNS]
    return df[ALL_VOUCHER_COLUMNS]


Journal = load_voucher_data(accounting_only=True)
