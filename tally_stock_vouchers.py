import pandas as pd
import requests
import xml.etree.ElementTree as ET
import re
import calendar
import hashlib
import os
import time
from datetime import date, datetime, timedelta
from xml.sax.saxutils import escape

# --- CONFIGURATION ---
HOST, PORT = "localhost", "9000"
URL = f"http://{HOST}:{PORT}"

# How much each request to Tally asks for: "Vouchers" (up to CHUNK_SIZE vouchers per request),
# "Month", "Week" or "Day". Smaller chunks keep each request short; the total time stays about the same.
CHUNK_BY = "Vouchers"
CHUNK_SIZE = 5000

# --- UTILITIES EXACTLY FROM APP1.PY ---
def strip_ns(tag):
    if not isinstance(tag, str): return ""
    return tag.split("}", 1)[-1] if "}" in tag else tag

def clean_text(text):
    if text is None: return ""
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
        except Exception: return ""
        if codepoint in (9, 10, 13) or (32 <= codepoint <= 55295) or (57344 <= codepoint <= 65533):
            return match.group(0)
        return ""
    xml_text = re.sub(r"&#(x[0-9A-Fa-f]+|\d+);", fix_char_ref, xml_text)
    xml_text = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", xml_text)
    xml_text = re.sub(r"&(?!#\d+;|#x[0-9A-Fa-f]+;|[A-Za-z_:][A-Za-z0-9_.:-]*;)", "&amp;", xml_text)
    xml_text = re.sub(r"<(/?)[A-Za-z_][\w.-]*:([A-Za-z_][\w.-]*)", r"<\1\2", xml_text)
    return xml_text

def direct_child_text(elem, local_name):
    for child in list(elem):
        if strip_ns(child.tag).upper() == local_name.upper():
            return one_line(child.text)
    return ""

def format_tally_date(value):
    value = clean_text(value)
    if re.fullmatch(r"\d{8}", value):
        return f"{value[:4]}-{value[4:6]}-{value[6:8]}"
    return value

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

def post_to_tally(url, xml_text):
    r = requests.post(url, data=xml_text.encode("utf-8"), headers={"Content-Type": "text/xml; charset=utf-8"}, timeout=120)
    r.raise_for_status()
    return r.text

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
    key_text = "|".join([clean_text(company), table_name, clean_text(from_date), clean_text(to_date), "xml-v6"])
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

def to_float(value):
    text = clean_text(value).replace(",", "")
    if not text: return 0.0
    matches = list(re.finditer(r"[-+]?\d+(?:\.\d+)?", text))
    if not matches: return 0.0
    token = matches[-1].group(0)
    try: return float(token)
    except: return 0.0

# --- GET COMPANY INFO (EXACT TDL FROM APP1.PY) ---
def get_company_info(host, port):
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
    try:
        r = requests.post(url, data=xml.encode("utf-8"), timeout=10)
        cleaned = xml_cleanup(r.text)
        root = ET.fromstring(cleaned.encode("utf-8"))
        for cmp in root.iter():
            if strip_ns(cmp.tag).upper() == "COMPANY":
                name = clean_text(cmp.get("NAME")) or direct_child_text(cmp, "NAME")
                start = direct_child_text(cmp, "STARTINGFROM")
                end = direct_child_text(cmp, "ENDINGAT")
                if name: return name, start, end
    except: pass
    return "Unknown", "", ""

# Execute Company detection
COMPANY_NAME, RAW_FROM, RAW_TO = get_company_info(HOST, PORT)
F_FROM = format_tally_date(RAW_FROM)
F_TO = format_tally_date(RAW_TO)

rows = []
# Inventory entries: the same WALK collection as before, exported through a TYPE=Data report.
# Each field reproduces the collection's raw XML value (forex lines keep the base-currency rate
# and signed base-currency amounts, forex lines included).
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


def build_flat_inventory_request_xml(company, from_date, to_date, sv_from=None, sv_to=None):
    if not sv_from or not sv_to:
        sv_from, sv_to = safe_period(from_date, to_date)
    tdl = with_period_echo(INVENTORY_ROWS_TDL, "TXMLInventoryRowsReport") + period_filter_xml(from_date, to_date)
    return report_envelope("TXMLInventoryRowsReport", company, sv_from, sv_to, tdl)

def append_flat_inventory_rows(root):
    before = len(rows)
    for inv in root.iter():
        if strip_ns(inv.tag).upper() not in ("ROW", "INVENTORYENTRY"):
            continue
        item_name = direct_child_text(inv, "STOCKITEMNAME")
        v_type = direct_child_text(inv, "TXMLVOUCHERTYPENAME")
        if not item_name or "Order" in v_type:
            continue
        rows.append({
            "Date": format_tally_date(direct_child_text(inv, "TXMLDATE")),
            "VoucherTypeName": v_type,
            "VoucherNumber": direct_child_text(inv, "TXMLVOUCHERNUMBER"),
            "StockItemName": clean_text(item_name),
            "BilledQty": to_float(direct_child_text(inv, "TXMLSIGNEDQTY")),
            "Rate": to_float(direct_child_text(inv, "RATE")),
            "Amount": to_float(direct_child_text(inv, "TXMLSIGNEDAMOUNT")),
            "GodownName": direct_child_text(inv, "TXMLGODOWNNAME"),
            "BatchName": direct_child_text(inv, "TXMLBATCHNAME"),
            "VoucherNarration": direct_child_text(inv, "TXMLVOUCHERNARRATION"),
            "CompanyName": direct_child_text(inv, "TXMLCOMPANYNAME") or COMPANY_NAME,
            "FromDate": F_FROM,
            "ToDate": F_TO,
        })
    return len(rows) - before

# Only periods with vouchers that carry stock lines are requested; none at all means no requests.
DAY_COUNTS = probe_day_counts(lambda xml_text: post_to_tally(URL, xml_text), COMPANY_NAME, RAW_FROM, RAW_TO)
for chunk_from, chunk_to, _ in plan_chunks(DAY_COUNTS, 1, RAW_FROM, RAW_TO, CHUNK_BY, CHUNK_SIZE):
    xml = fetch_xml_cached(URL, lambda sv_from, sv_to: build_flat_inventory_request_xml(COMPANY_NAME, chunk_from, chunk_to, sv_from, sv_to),
                           COMPANY_NAME, "inventory_flat", chunk_from, chunk_to)
    append_flat_inventory_rows(ET.fromstring(xml_cleanup(xml).encode("utf-8")))

StockVoucher = pd.DataFrame(rows)
