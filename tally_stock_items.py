import pandas as pd
import requests
import xml.etree.ElementTree as ET
import re
from datetime import datetime, timedelta
from xml.sax.saxutils import escape

# --- CONFIGURATION ---
HOST, PORT = "localhost", "9000"
URL = f"http://{HOST}:{PORT}"

# --- CORE UTILITIES EXACTLY FROM APP1.PY ---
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
        except: return ""
        if codepoint in (9, 10, 13) or (32 <= codepoint <= 55295) or (57344 <= codepoint <= 65533):
            return match.group(0)
        return ""
    xml_text = re.sub(r"&#(x[0-9A-Fa-f]+|\d+);", fix_char_ref, xml_text)
    xml_text = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", xml_text)
    xml_text = re.sub(r"&(?!#\d+;|#x[0-9A-Fa-f]+;|[A-Za-z_:][A-Za-z0-9_.:-]*;)", "&amp;", xml_text)
    xml_text = re.sub(r"<(/?)[A-Za-z_][\w.-]*:([A-Za-z_][\w.-]*)", r"<\1\2", xml_text)
    return xml_text

def to_float(value):
    text = clean_text(value).replace(",", "")
    if not text: return 0.0
    matches = list(re.finditer(r"[-+]?\d+(?:\.\d+)?", text))
    try: return float(matches[-1].group(0)) if matches else 0.0
    except: return 0.0

# --- GET COMPANY INFO (EXACT LOGIC FROM APP1.PY) ---
def get_company_info():
    # Re-inserting the <TDL><TDLMESSAGE> wrappers for dynamic XML TDL execution.
    xml = (
        "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
        "<TYPE>COLLECTION</TYPE><ID>MyCompanyInfo</ID></HEADER><BODY><DESC>"
        "<STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT></STATICVARIABLES>"
        "<TDL><TDLMESSAGE>"
        "<COLLECTION NAME=\"MyCompanyInfo\"><TYPE>Company</TYPE>"
        "<FETCH>Name, StartingFrom, EndingAt</FETCH>"
        "<FILTER>IsActiveCompany</FILTER>"
        "</COLLECTION>"
        "<SYSTEM TYPE=\"Formulae\" NAME=\"IsActiveCompany\">$Name = ##SVCURRENTCOMPANY</SYSTEM>"
        "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )
    try:
        r = requests.post(URL, data=xml.encode("utf-8"), timeout=10)
        cleaned = xml_cleanup(r.text)
        root = ET.fromstring(cleaned.encode("utf-8"))
        for cmp in root.iter():
            if strip_ns(cmp.tag).upper() == "COMPANY":
                name = clean_text(cmp.findtext("NAME"))
                start = clean_text(cmp.findtext("STARTINGFROM"))
                end = clean_text(cmp.findtext("ENDINGAT"))
                if name: return name, start, end
    except: pass
    return "", "", ""

COMPANY_NAME, FROM_DATE, TO_DATE = get_company_info()


def format_tally_date(value):
    value = clean_text(value)
    return f"{value[:4]}-{value[4:6]}-{value[6:8]}" if re.fullmatch(r"\d{8}", value) else value


def tally_request_date(value):
    text = clean_text(value)
    for fmt in ("%Y%m%d", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%Y"):
        try:
            return datetime.strptime(text, fmt).strftime("%Y%m%d")
        except ValueError:
            pass
    return text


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



# --- FETCH STOCK ITEMS (EXACT LOGIC FROM APP1.PY) ---
static_vars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
if COMPANY_NAME:
    static_vars.append(f"<SVCURRENTCOMPANY>{escape(COMPANY_NAME)}</SVCURRENTCOMPANY>")
# Pass the period explicitly: without it Tally values stock over whatever period an earlier
# request (for example another Power BI script) left behind.
HAS_PERIOD = FROM_DATE.isdigit() and len(FROM_DATE) == 8 and TO_DATE.isdigit() and len(TO_DATE) == 8


def build_stock_items_request(sv_from, sv_to):
    period = f"<SVFROMDATE TYPE='Date'>{sv_from}</SVFROMDATE><SVTODATE TYPE='Date'>{sv_to}</SVTODATE>" if HAS_PERIOD else ""
    return (
    "<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST>"
    "<TYPE>COLLECTION</TYPE><ID>MyStockItems</ID></HEADER><BODY><DESC>"
    f"<STATICVARIABLES>{''.join(static_vars)}{period}</STATICVARIABLES>"
    "<TDL><TDLMESSAGE>"
    "<COLLECTION NAME=\"MyStockItems\"><TYPE>StockItem</TYPE>"
    "<FETCH>Name, Parent, Category, LedgerName, OpeningBalance, OpeningValue, BasicValue, BasicQty, OpeningRate</FETCH>"
    "<COMPUTE>ClosingBalance:$_ClosingBalance</COMPUTE>"
    "<COMPUTE>ClosingValue:$_ClosingValue</COMPUTE>"
    "<COMPUTE>ClosingRate:$_ClosingRate</COMPUTE>"
    + (PERIOD_ECHO_COMPUTE if HAS_PERIOD else "") +
    "</COLLECTION>"
    "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
)

def post_to_tally(xml_text):
    response = requests.post(URL, data=xml_text.encode("utf-8"), timeout=120)
    response.raise_for_status()
    return response.text


root = ET.fromstring(xml_cleanup(fetch_exact_period(post_to_tally, build_stock_items_request, FROM_DATE, TO_DATE)).encode("utf-8"))

rows = []
for elem in root.iter():
    if strip_ns(elem.tag).upper() == "STOCKITEM":
        name = one_line(elem.get("NAME") or elem.findtext("NAME"))
        if not name: continue 

        # Godown detection from Batch Allocations if available
        godown = ""
        for child in elem:
            if "BATCHALLOCATIONS" in strip_ns(child.tag).upper():
                godown = one_line(child.findtext("GODOWNNAME"))
                break

        rows.append({
            "Name": name,
            "Parent": one_line(elem.findtext("PARENT")),
            "Category": one_line(elem.findtext("CATEGORY")),
            "LedgerName": one_line(elem.findtext("LEDGERNAME")),
            "OpeningBalance": to_float(elem.findtext("OPENINGBALANCE")),
            "OpeningValue": to_float(elem.findtext("OPENINGVALUE")),
            "ClosingBalance": to_float(elem.findtext("CLOSINGBALANCE")),
            "ClosingValue": to_float(elem.findtext("CLOSINGVALUE")),
            "GodownName": godown,
            "CompanyName": COMPANY_NAME,
            "FromDate": FROM_DATE,
            "ToDate": TO_DATE
        })

# Use the specific name for Power BI
StockItem = pd.DataFrame(rows)
