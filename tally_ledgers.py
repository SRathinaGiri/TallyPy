import re
import requests
import pandas as pd
import xml.etree.ElementTree as ET
from decimal import Decimal, InvalidOperation
from xml.sax.saxutils import escape
from datetime import datetime, timedelta

# Power BI / Tally configuration
HOST = "localhost"
PORT = "9000"
COMPANY = ""      # Leave blank to auto-detect
FROM_DATE = ""    # Balances period; leave blank for the company's books period
TO_DATE = ""

LEDGER_COLUMNS = [
    "MasterID", "Name", "PrimaryGroup", "Nature", "NatureOfGroup", "PAN",
    "StartingFrom", "CurrencyName", "StateName", "Parent", "PartyGSTIN",
    "OpeningBalance", "ClosingBalance", "CompanyName", "FromDate", "ToDate"
]

CURRENCY_SYMBOL_FALLBACKS = {
    "INR": "₹", "INDIAN RUPEE": "₹", "RUPEE": "₹", "RUPEES": "₹", "RS": "₹", "RS.": "₹",
    "USD": "$", "US DOLLAR": "$", "DOLLAR": "$", "EUR": "€", "EURO": "€",
    "GBP": "£", "POUND": "£", "POUND STERLING": "£", "AED": "د.இ", "DIRHAM": "د.இ", "": "",
}

PRIMARY_GROUPS = {"Capital Account", "Reserves & Surplus", "Loans (Liability)", "Bank OD A/c", "Secured Loans", "Unsecured Loans", "Current Liabilities", "Duties & Taxes", "Provisions", "Sundry Creditors", "Fixed Assets", "Investments", "Current Assets", "Stock-in-hand", "Deposits (Asset)", "Loans & Advances (Asset)", "Bank Accounts", "Cash-in-hand", "Sundry Debtors", "Misc. Expenses (ASSET)", "Suspense Account", "Branch / Divisions", "Sales Accounts", "Purchase Accounts", "Direct Incomes", "Indirect Incomes", "Direct Expenses", "Indirect Expenses"}

# --- XML helper functions ---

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

def first_non_empty_text(elem, names):
    for name in names:
        v = direct_child_text(elem, name)
        if v: return v
    return ""

def first_descendant_text(elem, local_name):
    for child in elem.iter():
        if strip_ns(child.tag).upper() == local_name.upper():
            val = one_line(child.text)
            if val: return val
    return ""

def normalize_amount_text(value):
    text = clean_text(value).replace(",", "")
    if not text: return ""
    matches = list(re.finditer(r"[-+]?\d+(?:\.\d+)?", text))
    if not matches: return text
    token = matches[-1].group(0)
    try: return f"{Decimal(token):.2f}"
    except InvalidOperation: return token

def to_decimal(value, default=Decimal("0.00")):
    value = normalize_amount_text(value)
    if not value: return default
    try: return Decimal(value)
    except InvalidOperation: return default

def to_float(value):
    return float(to_decimal(value))

def format_tally_date(value):
    value = clean_text(value)
    if re.fullmatch(r"\d{8}", value):
        return f"{value[:4]}-{value[4:6]}-{value[6:8]}"
    return value

def nature_from_primary_group(primary_group):
    pg = clean_text(primary_group).lower()
    if pg in ["current assets", "fixed assets", "investments", "misc. expenses (asset)", "bank accounts", "cash-in-hand", "deposits (asset)", "loans & advances (asset)", "stock-in-hand", "sundry debtors"]:
        return "BS", "Assets"
    elif pg in ["capital account", "current liabilities", "loans (liability)", "suspense account", "branch / divisions", "bank od a/c", "duties & taxes", "provisions", "reserves & surplus", "secured loans", "sundry creditors", "unsecured loans"]:
        return "BS", "Liabilities"
    elif pg in ["direct incomes", "indirect incomes", "sales accounts"]:
        return "PL", "Income"
    elif pg in ["direct expenses", "indirect expenses", "purchase accounts"]:
        return "PL", "Expenses"
    return "Unknown", "Unknown"

def ledger_primary_group(ledger_name, ledger_meta):
    seen = set()
    current = clean_text(ledger_name)
    while current and current not in seen:
        seen.add(current)
        meta = ledger_meta.get(current, {})
        parent = clean_text(meta.get("Parent", ""))
        if not parent: return ""
        if parent in PRIMARY_GROUPS: return parent
        current = parent
    return ""

def post_to_tally(url, xml_text):
    r = requests.post(url, data=xml_text.encode("utf-8"), headers={"Content-Type": "text/xml; charset=utf-8"}, timeout=120)
    r.raise_for_status()
    return r.text

def parse_xml_root(xml_text):
    if not xml_text: return ET.Element("ROOT")
    try:
        cleaned = xml_cleanup(xml_text)
        return ET.fromstring(cleaned.encode("utf-8"))
    except: return ET.Element("ROOT")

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
    try:
        root = parse_xml_root(post_to_tally(url, xml))
        for cmp in root.iter():
            if strip_ns(cmp.tag).upper() == "COMPANY":
                name = clean_text(cmp.get("NAME")) or direct_child_text(cmp, "NAME")
                start = direct_child_text(cmp, "STARTINGFROM")
                end = direct_child_text(cmp, "ENDINGAT")
                if name: return name, start, end
    except: pass
    return "", "", ""

def fetch_tally_metadata(url, company):
    static_vars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
    if company: static_vars.append(f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>")
    v_xml = f"<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST><TYPE>COLLECTION</TYPE><ID>AllVTypes</ID></HEADER><BODY><DESC><STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES><TDL><TDLMESSAGE><COLLECTION NAME=\"AllVTypes\"><TYPE>VoucherType</TYPE><FETCH>Name, Parent</FETCH></COLLECTION></TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    g_xml = f"<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST><TYPE>COLLECTION</TYPE><ID>AllGroups</ID></HEADER><BODY><DESC><STATICVARIABLES>{''.join(static_vars)}</STATICVARIABLES><TDL><TDLMESSAGE><COLLECTION NAME=\"AllGroups\"><TYPE>Group</TYPE><FETCH>Name, Parent, Nature, _PrimaryGroup</FETCH></COLLECTION></TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    vtype_map, group_map = {}, {}
    try:
        rv = parse_xml_root(post_to_tally(url, v_xml))
        for vt in rv.iter():
            if strip_ns(vt.tag).upper() == "VOUCHERTYPE":
                n, p = direct_child_text(vt, "NAME"), direct_child_text(vt, "PARENT")
                if n: vtype_map[n] = p or n
        rg = parse_xml_root(post_to_tally(url, g_xml))
        for g in rg.iter():
            if strip_ns(g.tag).upper() == "GROUP":
                n, p, nat, pri = direct_child_text(g, "NAME"), direct_child_text(g, "PARENT"), direct_child_text(g, "NATURE"), direct_child_text(g, "_PRIMARYGROUP")
                if n: group_map[n] = {"Parent": p, "Nature": nat, "PrimaryGroup": pri}
        base_types = {"Sales", "Purchase", "Journal", "Receipt", "Payment", "Debit Note", "Credit Note", "Contra"}
        for _ in range(5):
            for vt_n, p_n in vtype_map.items():
                if p_n and p_n not in base_types and p_n in vtype_map: vtype_map[vt_n] = vtype_map[p_n]
            for g_n, gi in group_map.items():
                p = gi.get("Parent")
                if p and not gi.get("Nature") and p in group_map: gi["Nature"] = group_map[p].get("Nature")
                if p and not gi.get("PrimaryGroup") and p in group_map: gi["PrimaryGroup"] = group_map[p].get("PrimaryGroup")
    except: pass
    return vtype_map, group_map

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



def build_ledger_request_xml(company, sv_from="", sv_to=""):
    sv = f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>" if company else ""
    if sv_from and sv_to:
        sv += f"<SVFROMDATE TYPE='Date'>{escape(sv_from)}</SVFROMDATE><SVTODATE TYPE='Date'>{escape(sv_to)}</SVTODATE>"
    return (
        f"<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>EXPORT</TALLYREQUEST><TYPE>COLLECTION</TYPE><ID>MyLedgers</ID></HEADER><BODY><DESC><STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>{sv}</STATICVARIABLES><TDL><TDLMESSAGE>"
        "<COLLECTION NAME=\"MyLedgers\"><TYPE>Ledger</TYPE><FETCH>Name, Parent, PartyGSTIN, MasterID, StartingFrom, CurrencyName, LedStateName, StateName, OpeningBalance, ClosingBalance, IncomeTaxNumber</FETCH><COMPUTE>PrimaryGroup:$_PrimaryGroup</COMPUTE><COMPUTE>CurrencyFormalName:$FormalName:Currency:$CurrencyName</COMPUTE><COMPUTE>CurrencySymbol:$UnicodeSymbol:Currency:$CurrencyName</COMPUTE><COMPUTE>CurrencyOriginalSymbol:$OriginalSymbol:Currency:$CurrencyName</COMPUTE>"
        + (PERIOD_ECHO_COMPUTE if sv_from and sv_to else "") + "</COLLECTION></TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )

def parse_ledgers(root, group_map):
    ledger_rows, ledger_lookup = [], {}
    for elem in root.iter():
        if strip_ns(elem.tag).upper() != "LEDGER": continue
        name = one_line(elem.get("NAME")) or direct_child_text(elem, "NAME")
        if not name: continue
        parent = direct_child_text(elem, "PARENT"); gi = group_map.get(parent, {})
        row = {"MasterID": clean_text(elem.get("MASTERID")) or direct_child_text(elem, "MASTERID"), "Name": name, "PrimaryGroup": gi.get("PrimaryGroup") or first_non_empty_text(elem, ["PRIMARYGROUP"]) or first_descendant_text(elem, "PRIMARYGROUP"), "Nature": "", "NatureOfGroup": gi.get("Nature", ""), "PAN": first_non_empty_text(elem, ["INCOMETAXNUMBER", "PAN"]) or first_descendant_text(elem, "INCOMETAXNUMBER"), "StartingFrom": direct_child_text(elem, "STARTINGFROM") or first_descendant_text(elem, "STARTINGFROM"), "CurrencyNameRaw": direct_child_text(elem, "CURRENCYNAME") or first_descendant_text(elem, "CURRENCYNAME"), "CurrencyFormalNameRaw": direct_child_text(elem, "CURRENCYFORMALNAME") or first_descendant_text(elem, "CURRENCYFORMALNAME"), "CurrencySymbolRaw": direct_child_text(elem, "CURRENCYSYMBOL") or first_descendant_text(elem, "CURRENCYSYMBOL"), "CurrencyOriginalSymbolRaw": direct_child_text(elem, "CURRENCYORIGINALSYMBOL") or first_descendant_text(elem, "CURRENCYORIGINALSYMBOL"), "StateName": first_non_empty_text(elem, ["LEDSTATENAME", "STATENAME"]) or first_descendant_text(elem, "STATENAME"), "Parent": parent, "PartyGSTIN": first_non_empty_text(elem, ["PARTYGSTIN", "GSTIN"]) or first_descendant_text(elem, "PARTYGSTIN"), "OpeningBalance": to_float(first_non_empty_text(elem, ["OPENINGBALANCE"]) or first_descendant_text(elem, "OPENINGBALANCE")), "ClosingBalance": to_float(first_non_empty_text(elem, ["CLOSINGBALANCE"]) or first_descendant_text(elem, "CLOSINGBALANCE"))}
        ledger_rows.append(row); ledger_lookup[name] = row
    for r in ledger_rows:
        if not r["PrimaryGroup"]: r["PrimaryGroup"] = ledger_primary_group(r["Name"], ledger_lookup)
        pg = r["PrimaryGroup"]
        if not r["NatureOfGroup"] and pg: r["NatureOfGroup"] = group_map.get(pg, {}).get("Nature", "")
        if r["NatureOfGroup"]:
            nv = r["NatureOfGroup"].lower()
            if nv in ["assets", "liabilities"]: r["Nature"] = "BS"
            elif nv in ["income", "expenses"]: r["Nature"] = "PL"
        if not r["Nature"] and pg:
            bs_pl, nog = nature_from_primary_group(pg); r["Nature"], r["NatureOfGroup"] = bs_pl, nog
        cur_k = clean_text(r.get("CurrencyFormalNameRaw") or r.get("CurrencyNameRaw")).upper()
        r["CurrencyName"] = CURRENCY_SYMBOL_FALLBACKS.get(cur_k, clean_text(r.get("CurrencySymbolRaw") or r.get("CurrencyOriginalSymbolRaw")))
    return ledger_rows

# --- EXECUTION ---

url = f"http://{HOST}:{PORT}"
det_name, det_start, det_end = get_company_info(HOST, PORT)
sel_comp = COMPANY or det_name
_, group_map = fetch_tally_metadata(url, sel_comp)

sel_from = FROM_DATE or det_start
sel_to = TO_DATE or det_end
root = parse_xml_root(fetch_exact_period(lambda xml_text: post_to_tally(url, xml_text),
                                         lambda sv_from, sv_to: build_ledger_request_xml(sel_comp, sv_from, sv_to), sel_from, sel_to))
rows = parse_ledgers(root, group_map)

Ledger = pd.DataFrame(rows, columns=LEDGER_COLUMNS)
Ledger['CompanyName'] = sel_comp
Ledger['FromDate'] = format_tally_date(tally_request_date(sel_from))
Ledger['ToDate'] = format_tally_date(tally_request_date(sel_to))
Ledger = Ledger[LEDGER_COLUMNS]
