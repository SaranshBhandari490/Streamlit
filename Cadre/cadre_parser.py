"""Parsing logic for Cadre quotation emails (.msg) and the quote PDFs attached to them.

Conventions follow the client's sample spreadsheet (cadre_sample.xlsx):
  * Brand is always "Cadre Wire Group"; Country is always "USA"
  * FirstName / LastName come from the quote's Contact name (not the Salesperson)
  * Address, City, State and ZipCode are copied exactly as printed (ZipCode stored as text)
    (City is Title-cased by the app page, cadre_app.py)
  * Company is copied as printed (optional Title Case for ALL-CAPS names)
  * item_desc is every line under the item code, joined with ", "
  * TAX is its own row under the quote's items, amount in TotalSales only
"""
import hashlib
import io
import logging
import os
import re
import tempfile
import zipfile
from datetime import datetime

import extract_msg
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

PARSER_VERSION = "2.10"
BRAND = "Cadre Wire Group"

# Spec sheets and other attachments make pdfminer log harmless font messages.
logging.getLogger("pdfminer").setLevel(logging.ERROR)

ALL_COLUMNS = [
    "ReferralManager", "ReferralEmail", "Brand", "QuoteNumber", "QuoteDate", "Company",
    "FirstName", "LastName", "ContactEmail", "ContactPhone", "Address", "County", "City",
    "State", "ZipCode", "Country", "item_id", "item_desc", "UnitPrice", "TotalSales",
    "QuoteValidDate", "CustomerNumber", "manufacturer_Name", "PDF", "DemoQuote",
    "about_experience", "about_me", "college_1", "college_1_degree", "college_1_end",
    "college_1_start", "college_2", "college_2_end", "college_2_degree", "month_of_joining",
    "linkedin_title", "linkedin_state", "linkedin_country", "linkedin_city", "college_2_start",
    "phone_researched", "webaddress", "duns", "sic", "naics", "parent_name", "line_of_business",
    "no_of_employees", "raw_company", "raw_address", "raw_city", "raw_state", "raw_zip_code",
    "raw_country", "latitude", "longitude", "dnb_sales_value", "dnb_trade_style", "zip_4_digit",
    "google_company", "google_address", "google_city", "google_state", "google_zip_code",
    "google_phone", "google_country", "google_webaddress", "searched_on_google",
]

# The 20 green columns in the client's template: the only ones this app fills.
GREEN_COLUMNS = [
    "ReferralEmail", "Brand", "QuoteNumber", "QuoteDate", "Company", "FirstName", "LastName",
    "Address", "County", "City", "State", "ZipCode", "Country", "item_id", "item_desc",
    "UnitPrice", "TotalSales", "QuoteValidDate", "CustomerNumber", "PDF",
]

DATE_COLUMNS = ["QuoteDate", "QuoteValidDate"]
TEXT_COLUMNS = ["ZipCode"]

US_STATES = set(
    "AL AK AZ AR CA CO CT DE FL GA HI ID IL IN IA KS KY LA ME MD MA MI MN MS MO MT NE NV NH NJ "
    "NM NY NC ND OH OK OR PA RI SC SD TN TX UT VT VA WA WV WI WY DC PR GU VI AS MP".split()
)
US_COUNTRY_FORMS = {"usa", "us", "unitedstates", "unitedstatesofamerica", "america"}

# ---------- regular expressions ----------
QUOTE_RE = re.compile(r"Quote\s+(\d+)\s+Date\s+(\d{2}/\d{2}/\d{4})")
CUSTOMER_RE = re.compile(r"^Customer\s+(\d+)\s*$", re.M)
CONTACT_RE = re.compile(r"^Contact\s+(.+)$", re.M)
GOOD_THROUGH_RE = re.compile(r"Quote Good Through\s+(\d{2}/\d{2}/\d{4})")
CITY_RE = re.compile(r"^(?P<city>.+?),\s*(?P<state>[A-Za-z]{2})\s+(?P<zip>[\w-]+)$")
# Item line: line no, item code (may contain spaces, e.g. "W.8-2 VNTC"), ordered qty + unit,
# price + unit, extension
ITEM_RE = re.compile(
    r"^(\d+)\s+(\S+(?:\s\S+)*?)\s+([\d,]+(?:\.\d+)?)\s*[A-Z]{1,4}\s+([\d,]+(?:\.\d+)?)[A-Z]{0,4}"
    r"\s+(?:([\d,]+\.\d{2})|([A-Za-z][A-Za-z ]*))$"
)
TAX_RE = re.compile(r"^Tax\s+([\d,]+(?:\.\d+)?)$")
PRODUCT_RE = re.compile(r"^Product\s+([\d,]+(?:\.\d+)?)$")
TOTALS_END_RE = re.compile(r"^(Product|Total)\s+[\d,]+(\.\d+)?$")
PAGE_FOOTER_RE = re.compile(r"^Page \d+ of \d+")
EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")


# ---------- small helpers ----------
def to_number(text):
    """'4,000.00000MFT' -> 4000 ; '49.65' -> 49.65 ; '12,882.35294EAC' -> 12882.35294"""
    if text is None:
        return None
    s = text.replace(",", "").strip()
    s = re.sub(r"[A-Za-z]+$", "", s).strip()
    if not s:
        return None
    val = round(float(s), 5)
    return int(val) if val.is_integer() else val


def to_date(text):
    return datetime.strptime(text, "%m/%d/%Y") if text else None


def smart_title(text):
    """Title-case text only when it is ALL CAPS; mixed-case text is left exactly as printed."""
    if not text or not text.isupper():
        return text
    t = text.title()
    t = re.sub(r"(\d)(St|Nd|Rd|Th)\b", lambda m: m.group(1) + m.group(2).lower(), t)
    t = re.sub(r"(?<=[a-z])'([A-Z])\b", lambda m: "'" + m.group(1).lower(), t)
    t = re.sub(r"\b(Llc|Llp)\b", lambda m: m.group(1).upper(), t)
    t = re.sub(r"\bPo Box\b", "PO Box", t)
    t = re.sub(r"\bDba\b", "DBA", t)
    return t


def normalize_country(country, state):
    """USA / US / United States (of America) -> 'USA'. Blank + US state -> 'USA'."""
    c = (country or "").strip()
    if c:
        if re.sub(r"[.\s,]", "", c).lower() in US_COUNTRY_FORMS:
            return "USA"
        return c
    return "USA" if (state or "").upper() in US_STATES else ""


def format_contact_name(raw):
    """Return (FirstName, LastName) from the quote's Contact name.
    ALL-CAPS names are converted to Title Case. The first word is the first name and
    everything after it is the last name (e.g. 'DAKOTA VON SCHERR' -> Dakota / Von Scherr)."""
    s = (raw or "").strip()
    if s.isupper():
        s = s.title()
    parts = s.split()
    if not parts:
        return "", ""
    return parts[0], " ".join(parts[1:])


# ---------- PDF parsing ----------
def _group_words_into_lines(words, tolerance=3):
    """Group words into visual lines, allowing small differences in vertical position."""
    groups = []
    for w in sorted(words, key=lambda x: (x["top"], x["x0"])):
        if groups and abs(groups[-1]["top"] - w["top"]) <= tolerance:
            groups[-1]["words"].append(w)
        else:
            groups.append({"top": w["top"], "words": [w]})
    return [" ".join(x["text"] for x in sorted(g["words"], key=lambda x: x["x0"])) for g in groups]


def _parse_quoted_for(page):
    """Read the left-hand 'Quoted For' block only, so Ship To text is ignored."""
    words = page.extract_words()
    ship_x = None
    for i, w in enumerate(words[:-1]):
        if w["text"] == "Ship" and words[i + 1]["text"] == "To:":
            ship_x = w["x0"]
            break
    left_words = [w for w in words if ship_x is None or w["x0"] < ship_x - 2]
    lines = _group_words_into_lines(left_words)

    start = next((i for i, l in enumerate(lines) if l.startswith("Quoted For:")), None)
    if start is None:
        return {}
    name = lines[start][len("Quoted For:"):].strip()

    block = []
    for l in lines[start + 1:]:
        if l.startswith(("Quote Good", "Ship Via", "Standard Instructions", "Line Item")):
            break
        block.append(l)

    result = {"company": name, "address": "", "city": "", "state": "", "zip": "", "country": ""}
    idx = next((i for i, l in enumerate(block) if CITY_RE.match(l)), None)
    if idx is None:
        result["address"] = ", ".join(l for l in block if re.search(r"\d", l))
        return result

    m = CITY_RE.match(block[idx])
    result["city"], result["state"], result["zip"] = m.group("city"), m.group("state"), m.group("zip")
    above = block[:idx]
    # "DBA ..." lines belong to the company name; other lines form the address.
    dba = [l for l in above if l.upper().startswith("DBA ")]
    other = [l for l in above if not l.upper().startswith("DBA ")]
    result["company"] = " ".join([name] + dba)
    result["address"] = ", ".join(other)
    if idx + 1 < len(block):
        result["country"] = block[idx + 1]
    return result


def parse_quote_pdf(source):
    """Parse one Cadre quote PDF (file path or file-like object). Reads every page."""
    with pdfplumber.open(source) as pdf:
        lines = []        # every line of every page (used for header fields)
        body_lines = []   # lines used for line items
        for page_no, page in enumerate(pdf.pages):
            page_lines = [r.strip() for r in (page.extract_text() or "").split("\n") if r.strip()]
            lines.extend(page_lines)
            if page_no > 0:
                # Continuation pages repeat the quote header (Quote / Customer / Contact /
                # Salesperson ...) above the column-heading line. Drop all of that so it is
                # not read as item description. The item that was open at the end of the
                # previous page stays open (see the "Line Item" handling below).
                hdr = next((i for i, l in enumerate(page_lines)
                            if l.startswith("Line Item Ordered Price Extension")), None)
                if hdr is not None:
                    page_lines = page_lines[hdr + 1:]
            body_lines.extend(page_lines)
        full_text = "\n".join(lines)
        quoted_for = _parse_quoted_for(pdf.pages[0])

    header = {}
    m = QUOTE_RE.search(full_text)
    if m:
        header["quote_number"], header["quote_date"] = m.group(1), m.group(2)
    m = GOOD_THROUGH_RE.search(full_text)
    header["valid_date"] = m.group(1) if m else None
    m = CUSTOMER_RE.search(full_text)
    header["customer"] = m.group(1) if m else None
    # Contact is read from the header block only (above "Quoted For"), never from the body.
    header_text = full_text.split("Quoted For:")[0]
    m = CONTACT_RE.search(header_text)
    header["contact"] = m.group(1).strip() if m else ""

    items, tax, product_total = [], None, None
    current, in_items = None, False
    for line in body_lines:
        if line.startswith("Line Item Ordered Price Extension"):
            in_items, current = True, None
            continue
        if PAGE_FOOTER_RE.match(line):
            continue
        pm = PRODUCT_RE.match(line)
        if pm and product_total is None:
            product_total = to_number(pm.group(1))
        if TOTALS_END_RE.match(line):
            in_items, current = False, None
        tm = TAX_RE.match(line)
        if tm and not in_items:
            tax = to_number(tm.group(1))
            continue
        if not in_items:
            continue
        im = ITEM_RE.match(line)
        if im:
            current = {
                "item_id": im.group(2),
                "unit_price": to_number(im.group(4)),
                # Extension is normally an amount; some quotes print a status word
                # (e.g. "Completed") instead. In that case TotalSales stays blank.
                "total": to_number(im.group(5)) if im.group(5) else None,
                "total_text": (im.group(6) or "").strip() or None,
                "desc_lines": [],
            }
            items.append(current)
        elif current is not None:
            # Every line under the item code is part of the description, kept as printed.
            current["desc_lines"].append(line)

    for it in items:
        desc = ", ".join(l.strip(" ,") for l in it.pop("desc_lines") if l.strip(" ,"))
        it["item_desc"] = desc or None

    return {
        "header": header,
        "quoted_for": quoted_for,
        "items": items,
        "tax": tax,
        "product_total": product_total,
    }


def build_rows(info, referral_email, title_case=False):
    """Turn parsed quote info into export rows: one per item, plus a TAX row if tax > 0."""
    h, q = info["header"], info["quoted_for"]
    first, last = format_contact_name(h.get("contact", ""))
    state = q.get("state") or ""
    fix = smart_title if title_case else (lambda x: x)

    base = {
        "ReferralEmail": referral_email or None,
        "Brand": BRAND,
        "QuoteNumber": int(h["quote_number"]) if h.get("quote_number") else None,
        "QuoteDate": to_date(h.get("quote_date")),
        "Company": fix(q.get("company")) or None,
        "FirstName": first or None,
        "LastName": last or None,
        "Address": q.get("address") or None,
        "County": None,
        "City": q.get("city") or None,
        "State": state or None,
        "ZipCode": q.get("zip") or None,
        "Country": normalize_country(q.get("country"), state) or None,
        "QuoteValidDate": to_date(h.get("valid_date")),
        "CustomerNumber": int(h["customer"]) if h.get("customer") else None,
        "PDF": f"{BRAND}_{h.get('quote_number')}.pdf",
    }

    rows = []
    for it in info["items"]:
        row = dict(base)
        row.update({
            "item_id": it["item_id"],
            "item_desc": it["item_desc"],
            "UnitPrice": it["unit_price"],
            "TotalSales": it["total"],
        })
        rows.append(row)

    if info.get("tax") and info["tax"] > 0:
        row = dict(base)
        row.update({"item_id": "TAX", "item_desc": None, "UnitPrice": None, "TotalSales": info["tax"]})
        rows.append(row)
    return rows


# ---------- .msg handling ----------
def sender_email(msg):
    for candidate in (getattr(msg, "sender", None), getattr(msg, "sender_email", None)):
        if candidate:
            found = EMAIL_RE.search(str(candidate))
            if found:
                return found.group(0).lower()
    return None


def check_quote(info, label):
    """Return a list of warnings if the parsed quote looks incomplete."""
    warnings = []
    h, q = info["header"], info["quoted_for"]
    if not h.get("quote_number"):
        warnings.append(f"{label}: quote number not found in the PDF.")
    if not info["items"]:
        warnings.append(f"{label}: no line items found in the PDF.")
    if not h.get("valid_date"):
        warnings.append(f"{label}: 'Quote Good Through' date not found.")
    if not h.get("customer"):
        warnings.append(f"{label}: customer number not found.")
    if not h.get("contact"):
        warnings.append(f"{label}: contact name not found, FirstName and LastName left blank.")
    if not q.get("city"):
        warnings.append(f"{label}: could not read city/state/zip from 'Quoted For'.")
    for it in info["items"]:
        if it.get("total_text"):
            warnings.append(
                f"{label}: item {it['item_id']} shows '{it['total_text']}' instead of an amount "
                f"in the Extension column, so TotalSales was left blank."
            )
    if info.get("tax") and info.get("product_total") is not None and info["tax"] > info["product_total"]:
        warnings.append(
            f"{label}: tax ({info['tax']:,.2f}) is larger than the product total "
            f"({info['product_total']:,.2f}). Please check this quote."
        )
    if info["items"] and info.get("product_total") is not None:
        s = round(sum(i["total"] or 0 for i in info["items"]), 2)
        if abs(s - info["product_total"]) > 0.01:
            warnings.append(
                f"{label}: line items add up to {s:,.2f} but the PDF product total is "
                f"{info['product_total']:,.2f}. A line item may have been missed."
            )
    return warnings


def parse_msg_bytes(data, filename, title_case=False, pdf_sink=None):
    """Parse one .msg upload. Returns (rows, warnings).

    If a list is passed as pdf_sink, every quote PDF that was used for extraction is
    appended to it as (file_name, pdf_bytes), where file_name is the name used in the
    PDF column: "Cadre Wire Group_<QuoteNumber>.pdf".
    """
    warnings = []
    with tempfile.NamedTemporaryFile(suffix=".msg", delete=False) as tmp:
        tmp.write(data)
        path = tmp.name
    try:
        msg = extract_msg.Message(path)
        email = sender_email(msg)
        if not email:
            warnings.append(f"{filename}: sender email not found, ReferralEmail left blank.")
        pdf_blobs = []
        for att in msg.attachments:
            name = att.longFilename or att.shortFilename or ""
            if name.lower().endswith(".pdf") and att.data:
                pdf_blobs.append((name, att.data))
        msg.close()
    finally:
        os.remove(path)

    if not pdf_blobs:
        return [], warnings + [f"{filename}: no quote PDF attached."]

    rows, quote_pdfs_found, skipped = [], 0, []
    for pdf_name, blob in pdf_blobs:
        try:
            info = parse_quote_pdf(io.BytesIO(blob))
        except Exception as e:
            warnings.append(f"{filename}: could not read the attached PDF {pdf_name} ({e}).")
            continue
        # Emails may also carry spec sheets or other PDFs. Only a PDF that has a quote
        # number or line items is treated as a quote; the others are ignored.
        if not info["header"].get("quote_number") and not info["items"]:
            skipped.append(pdf_name)
            continue
        quote_pdfs_found += 1
        if pdf_sink is not None:
            quote_no = info["header"].get("quote_number")
            target_name = f"{BRAND}_{quote_no}.pdf" if quote_no else pdf_name
            pdf_sink.append((target_name, blob))
        warnings.extend(check_quote(info, filename))
        rows.extend(build_rows(info, email, title_case=title_case))

    if quote_pdfs_found == 0:
        warnings.append(
            f"{filename}: none of the attached PDFs looked like a quote ({', '.join(skipped)})."
        )
    return rows, warnings


# ---------- ZIP of the source PDFs ----------
def build_pdf_zip(pdf_files):
    """ZIP of the quote PDFs the data was extracted from, named like the PDF column in the
    Excel ("Cadre Wire Group_<QuoteNumber>.pdf"). Identical PDFs (e.g. the same email
    uploaded twice) are included once; different PDFs that share a name get a " (2)",
    " (3)" ... suffix."""
    buffer = io.BytesIO()
    seen_hashes, used_names = set(), set()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, blob in pdf_files:
            digest = hashlib.sha256(blob).hexdigest()
            if digest in seen_hashes:
                continue
            seen_hashes.add(digest)
            base, ext = os.path.splitext(os.path.basename(name) or "quote.pdf")
            candidate, n = base + ext, 2
            while candidate.lower() in used_names:
                candidate = f"{base} ({n}){ext}"
                n += 1
            used_names.add(candidate.lower())
            zf.writestr(candidate, blob)
    buffer.seek(0)
    return buffer


# ---------- Excel output ----------
def build_workbook(rows):
    """Excel file with all 68 template headers; the 20 client columns are green."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Combined"
    green = PatternFill(start_color="FF92D050", end_color="FF92D050", fill_type="solid")

    for c, name in enumerate(ALL_COLUMNS, start=1):
        cell = ws.cell(row=1, column=c, value=name)
        if name in GREEN_COLUMNS:
            cell.fill = green

    for r, row in enumerate(rows, start=2):
        for c, name in enumerate(ALL_COLUMNS, start=1):
            value = row.get(name)
            cell = ws.cell(row=r, column=c, value=value)
            if name in DATE_COLUMNS and value is not None:
                cell.number_format = "MM\\/DD\\/YYYY"
            if name in TEXT_COLUMNS and value is not None:
                cell.value = str(value)
                cell.number_format = "@"

    for c, name in enumerate(ALL_COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(c)].width = max(12, min(35, len(name) + 2))
    ws.freeze_panes = "A2"

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer
