"""
Parser for Alcorn Industrial quotation PDFs.

Extracts the header fields (quote #, date, salesperson, customer, ship-to
address, contact) plus one row per line item, and returns them shaped to
match the 57-column Alcorn export template, with the 19 "highlighted"
columns populated.
"""

import re
from difflib import SequenceMatcher
from collections import defaultdict
from datetime import datetime
import pdfplumber

# The 57 columns from the master export template, in order.
ALL_COLUMNS = [
    "ReferralManagerCode", "ReferralManager", "ReferralEmail", "Brand",
    "QuoteNumber", "QuoteVersion", "QuoteDate", "QuoteValidDate",
    "Customer Number/ID", "Company", "Address", "County", "City", "State",
    "ZipCode", "Country", "FirstName", "LastName", "ContactEmail",
    "ContactPhone", "Webaddress", "item_id", "item_desc", "UOM", "Quantity",
    "Unit Price", "List Price", "TotalSales", "Manufacturer_ID",
    "manufacturer_Name", "Writer Name", "CustomerPONumber", "PDF",
    "DemoQuote", "Duns", "SIC", "NAICS", "LineOfBusiness", "LinkedinProfile",
    "PhoneResearched", "PhoneSupplied", "ParentName", "about_experience",
    "about_me", "college_1", "college_1_degree", "college_1_end",
    "college_1_start", "college_2", "college_2_degree", "college_2_end",
    "college_2_start", "linkedin_city", "linkedin_country", "linkedin_state",
    "linkedin_title", "month_of_joining",
]

# The columns we can actually fill in from a quotation PDF.
HIGHLIGHT_COLUMNS = [
    "ReferralManagerCode", "Brand", "QuoteNumber", "QuoteDate",
    "Customer Number/ID", "Company", "Address", "City", "State", "ZipCode",
    "Country", "FirstName", "LastName", "ContactEmail", "item_id", "item_desc", "Quantity",
    "Unit Price", "TotalSales", "manufacturer_Name", "PDF",
]

PARSER_VERSION = "2026-10-19 v12 (no-digit items use whole text)"

BRAND = "Alcorn Industrial Inc"

CITY_STATE_ZIP_RE = re.compile(
    r"^(?P<city>.+?),?\s+"
    r"(?P<state>[A-Z]{2}|[A-Za-z]+(?:\s[A-Za-z]+)*),?\s+"
    r"(?P<zip>\d{5}(?:-\d{4})?|[A-Za-z]\d[A-Za-z]\s?\d[A-Za-z]\d)"
    r"(?:,?\s+(?P<country>[A-Za-z]+))?$"
)


def _normalize_state(state_raw):
    state_raw = state_raw.strip()
    if len(state_raw) == 2 and state_raw.isalpha():
        return state_raw.upper()
    return STATE_LOOKUP.get(state_raw.lower())


def _clean(value):
    """Trim leading/trailing whitespace and collapse any internal run of
    whitespace down to a single space."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def _proper_case(value):
    """Convert an ALL-CAPS (or mixed-case) address/city string to normal
    Title Case, e.g. 'INDIANAPOLIS' -> 'Indianapolis',
    '4951 W 96 STREET' -> '4951 W 96 Street'. Leaves values that are
    already mixed-case (not all uppercase) alone, since those are likely
    intentional (e.g. 'McDonald')."""
    value = _clean(value)
    if not value or not value.isupper():
        return value
    return value.title()


def _date_to_compact(date_str):
    """'Aug 11, 2026' -> '20260811'. Returns '' if it can't be parsed."""
    date_str = _clean(date_str)
    for fmt in ("%b %d, %Y", "%B %d, %Y", "%m/%d/%Y", "%m-%d-%Y"):
        try:
            return datetime.strptime(date_str, fmt).strftime("%Y%m%d")
        except ValueError:
            continue
    return ""


def _date_to_mdy(date_str):
    """'Aug 11, 2026' -> '08-11-2026'. Returns the original (cleaned)
    string unchanged if it can't be parsed."""
    date_str = _clean(date_str)
    for fmt in ("%b %d, %Y", "%B %d, %Y", "%m/%d/%Y", "%m-%d-%Y"):
        try:
            return datetime.strptime(date_str, fmt).strftime("%m-%d-%Y")
        except ValueError:
            continue
    return date_str


def _dedupe_words(words):
    """Some PDFs fake bold text by printing the same glyphs twice with a
    near-identical position, which makes pdfplumber return the same word
    twice. Drop a word if an earlier word has the same text and an
    overlapping bounding box (within ~2pt)."""
    kept = []
    for w in words:
        is_dup = False
        for k in kept:
            if (
                w["text"] == k["text"]
                and abs(w["x0"] - k["x0"]) < 2
                and abs(w["top"] - k["top"]) < 2
            ):
                is_dup = True
                break
        if not is_dup:
            kept.append(w)
    return kept


def _cluster_rows(words, tol=3):
    """Group words that share (approximately) the same 'top' into rows."""
    rows = []
    for w in sorted(words, key=lambda w: w["top"]):
        for r in rows:
            if abs(r["top"] - w["top"]) <= tol:
                r["words"].append(w)
                break
        else:
            rows.append({"top": w["top"], "words": [w]})
    return rows


def _row_text(row):
    ws = sorted(row["words"], key=lambda w: w["x0"])
    return " ".join(w["text"] for w in ws).strip()


def _find_label_cell(tables, label):
    """Find a table cell whose text starts with `label` and return the
    (label, value) split on the first newline."""
    for table in tables:
        for row in table.rows:
            for cell_bbox in row.cells:
                if cell_bbox is None:
                    continue
        # fall back to extracted text matrix (easier than re-deriving text
        # from cell bboxes)
    return None


def _parse_labelled_row(text_table_row):
    """Given a list of cell strings like ['Reference\\nBill Eberhard', ...],
    return {label: value} for each cell."""
    out = {}
    for cell in text_table_row:
        if not cell:
            continue
        parts = cell.split("\n")
        label = parts[0].strip()
        value = parts[1].strip() if len(parts) > 1 else ""
        out[label] = value
    return out


def _extract_header_fields(page):
    tables = page.extract_tables()
    header = {}

    for t in tables:
        for row in t:
            row_text = [c for c in row]
            parsed = _parse_labelled_row(row_text)
            # Order Number cell looks like "Order Number\nQT385MR26"
            if "Order Number" in parsed and parsed["Order Number"]:
                header["QuoteNumber"] = parsed["Order Number"]
            # Top-right "Date" cell (next to Page), e.g. "Date\nAug 11, 2026"
            if "Date" in parsed and parsed["Date"]:
                header["TopDate"] = parsed["Date"]
            # Reference/PO Number/Customer No./Salesperson/Order Date row
            if "Reference" in parsed or "Customer No." in parsed or "Salesperson" in parsed:
                if parsed.get("Reference"):
                    header["Reference"] = parsed["Reference"]
                if parsed.get("Customer No."):
                    header["Customer Number/ID"] = parsed["Customer No."]
                if parsed.get("Salesperson"):
                    header["ReferralManagerCode"] = parsed["Salesperson"]
                if parsed.get("Order Date"):
                    header["OrderDate"] = parsed["Order Date"]

    return header


def _address_block_lines(page):
    """Locate the 'Sold To:' and 'Ship To:' text blocks by word position,
    since they sit in two side-by-side (non-tabular) columns."""
    words = _dedupe_words(page.extract_words())

    def find_label(text):
        for w in words:
            if w["text"] == text:
                return w
        return None

    sold_lbl = find_label("Sold")
    ship_lbl = find_label("Ship")
    if not sold_lbl or not ship_lbl:
        return None

    # Bottom boundary: top of the next table row (Reference/.../Order Date).
    # Column labels in that row aren't perfectly y-aligned with each other,
    # so use the topmost of them (minus a small buffer) as the cutoff.
    row_label_tops = [
        w["top"] for w in words
        if w["text"] in ("Reference", "Salesperson", "Terms")
    ]
    if row_label_tops:
        y_bottom = min(row_label_tops) - 5
    else:
        y_bottom = sold_lbl["bottom"] + 120

    y_top = sold_lbl["bottom"]
    # Divide the two boxes at the left edge of the Ship To box (just left of
    # its label), not halfway between the labels — a long Sold To line runs
    # past the halfway point and its last words would be read as Ship To.
    x_mid = ship_lbl["x0"] - 3

    sold_words = [
        w for w in words
        if y_top <= w["top"] < y_bottom and w["x0"] < x_mid
    ]
    ship_words = [
        w for w in words
        if y_top <= w["top"] < y_bottom and w["x0"] >= x_mid
    ]

    sold_rows = _cluster_rows(sold_words)
    ship_rows = _cluster_rows(ship_words)
    sold_lines = [_row_text(r) for r in sorted(sold_rows, key=lambda r: r["top"])]
    ship_lines = [_row_text(r) for r in sorted(ship_rows, key=lambda r: r["top"])]

    return sold_lines, ship_lines, x_mid


def _extract_address_blocks(page):
    result = _address_block_lines(page)
    if result is None:
        return {}, {}
    sold_lines, ship_lines, _ = result
    sold = _parse_address_lines(sold_lines)
    ship = _parse_address_lines(ship_lines, sold_company=sold.get("Company", ""))
    return sold, ship


def debug_address_blocks(file_bytes):
    """For the app's debug panel: the divider position and the raw lines the
    parser read from the Sold To and Ship To boxes of page 1."""
    with pdfplumber.open(file_bytes) as pdf:
        result = _address_block_lines(pdf.pages[0])
    if result is None:
        return {"x_mid": None, "sold_lines": [], "ship_lines": []}
    sold_lines, ship_lines, x_mid = result
    return {"x_mid": round(x_mid, 1), "sold_lines": sold_lines, "ship_lines": ship_lines}


EMAIL_RE = re.compile(r"^\S+@\S+\.\S+$")
EMAIL_FIND_RE = re.compile(r"[\w.+\-]+@[\w\-]+(?:\.[\w\-]+)+")


_EMAIL_LABEL_RE = re.compile(r"^\s*e-?mail(\s*address)?\s*[:\-]?\s*", re.IGNORECASE)


def _extract_emails(line):
    """If the whole line is made up of one or more email addresses
    (optionally preceded by a label like 'EMAIL:' and separated by ';',
    ',' or spaces), return them as a list. Otherwise return []."""
    body = _EMAIL_LABEL_RE.sub("", line.strip())
    parts = [p.strip() for p in re.split(r"[;,\s]+", body) if p.strip()]
    if parts and all(EMAIL_RE.match(p) for p in parts):
        return parts
    return []


def _is_email_line(line):
    """True if the whole line is just email address(es), with or without an
    'EMAIL:' style label."""
    return bool(_extract_emails(line))


US_STATES = {
    "alabama": "AL", "alaska": "AK", "arizona": "AZ", "arkansas": "AR",
    "california": "CA", "colorado": "CO", "connecticut": "CT", "delaware": "DE",
    "florida": "FL", "georgia": "GA", "hawaii": "HI", "idaho": "ID",
    "illinois": "IL", "indiana": "IN", "iowa": "IA", "kansas": "KS",
    "kentucky": "KY", "louisiana": "LA", "maine": "ME", "maryland": "MD",
    "massachusetts": "MA", "michigan": "MI", "minnesota": "MN", "mississippi": "MS",
    "missouri": "MO", "montana": "MT", "nebraska": "NE", "nevada": "NV",
    "new hampshire": "NH", "new jersey": "NJ", "new mexico": "NM", "new york": "NY",
    "north carolina": "NC", "north dakota": "ND", "ohio": "OH", "oklahoma": "OK",
    "oregon": "OR", "pennsylvania": "PA", "rhode island": "RI",
    "south carolina": "SC", "south dakota": "SD", "tennessee": "TN", "texas": "TX",
    "utah": "UT", "vermont": "VT", "virginia": "VA", "washington": "WA",
    "west virginia": "WV", "wisconsin": "WI", "wyoming": "WY",
    "district of columbia": "DC",
}

CA_PROVINCES = {
    "alberta": "AB", "british columbia": "BC", "manitoba": "MB",
    "new brunswick": "NB", "newfoundland and labrador": "NL",
    "nova scotia": "NS", "ontario": "ON", "prince edward island": "PE",
    "quebec": "QC", "saskatchewan": "SK", "northwest territories": "NT",
    "nunavut": "NU", "yukon": "YT",
}

STATE_LOOKUP = {**US_STATES, **CA_PROVINCES}

STREET_SUFFIXES = {
    "street", "st", "avenue", "ave", "boulevard", "blvd", "road", "rd",
    "drive", "dr", "lane", "ln", "way", "court", "ct", "circle", "cir",
    "highway", "hwy", "parkway", "pkwy", "place", "pl", "terrace", "ter",
    "trail", "trl", "suite", "ste", "building", "bldg", "floor", "fl",
    "plaza", "square", "sq", "expressway", "expy", "route", "rte",
}

# Matches an address block that's all on one line, e.g.
# "177 Gateway Blvd Statesboro, Georgia, 30458 USA" or
# "6850 Middlebelt Rd, Romulus, MI, 48174, USA"
_COMBINED_ADDR_RE = re.compile(
    r"^(?P<prefix>.+?),\s*"
    r"(?P<state>[A-Za-z]{2}|[A-Za-z]+(?:\s[A-Za-z]+)*),\s*"
    r"(?P<zip>\d{5}(?:-\d{4})?|[A-Za-z]\d[A-Za-z]\s?\d[A-Za-z]\d)"
    r"(?:[,\s]+(?P<country>[A-Za-z]+))?$"
)


def _normalize_zip(zip_val):
    if re.match(r"^[A-Za-z]\d[A-Za-z]\s?\d[A-Za-z]\d$", zip_val):
        zip_val = zip_val.upper().replace(" ", "")
        return zip_val[:3] + " " + zip_val[3:]
    return zip_val


def _split_address_city(prefix):
    """Split a run like '177 Gateway Blvd Statesboro' (no comma between
    street and city) into ('177 Gateway Blvd', 'Statesboro') using common
    street-suffix words as the boundary."""
    tokens = prefix.split()
    suffix_idx = None
    for i, tok in enumerate(tokens):
        if tok.strip(",.").lower() in STREET_SUFFIXES:
            suffix_idx = i
    if suffix_idx is not None and suffix_idx < len(tokens) - 1:
        return " ".join(tokens[:suffix_idx + 1]), " ".join(tokens[suffix_idx + 1:])
    if len(tokens) > 1:
        # No recognizable street suffix — fall back to treating the last
        # word as the city.
        return " ".join(tokens[:-1]), tokens[-1]
    return prefix, ""


def _parse_combined_address_line(line):
    """Try to parse a single line that packs address+city+state+zip(+country)
    together, e.g. '177 Gateway Blvd Statesboro, Georgia, 30458 USA'.
    Only fires when the prefix actually looks like it contains a street
    address (starts with a house number or has a street-suffix word) —
    otherwise a plain 'City, ST, ZIP' line would be misread as having no
    address at all."""
    m = _COMBINED_ADDR_RE.match(line)
    if not m:
        return None

    state_raw = m.group("state").strip()
    state_abbr = _normalize_state(state_raw)
    if not state_abbr:
        return None  # not actually a recognizable state/province — bail

    prefix = m.group("prefix").strip().rstrip(",")
    tokens = prefix.split()
    has_suffix = any(t.strip(",.").lower() in STREET_SUFFIXES for t in tokens)
    starts_with_number = bool(tokens) and tokens[0][0].isdigit()
    if len(tokens) <= 1 or not (has_suffix or starts_with_number):
        return None  # looks like a bare city name, not a combined line

    zip_val = _normalize_zip(m.group("zip").strip())
    is_canadian_zip = bool(re.match(r"^[A-Z0-9]{3} [A-Z0-9]{3}$", zip_val))
    country = _clean(m.group("country") or ("Canada" if is_canadian_zip else "USA"))

    # prefix may itself contain a comma (e.g. "...Blvd, Statesboro") or not
    if "," in prefix:
        address, city = [p.strip() for p in prefix.rsplit(",", 1)]
    else:
        address, city = _split_address_city(prefix)

    return {
        "Address": _proper_case(address),
        "City": _proper_case(city),
        "State": state_abbr,
        "ZipCode": zip_val,
        "Country": country,
    }


NOTE_PHRASES = (
    "will deliver", "del by", "deliver by", "attn", "c/o",
    "call before", "call ahead", "please call", "delivery instructions",
    "contact", "contact:",
)


# Shipping/handling instructions that sometimes sit inside the address block,
# e.g. "***SKID ORDERS SHIP DAYTON FRT COL****".
NOTE_REGEXES = (
    re.compile(r"\*{2,}"),
    re.compile(r"\bfrt\b", re.IGNORECASE),
    re.compile(r"\bfreight\b", re.IGNORECASE),
    re.compile(r"\bskid", re.IGNORECASE),
    re.compile(r"\bship\b", re.IGNORECASE),
    re.compile(r"\binvoice\b", re.IGNORECASE),
    re.compile(r"\b(pack|packing)\s*slip\b", re.IGNORECASE),
)


def _is_note_line(line):
    """True if a line reads like a delivery/shipping instruction rather than
    part of an address or a company name, e.g. 'DEL BY JC' or
    '***SKID ORDERS SHIP DAYTON FRT COL****'."""
    low = line.strip().lower()
    if any(phrase in low for phrase in NOTE_PHRASES):
        return True
    return any(rx.search(line) for rx in NOTE_REGEXES)


COMPANY_WORDS = {
    "inc", "llc", "ltd", "corp", "corporation", "co", "company", "mfg",
    "manufacturing", "industries", "incorporated", "lp", "llp", "gmbh",
}


def _looks_like_company(line):
    """True if a line reads like a company name (ends in Inc, LLC, Corp,
    Mfg, etc.), e.g. 'Aisin USA Mfg., Inc.'."""
    tokens = [t.strip(",.").lower() for t in line.split()]
    return bool(tokens) and tokens[-1] in COMPANY_WORDS


def _is_address_like(line):
    """True if a line looks like it's actually part of a street address
    (starts with a house number, has a street-suffix word, or is a PO Box)
    rather than a delivery note/instruction."""
    line = line.strip()
    if not line:
        return False
    if re.match(r"^p\.?\s*o\.?\s*box\b", line, re.IGNORECASE):
        return True
    if line[0].isdigit():
        return True
    tokens = line.split()
    return any(t.strip(",.").lower() in STREET_SUFFIXES for t in tokens)


def _dedupe_consecutive_lines(lines):
    """Collapse immediately-repeated identical lines, e.g. a delivery note
    that's printed twice in a row in the source PDF."""
    out = []
    for l in lines:
        if out and out[-1].strip().lower() == l.strip().lower():
            continue
        out.append(l)
    return out


def _strip_leading_notes(lines):
    """Drop leading lines that appear before the real address ONLY when
    we're confident they're a note — either an exact repeat of another
    line (e.g. 'JIM COX WILL DELIVER' printed twice) or a line matching a
    known note phrase ('will deliver', 'del by', 'attn', 'c/o', etc.).
    Anything else is left alone, even if it doesn't look like the start
    of a standard address — better to leave an unrecognized line in
    Address than to silently drop real address content we don't
    recognize the shape of."""
    first_addr_idx = next((i for i, l in enumerate(lines) if _is_address_like(l)), None)
    if first_addr_idx is None or first_addr_idx == 0:
        return lines

    leading = lines[:first_addr_idx]
    rest_lower = [l.strip().lower() for l in lines[first_addr_idx:]]

    kept_leading = []
    for l in leading:
        if l.lower().startswith("attn"):
            kept_leading.append(l)  # always keep Attn: lines
        elif _is_note_line(l):
            continue  # known note phrase — drop
        elif _looks_like_company(l):
            continue  # a second company-name line, not part of the street address
        elif l.strip().lower() in rest_lower:
            continue  # exact duplicate of a later line — drop
        else:
            kept_leading.append(l)  # unrecognized — keep, don't risk data loss

    return kept_leading + lines[first_addr_idx:]


def _norm_name(text):
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", text.lower())).strip()


def _name_similarity(a, b):
    """0..1 similarity between two company names (ignores case/punctuation;
    treats one name containing the other as a near-exact match)."""
    a, b = _norm_name(a), _norm_name(b)
    if not a or not b:
        return 0.0
    shorter, longer = sorted((a, b), key=len)
    if len(shorter) >= 6 and shorter in longer:
        return 0.95
    return SequenceMatcher(None, a, b).ratio()


def _best_company_match(lines, sold_company, threshold=0.75):
    """Index of the Ship To line that best resembles the Sold To company
    name, or None if nothing resembles it. Emails, notes, Attn lines and
    anything that looks like an address are never candidates."""
    if not sold_company:
        return None
    best_idx, best_score = None, 0.0
    for i, l in enumerate(lines):
        if (_is_email_line(l) or _is_note_line(l) or _is_address_like(l)
                or l.lower().startswith("attn") or CITY_STATE_ZIP_RE.match(l)):
            continue
        score = _name_similarity(l, sold_company)
        if score > best_score:
            best_idx, best_score = i, score
    return best_idx if best_score >= threshold else None


def _parse_address_lines(lines, sold_company=None):
    """Company name is the first line that isn't an email address (order
    of company/email isn't always consistent between quotes). Remaining
    non-email lines: optional Attn:, address line(s), 'City, ST ZIP' line,
    optional country line — OR a single combined line packing all of the
    above together."""
    result = {"Company": "", "Address": "", "City": "", "State": "", "ZipCode": "", "Country": "", "ContactEmail": ""}
    lines = [l for l in lines if l]
    if not lines:
        return result

    # Collect any email addresses in the block (e.g. 'EMAIL: ap@x.com') —
    # they go to ContactEmail, not into Company/Address.
    emails = []

    def _add_email(e):
        if e.lower() not in [x.lower() for x in emails]:
            emails.append(e)

    cleaned_lines = []
    for l in lines:
        pure = _extract_emails(l)
        if pure:  # the whole line is just email address(es)
            for e in pure:
                _add_email(e)
            cleaned_lines.append(l)
            continue
        found = EMAIL_FIND_RE.findall(l)
        if not found:
            cleaned_lines.append(l)
            continue
        # An email mixed with other text, e.g.
        # "Theresa.leiter@penske.com <-EMAIL INVOICE & CC SLIP".
        # The email goes to ContactEmail. Whatever is left of the line is
        # kept only if it looks like part of an address; otherwise it's an
        # instruction and is dropped.
        for e in found:
            _add_email(e)
        leftover = _clean(EMAIL_FIND_RE.sub(" ", l)).strip(" ;,:-<>")
        if leftover and _is_address_like(leftover):
            cleaned_lines.append(leftover)
    lines = cleaned_lines
    if not lines:
        result["ContactEmail"] = "; ".join(emails)
        return result
    result["ContactEmail"] = "; ".join(emails)

    company_idx = next((i for i, l in enumerate(lines) if not _is_email_line(l)), None)
    if company_idx is None:
        # every line is just an email: it goes to ContactEmail (collected
        # above), and there's no company name to take from Ship To
        result["Company"] = ""
        rest = []
    else:
        # If a Ship To line resembles the Sold To company name, that's the
        # company (e.g. Ship To lists "Aisin Manufactuing" then
        # "Aisin USA Mfg., Inc." and Sold To is "Aisin USA Mfg., Inc.").
        # Name lines above it are variants of the name, not address.
        match_idx = _best_company_match(lines, sold_company)
        if match_idx is not None:
            result["Company"] = lines[match_idx]
            rest = lines[match_idx + 1:]
        else:
            result["Company"] = lines[company_idx]
            rest = lines[:company_idx] + lines[company_idx + 1:]

    # emails elsewhere in the block (e.g. a contact email) aren't part of
    # the address — drop them before building Address/City/State/Zip.
    rest = [l for l in rest if not _is_email_line(l)]

    # Collapse a duplicated delivery note, then drop any note lines sitting
    # in front of the real street-address line.
    rest = _dedupe_consecutive_lines(rest)
    rest = _strip_leading_notes(rest)

    # First, check whether any single line already packs the whole
    # address+city+state+zip(+country) together.
    for line in rest:
        combined = _parse_combined_address_line(line)
        if combined:
            result.update(combined)
            return result

    csz_idx = None
    csz_state = None
    for i, line in enumerate(rest):
        m = CITY_STATE_ZIP_RE.match(line)
        if m:
            state_abbr = _normalize_state(m.group("state"))
            if state_abbr:  # reject bogus "states" that aren't real names/codes
                csz_idx = i
                csz_state = state_abbr
                break

    if csz_idx is not None:
        m = CITY_STATE_ZIP_RE.match(rest[csz_idx])
        result["City"] = _proper_case(m.group("city").rstrip(","))
        result["State"] = csz_state
        result["ZipCode"] = _normalize_zip(m.group("zip"))

        addr_lines = [
            l for l in rest[:csz_idx]
            if not l.lower().startswith("attn")
            and not (_is_note_line(l) and not _is_address_like(l))
        ]
        result["Address"] = _proper_case(" ".join(addr_lines))

        if m.group("country"):
            result["Country"] = m.group("country").strip()
        elif csz_idx + 1 < len(rest):
            result["Country"] = rest[csz_idx + 1].strip()
        else:
            result["Country"] = "USA"
    else:
        # fallback: no clean city/state/zip match found
        addr_lines = [
            l for l in rest
            if not l.lower().startswith("attn")
            and not (_is_note_line(l) and not _is_address_like(l))
        ]
        result["Address"] = _proper_case(" ".join(addr_lines))

    return result


def _split_manufacturer(item_id):
    """Manufacturer name taken from the item number. item_id itself is never
    changed. Rules, in order:
      0. No digits anywhere ("MISC", "LABOR", "PARTS & MISC") -> the whole text.
      1. First word is MISC -> MISC.
      2. A space follows a first word with no hyphen ("MAKITA 136119-0",
         "LABOR DTWA190", "3M 048011-27747") -> that first word.
      3. Otherwise the leading letters of the first word, up to the first
         digit or hyphen ("CEM200N3X19D-G" -> CEM, "US-LT30B-11" -> US,
         "ECS16-M20" -> ECS, "EABC32-410 ELINK" -> EABC, "LABOR" -> LABOR),
         but only if there are at least 2 of them. Items starting with a
         digit ("066910", "1116D") and single-letter starts ("B71354D",
         "P070555") stay blank."""
    item_id = item_id.strip()
    parts = item_id.split(None, 1)
    if not parts:
        return ""
    first = parts[0]
    # No digits anywhere ("MISC", "LABOR", "PARTS & MISC", "SHOP SUPPLIES"):
    # it's a placeholder item, so the whole text is the manufacturer name.
    if len(item_id) >= 2 and any(c.isalpha() for c in item_id) and not any(c.isdigit() for c in item_id):
        return item_id
    if first.upper() == "MISC":
        return first
    if len(parts) == 2 and "-" not in first and any(c.isalpha() for c in first):
        return first
    m = re.match(r"[A-Za-z]+", first)
    if m and len(m.group()) >= 2:
        return m.group()
    return ""


def _extract_line_items(page):
    """Find the item table's data row (a single tall, multi-line-wrapped
    row holding all line items) to get true column x-boundaries, then
    cluster all words inside it into rows anchored on the Item Number
    column (which never wraps across lines)."""
    words = _dedupe_words(page.extract_words())

    def word(text):
        return next((w for w in words if w["text"] == text), None)

    qty_lbl = word("Qty.")
    desc_lbl = word("Description")
    end_word = next((w for w in words if w["text"] in ("Comments:", "Tax")), None)
    y_header = qty_lbl["top"] if qty_lbl else 0
    y_bottom = end_word["top"] if end_word else page.height

    # Find the data row: the tallest row (>=6 cells) that starts below the
    # column headers and ends at/above the Comments/Tax Summary section.
    best_row = None
    best_height = -1
    for t in page.find_tables():
        for row in t.rows:
            cells = [c for c in row.cells if c is not None]
            if len(cells) < 5:
                continue
            top, bottom = row.bbox[1], row.bbox[3]
            if top < y_header - 5 or top > y_bottom:
                continue
            height = bottom - top
            if height > best_height:
                best_height = height
                best_row = row

    if best_row is None:
        return []

    cells = [c for c in best_row.cells if c is not None]
    cells.sort(key=lambda c: c[0])  # sort by x0
    # Expect: qty, item_number, cust_item_number, description(+span), unit_price, ext_price
    if len(cells) < 5:
        return []

    qty_x = cells[0]
    itemnum_x = cells[1]
    desc_x = cells[3] if len(cells) >= 6 else cells[2]
    unit_x = cells[-2]
    ext_x = cells[-1]

    col_bounds = {
        "qty": (qty_x[0], qty_x[2]),
        "item_number": (itemnum_x[0], itemnum_x[2]),
        "description": (desc_x[0], unit_x[0]),
        "unit_price": (unit_x[0], unit_x[2]),
        "ext_price": (ext_x[0], ext_x[2] + 20),
    }

    def col_of(w):
        for name, (a, b) in col_bounds.items():
            if a - 1 <= w["x0"] < b + 1:
                return name
        return None

    row_top, row_bottom = best_row.bbox[1], best_row.bbox[3]
    body_words = [
        w for w in words
        if row_top - 1 <= w["top"] < row_bottom + 1
    ]

    anchor_words = [w for w in body_words if col_of(w) == "item_number"]
    if not anchor_words:
        return []

    # Adaptive row tolerance: base it on the actual font height in this
    # table rather than a fixed pixel value, so tightly-spaced rows (small
    # font) don't get merged and loosely-spaced rows (large font) don't
    # get split.
    heights = [w["height"] for w in anchor_words if w.get("height")]
    tol = max(2.0, min(4.5, (sorted(heights)[len(heights) // 2] / 2))) if heights else 3

    anchor_rows = _cluster_rows(anchor_words, tol=tol)
    anchor_tops = sorted(r["top"] for r in anchor_rows)
    if not anchor_tops:
        return []

    def row_index_for(top_val):
        idx = 0
        for i, t in enumerate(anchor_tops):
            if top_val >= t - tol:
                idx = i
        return idx

    rows_data = defaultdict(lambda: defaultdict(list))
    for w in body_words:
        c = col_of(w)
        if c is None:
            continue
        ri = row_index_for(w["top"])
        rows_data[ri][c].append(w)

    items = []
    for ri in sorted(rows_data):
        row = {}
        for c, ws in rows_data[ri].items():
            ws_sorted = sorted(ws, key=lambda w: (w["top"], w["x0"]))
            row[c] = " ".join(w["text"] for w in ws_sorted).strip()
        qty = row.get("qty", "").strip()
        # accepts 5, 2.5, 1,000 and 12,345.50
        if not re.match(r"^(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$", qty):
            continue  # skip stray/duplicate header rows
        items.append({
            "item_id": _clean(row.get("item_number", "")),
            "manufacturer_Name": _split_manufacturer(_clean(row.get("item_number", ""))),
            "item_desc": _clean(row.get("description", "")),
            "Quantity": _clean(qty),
            "Unit Price": _clean(row.get("unit_price", "")),
            "TotalSales": _clean(row.get("ext_price", "")),
        })
    return items


NON_NAME_WORDS = {
    "already", "your", "facility", "spare", "stock", "order", "quote",
    "pending", "dept", "department", "service", "services", "supply",
    "tools", "tool", "equipment", "sales", "parts", "industrial", "america",
    "usa", "per", "for", "the", "of", "in", "at", "on", "to", "by", "with",
    "no", "not", "na", "n/a", "tbd", "none", "see", "call", "email", "phone",
}


def _looks_like_person_name(reference, company=""):
    """Heuristic: does the Reference field look like a person's name?
    Phrases ("MO ALREADY IN YOUR FACI"), company names ("Tsugami America"),
    and anything with digits or more than three words do not."""
    ref = _clean(reference.split("/")[0])
    tokens = ref.split()
    if not tokens:
        return True
    if len(tokens) > 3:
        return False
    for t in tokens:
        if not re.match(r"^[A-Za-z][A-Za-z.'\-]*$", t):
            return False
        w = t.strip(".,'\"").lower()
        if w in COMPANY_WORDS or w in NON_NAME_WORDS:
            return False
    if company and _name_similarity(ref, company) >= 0.8:
        return False
    return True


def _review_flags(reference_raw, company, address, city, state, zip_code, has_items):
    """Things a formatter should double-check, as (column, message) pairs."""
    flags = []

    if reference_raw:
        if not _looks_like_person_name(reference_raw, company):
            msg = (f'Reference on the PDF is "{reference_raw}", which does not look like '
                   "a person's name. Please verify FirstName and LastName.")
            flags += [("FirstName", msg), ("LastName", msg)]
        elif "/" in reference_raw:
            msg = (f'Reference lists several names ("{reference_raw}"). '
                   "Only the first was used.")
            flags += [("FirstName", msg), ("LastName", msg)]

    if company and _is_note_line(company):
        flags.append(("Company", f'Company reads like a delivery note ("{company}"); '
                                 "no company name was found in Ship To. Please verify."))

    for col, val in (("Company", company), ("Address", address), ("City", city), ("State", state), ("ZipCode", zip_code)):
        if not val:
            flags.append((col, "Not found in the Ship To box. Please verify."))

    if address and not (address[0].isdigit() or re.match(r"^p\.?\s*o\.?\s*box", address, re.IGNORECASE)):
        flags.append(("Address", "Address does not start with a street number; it may "
                                 "contain extra text. Please verify."))

    if not has_items:
        flags.append(("item_id", "No line items were found on this PDF. Please check it manually."))

    return flags


def build_workbook(rows):
    """Build the combined Excel file (all 57 columns). Auto-filled column
    headers are yellow; any cell flagged for review gets an orange fill and a
    cell comment explaining what to check."""
    import io
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Combined"
    yellow = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")
    orange = PatternFill(start_color="FFF8CBAD", end_color="FFF8CBAD", fill_type="solid")

    for col_idx, col_name in enumerate(ALL_COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        if col_name in HIGHLIGHT_COLUMNS:
            cell.fill = yellow
        ws.column_dimensions[get_column_letter(col_idx)].width = max(12, min(35, len(col_name) + 2))

    for row_idx, row in enumerate(rows, start=2):
        for col_idx, col_name in enumerate(ALL_COLUMNS, start=1):
            ws.cell(row=row_idx, column=col_idx, value=row.get(col_name, ""))
        by_col = {}
        for col, msg in row.get("_review", []):
            msgs = by_col.setdefault(col, [])
            if msg not in msgs:
                msgs.append(msg)
        for col, msgs in by_col.items():
            cell = ws.cell(row=row_idx, column=ALL_COLUMNS.index(col) + 1)
            cell.fill = orange
            comment = Comment("\n".join(msgs), "Quote Parser")
            comment.width, comment.height = 320, 110
            cell.comment = comment

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def build_pdf_zip(pdf_files):
    """Zip the source PDFs. pdf_files is a list of (name, bytes) pairs; names
    are the same ones written to the Excel file's PDF column. If two files
    share a name, a _2, _3, ... suffix is added so none are overwritten."""
    import io
    import zipfile

    buffer = io.BytesIO()
    used = set()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in pdf_files:
            final, n = name, 2
            while final.lower() in used:
                stem, dot, ext = name.rpartition(".")
                final = f"{stem}_{n}{dot}{ext}" if dot else f"{name}_{n}"
                n += 1
            used.add(final.lower())
            zf.writestr(final, data)
    buffer.seek(0)
    return buffer


def parse_pdf(file_bytes, filename):
    """Parse a single Alcorn quotation PDF (bytes) into a list of row dicts
    (one per line item), each shaped as a full ALL_COLUMNS record. Header
    fields (customer, ship-to, etc.) are read from page 1; line items are
    read from every page, since a long quote can spill onto page 2+."""
    rows = []
    with pdfplumber.open(file_bytes) as pdf:
        first_page = pdf.pages[0]
        header = _extract_header_fields(first_page)
        sold_to, ship_to = _extract_address_blocks(first_page)

        items = []
        for page in pdf.pages:
            items.extend(_extract_line_items(page))

        reference = _clean(header.get("Reference", ""))
        reference_raw = reference
        first_name, last_name = "", ""
        if reference:
            # If the Reference lists several people ("Jake Follmar/Chris
            # Ratcliffe"), use only the first one.
            reference = _clean(reference.split("/")[0])
            parts = reference.split()
            first_name = parts[0]
            last_name = " ".join(parts[1:]) if len(parts) > 1 else ""

        quote_number = _clean(header.get("QuoteNumber", ""))
        # QuoteDate comes from the top-right "Date" field (falls back to the
        # Order Date field if the top-right one wasn't found).
        top_date = _clean(header.get("TopDate", "") or header.get("OrderDate", ""))

        brand_first_word = BRAND.split()[0] if BRAND else ""
        date_compact = _date_to_compact(top_date)
        pdf_name = "_".join(p for p in [brand_first_word, quote_number, date_compact] if p) + ".pdf"

        base = {c: "" for c in ALL_COLUMNS}
        base.update({
            "ReferralManagerCode": _clean(header.get("ReferralManagerCode", "")),
            "Brand": BRAND,
            "QuoteNumber": quote_number,
            "QuoteDate": _date_to_mdy(top_date),
            "Customer Number/ID": _clean(header.get("Customer Number/ID", "")),
            "Company": _clean(ship_to.get("Company", "")),
            "Address": _clean(ship_to.get("Address", "")),
            "City": _clean(ship_to.get("City", "")),
            "State": _clean(ship_to.get("State", "")),
            "ZipCode": _clean(ship_to.get("ZipCode", "")),
            "Country": _clean(ship_to.get("Country", "USA")) or "USA",
            "FirstName": _clean(first_name),
            "LastName": _clean(last_name),
            "ContactEmail": _clean(ship_to.get("ContactEmail", "")),
            "PDF": pdf_name,
        })

        flags = _review_flags(
            reference_raw, base["Company"], base["Address"], base["City"],
            base["State"], base["ZipCode"], bool(items),
        )

        if not items:
            row = dict(base)
            row["_review"] = list(flags)
            rows.append(row)
        else:
            for item in items:
                row = dict(base)
                row.update(item)
                row["_review"] = list(flags)
                rows.append(row)

    return rows
