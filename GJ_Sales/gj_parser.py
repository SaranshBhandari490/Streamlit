"""
Grissinger Johnson Sales (GJ) quote parser.

Reads Outlook .msg emails, finds the quote PDF attached to each one, and builds
rows for the GJ Excel template (52 columns, 24 highlighted).

Rules (agreed with the user):
  * Only emails sent by an enabled GJ sender are processed (ENABLED_SENDERS,
    currently Erik Black). Every other email is skipped with a note.
  * ReferralEmail / Company / Distiributor: company + city from the PDF's
    "QUOTE FOR" block, looked up in the accounts CSV ("Van Meter Inc." +
    "Cottage Grove" -> "Van Meter Cottage Grove"). No match -> blank + warning.
  * Brand: always "Grissinger Johnson Sales".
  * ReceivedDateTime and QuoteDate: "PREPARED ON" date in the PDF, shown DD-MM-YYYY.
  * QuoteNumber: "QUOTE #" in the PDF (top right).
  * Address, City, State, ZipCode, ContactPhone: the contact's email signature,
    copied as printed. Country: USA when the state is a US state.
  * ContactName / ContactEmail: the first "To" recipient outside gjsales.com.
  * part Number / item_desc: the "PART: description" line under each item.
  * Quantity, UnitPrice (Net Price), TotalSales (Net Total): the item line.
  * Principal: manufacturer name at the top left of the PDF.
  * inside_sales_email: the sender of the email.
  * PDF: "Grissinger Johnson Sales_<QuoteNumber>.pdf" (also used in the ZIP).
  * PhoneResearched, QuoteExpiryDate and all non-highlighted columns: blank.
"""
from __future__ import annotations

import csv
import io
import logging
import re
import struct
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from html import unescape

import pdfplumber

PARSER_VERSION = "1.3"

logging.getLogger("pdfminer").setLevel(logging.ERROR)

BRAND = "Grissinger Johnson Sales"

# GJ senders whose quote emails are processed. Add one line per person when asked.
# key: sender email address (lowercase), value: name (for display only)
ENABLED_SENDERS = {
    "eblack@gjsales.com": "Erik Black",
}
INTERNAL_DOMAIN = "@gjsales.com"   # internal GJ recipients are never the customer contact

TEMPLATE_HEADERS = [
    "ReferralEmail", "rep_id", "Brand", "ReceivedDateTime", "QuoteDate",
    "QuoteExpiryDate", "QuoteNumber", "Company", "Address", "City", "State",
    "ZipCode", "Country", "ContactName", "ContactEmail", "ContactPhone",
    "PhoneResearched", "part Number", "item_desc", "Quantity", "UnitPrice",
    "TotalSales", "PDF", "WebAddress", "DUNS", "SIC", "NAICS", "noOfEmployees",
    "ParentName", "LineOfBusiness", "LinkedinProfile", "Principal",
    "Distiributor", "OEM", "CM", "DemoQuote", "linkedin_title", "linkedin_city",
    "linkedin_state", "linkedin_country", "month_of_joining", "about_experience",
    "about_me", "college_1", "college_1_degree", "college_1_start",
    "college_1_end", "college_2", "college_2_degree", "college_2_start",
    "college_2_end", "inside_sales_email",
]

# Highlighted (yellow) headers in the client's template.
HIGHLIGHTED = [
    "ReferralEmail", "Brand", "ReceivedDateTime", "QuoteDate", "QuoteNumber",
    "Company", "Address", "City", "State", "ZipCode", "Country", "ContactName",
    "ContactEmail", "ContactPhone", "PhoneResearched", "part Number",
    "item_desc", "Quantity", "UnitPrice", "TotalSales", "PDF", "Principal",
    "Distiributor", "inside_sales_email",
]

DATE_COLUMNS = ["ReceivedDateTime", "QuoteDate"]

US_STATES = {
    "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "DC", "FL", "GA", "HI", "ID",
    "IL", "IN", "IA", "KS", "KY", "LA", "ME", "MD", "MA", "MI", "MN", "MS", "MO",
    "MT", "NE", "NV", "NH", "NJ", "NM", "NY", "NC", "ND", "OH", "OK", "OR", "PA",
    "RI", "SC", "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV", "WI", "WY", "PR",
}
US_STATE_NAMES = {
    "alabama", "alaska", "arizona", "arkansas", "california", "colorado",
    "connecticut", "delaware", "florida", "georgia", "hawaii", "idaho",
    "illinois", "indiana", "iowa", "kansas", "kentucky", "louisiana", "maine",
    "maryland", "massachusetts", "michigan", "minnesota", "mississippi",
    "missouri", "montana", "nebraska", "nevada", "new hampshire", "new jersey",
    "new mexico", "new york", "north carolina", "north dakota", "ohio",
    "oklahoma", "oregon", "pennsylvania", "rhode island", "south carolina",
    "south dakota", "tennessee", "texas", "utah", "vermont", "virginia",
    "washington", "west virginia", "wisconsin", "wyoming",
    "district of columbia", "puerto rico",
}


# ---------------------------------------------------------------------------
# Outlook .msg reader (OLE compound file). Built in so no extra package is
# needed; .msg files are OLE containers holding MAPI property streams.
# ---------------------------------------------------------------------------
class _OLE:
    END = 0xFFFFFFFA

    def __init__(self, data: bytes):
        if data[:8] != bytes.fromhex("D0CF11E0A1B11AE1"):
            raise ValueError("not an Outlook .msg file")
        self.d = data
        h = data[:512]
        self.ss = 1 << struct.unpack_from("<H", h, 30)[0]
        self.mss = 1 << struct.unpack_from("<H", h, 32)[0]
        nfat = struct.unpack_from("<I", h, 44)[0]
        dir_start = struct.unpack_from("<I", h, 48)[0]
        self.cutoff = struct.unpack_from("<I", h, 56)[0]
        minifat_start = struct.unpack_from("<I", h, 60)[0]
        difat_start, ndifat = struct.unpack_from("<II", h, 68)
        difat = list(struct.unpack_from("<109I", h, 76))
        n_per = self.ss // 4
        s = difat_start
        for _ in range(ndifat):
            if s >= self.END:
                break
            vals = struct.unpack("<%dI" % n_per, self._sector(s))
            difat += vals[:-1]
            s = vals[-1]
        self.fat = []
        for s in difat[:nfat]:
            self.fat += struct.unpack("<%dI" % n_per, self._sector(s))
        dirdata = self._chain(dir_start)
        self.entries = []
        for i in range(len(dirdata) // 128):
            e = dirdata[i * 128:(i + 1) * 128]
            nl = struct.unpack_from("<H", e, 64)[0]
            self.entries.append({
                "name": e[:max(nl - 2, 0)].decode("utf-16-le", "replace"),
                "type": e[66],
                "left": struct.unpack_from("<I", e, 68)[0],
                "right": struct.unpack_from("<I", e, 72)[0],
                "child": struct.unpack_from("<I", e, 76)[0],
                "start": struct.unpack_from("<I", e, 116)[0],
                "size": struct.unpack_from("<Q", e, 120)[0] & 0xFFFFFFFF,
            })
        root = self.entries[0]
        self.mini = self._chain(root["start"])[:root["size"]] if root["start"] < self.END else b""
        self.minifat = []
        if minifat_start < self.END:
            mf = self._chain(minifat_start)
            self.minifat = list(struct.unpack("<%dI" % (len(mf) // 4), mf))

    def _sector(self, i):
        o = (i + 1) * self.ss
        return self.d[o:o + self.ss]

    def _chain(self, s):
        out, n = [], 0
        while s < self.END and n <= len(self.fat):
            out.append(self._sector(s))
            s = self.fat[s]
            n += 1
        return b"".join(out)

    def read(self, idx):
        e = self.entries[idx]
        if e["size"] < self.cutoff:
            out, s, n = [], e["start"], 0
            while s < self.END and n <= len(self.minifat):
                o = s * self.mss
                out.append(self.mini[o:o + self.mss])
                s = self.minifat[s]
                n += 1
            return b"".join(out)[:e["size"]]
        return self._chain(e["start"])[:e["size"]]

    def children(self, idx=0):
        """name -> entry index for the direct children of a storage."""
        res, stack = {}, [self.entries[idx]["child"]]
        while stack:
            i = stack.pop()
            if i == 0xFFFFFFFF or i >= len(self.entries):
                continue
            e = self.entries[i]
            res[e["name"]] = i
            stack += [e["left"], e["right"]]
        return res


def _props(ole, storage_idx, header_len):
    """Fixed-size MAPI properties (e.g. recipient type) from __properties_version1.0."""
    kids = ole.children(storage_idx)
    i = kids.get("__properties_version1.0")
    if i is None:
        return {}
    data = ole.read(i)[header_len:]
    out = {}
    for k in range(len(data) // 16):
        tag, _flags = struct.unpack_from("<II", data, k * 16)
        out[tag] = data[k * 16 + 8:k * 16 + 16]
    return out


def _string(ole, kids, prop):
    """Read a string property (unicode 001F, falling back to ANSI 001E)."""
    i = kids.get("__substg1.0_%s001F" % prop)
    if i is not None:
        return ole.read(i).decode("utf-16-le", "replace").rstrip("\x00").strip()
    i = kids.get("__substg1.0_%s001E" % prop)
    if i is not None:
        return ole.read(i).decode("cp1252", "replace").rstrip("\x00").strip()
    return ""


def _binary(ole, kids, prop):
    i = kids.get("__substg1.0_%s0102" % prop)
    return ole.read(i) if i is not None else b""


def _html_to_text(html: str) -> str:
    html = re.sub(r"(?is)<(script|style).*?</\1>", " ", html)
    html = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</h\d>", "\n", html)
    html = re.sub(r"<[^>]+>", " ", html)
    text = unescape(html)
    return "\n".join(re.sub(r"[ \t\xa0]+", " ", ln).strip() for ln in text.splitlines())


@dataclass
class MsgData:
    subject: str = ""
    sender_name: str = ""
    sender_email: str = ""
    to: list = field(default_factory=list)   # [(name, email)]
    body: str = ""
    attachments: list = field(default_factory=list)  # [(filename, bytes)]


def _smtp_from_headers(headers: str, label: str) -> str:
    m = re.search(r"(?im)^%s:\s*(.*(?:\r?\n[ \t].*)*)" % label, headers or "")
    if not m:
        return ""
    em = re.search(r"[\w.+'-]+@[\w-]+(?:\.[\w-]+)+", m.group(1))
    return em.group(0) if em else ""


def read_msg(data: bytes) -> MsgData:
    ole = _OLE(data)
    root = ole.children(0)
    msg = MsgData()
    msg.subject = _string(ole, root, "0037")
    headers = _string(ole, root, "007D")
    msg.sender_name = _string(ole, root, "0C1A") or _string(ole, root, "0042")
    sender = ""
    for prop in ("5D01", "0C1F", "5D02", "0065"):
        v = _string(ole, root, prop)
        if "@" in v:
            sender = v
            break
    msg.sender_email = (sender or _smtp_from_headers(headers, "From")).lower()

    # Recipients: keep only "To" (type 1).
    for name, idx in sorted(root.items()):
        if not name.startswith("__recip_version1.0_"):
            continue
        kids = ole.children(idx)
        rtype = _props(ole, idx, 8).get(0x0C150003)
        rtype = struct.unpack("<I", rtype[:4])[0] if rtype else 1
        if rtype != 1:
            continue
        email = ""
        for prop in ("39FE", "3003"):
            v = _string(ole, kids, prop)
            if "@" in v:
                email = v
                break
        msg.to.append((_string(ole, kids, "3001"), email.lower()))
    if not any(e for _, e in msg.to):
        hdr_to = _smtp_from_headers(headers, "To")
        if hdr_to:
            msg.to.append(("", hdr_to.lower()))

    body = _string(ole, root, "1000")
    if not body:
        html = _binary(ole, root, "1013") or _string(ole, root, "1013").encode()
        if html:
            body = _html_to_text(html.decode("utf-8", "replace"))
    msg.body = body.replace("\r\n", "\n")

    for name, idx in sorted(root.items()):
        if not name.startswith("__attach_version1.0_"):
            continue
        kids = ole.children(idx)
        fname = _string(ole, kids, "3707") or _string(ole, kids, "3704") or _string(ole, kids, "3001")
        data_i = kids.get("__substg1.0_37010102")
        if data_i is None:
            continue  # embedded message or OLE object: not a file attachment
        msg.attachments.append((fname, ole.read(data_i)))
    return msg


# ---------------------------------------------------------------------------
# Accounts lookup (ReferralEmail / Company / Distiributor)
# ---------------------------------------------------------------------------
_CORP_WORDS = {"inc", "llc", "co", "corp", "corporation", "company", "ltd", "the", "and"}
_CITY_ALIASES = {"mpls": "minneapolis", "saint": "st", "st": "st", "ft": "fort", "mt": "mount"}


def _norm_words(s: str):
    s = (s or "").lower().replace("&", " and ")
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    return [w for w in s.split() if w]


def _norm_city(s: str) -> str:
    return "".join(_CITY_ALIASES.get(w, w) for w in _norm_words(s))


def _brand_matches(prefix_words, company_words) -> bool:
    if not prefix_words:
        return False
    if company_words[:len(prefix_words)] == prefix_words:
        return True
    # "J H Larson" vs "JH Larson": compare without spaces
    joined = "".join(company_words)
    if joined.startswith("".join(prefix_words)) and len("".join(prefix_words)) >= 3:
        return True
    # Abbreviations: DSG = Dakota Supply Group, CED = Consolidated Electrical Distributors
    if len(prefix_words) == 1 and len(prefix_words[0]) >= 2 and prefix_words[0].isalpha():
        initials = "".join(w[0] for w in company_words if w not in _CORP_WORDS)
        if initials.startswith(prefix_words[0]):
            return True
    return False


def load_accounts(csv_bytes: bytes):
    for enc in ("utf-8-sig", "cp1252"):
        try:
            text = csv_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    rows = list(csv.reader(io.StringIO(text)))
    out = []
    for r in rows[1:] if rows and rows[0] and rows[0][0].strip().upper() == "ACCOUNT" else rows:
        if r and r[0].strip():
            out.append(r[0].strip())
    return out


def lookup_account(company: str, city: str, accounts):
    """Return (account, note). account is None when there is no match."""
    cw = _norm_words(company)
    city_n = _norm_city(city)
    if not cw:
        return None, "no company name in the PDF"
    city_literal = "".join(_norm_words(city))
    literal, exact, partial = [], [], []
    for acc in accounts:
        aw = _norm_words(acc)
        for k in range(1, len(aw)):
            prefix, city_part = aw[:k], aw[k:]
            cp = _norm_city(" ".join(city_part))
            if not cp or not city_n:
                continue
            if not _brand_matches(prefix, cw):
                continue
            if "".join(city_part) == city_literal:
                literal.append(acc)                       # "Minneapolis" == "Minneapolis"
            elif cp == city_n:
                exact.append(acc)                         # "MPLS" -> Minneapolis, "St." -> Saint
            elif len(cp) >= 5 and city_n.startswith(cp):  # "Grand Rap" -> Grand Rapids
                partial.append(acc)
    for found in (literal, exact, partial):
        uniq = list(dict.fromkeys(found))
        if len(uniq) == 1:
            return uniq[0], ""
        if len(uniq) > 1:
            return None, "more than one account matches: " + ", ".join(uniq)
    # Accounts listed without a city (ABB, TryStar, Cesco ...): company alone
    for acc in accounts:
        aw = _norm_words(acc)
        if aw and (cw[:len(aw)] == aw or "".join(cw).startswith("".join(aw)) and len("".join(aw)) >= 4):
            return acc, ""
    return None, f'"{company}" in {city or "(no city)"} is not in the accounts list'


# ---------------------------------------------------------------------------
# Signature (Address / City / State / ZipCode / ContactPhone)
# ---------------------------------------------------------------------------
_PHONE = r"(\+?1?[\s.\-]?\(?\d{3}\)?[\s.\-]?\d{3}[\s.\-]?\d{4})"


def _fmt_phone(raw: str) -> str:
    d = re.sub(r"\D", "", raw)
    if len(d) == 11 and d.startswith("1"):
        d = d[1:]
    return f"{d[:3]}-{d[3:6]}-{d[6:]}" if len(d) == 10 else raw.strip()


def _split_csz(seg: str):
    """'Cottage Grove, MN 55016' -> ('Cottage Grove', 'MN', '55016'), else None."""
    m = re.match(r"^(?P<pre>[A-Za-z].*?)\.?\s+(?P<zip>\d{5}(?:-\d{4})?)$", seg.strip())
    if not m:
        return None
    pre = m.group("pre").strip()
    candidates = []
    if "," in pre:
        city, state = [p.strip() for p in pre.rsplit(",", 1)]
        candidates.append((city, state))
    words = pre.replace(",", " ").split()
    for n in (1, 2):
        if len(words) > n:
            candidates.append((" ".join(words[:-n]), " ".join(words[-n:])))
    for city, state in candidates:
        st = state.rstrip(".")
        if city and (st.upper() in US_STATES and len(st) == 2 or st.lower() in US_STATE_NAMES):
            return city.rstrip(","), st, m.group("zip")
    return None


def _clean_sig_line(ln: str) -> str:
    ln = re.sub(r"<(?:tel|fax|mailto|https?):[^>]*>", " ", ln)   # "612-627-1301 <tel:...>"
    ln = re.sub(r"[​‌‍﻿]", "", ln)
    return re.sub(r"\s+", " ", ln).strip()


def _pieces(lines):
    """Signature text as a flat list of pieces: pipe-separated parts and lines.
    Lone '|' and ',' lines (Exclaimer-style signatures) are folded away."""
    out = []
    for ln in lines:
        ln = _clean_sig_line(ln)
        if not ln or ln == "|":
            continue
        if ln == ",":
            if out:
                out[-1] = out[-1] + ","
            continue
        out += [s.strip() for s in ln.split("|") if s.strip()]
    return out


def _find_address(lines):
    pcs = _pieces(lines)
    for k in (1, 2, 3):   # whole "City, ST 12345" first; then "Minneapolis," + "MN" + "55413" over lines
        for i in range(len(pcs) - k + 1):
            parts = _split_csz(re.sub(r"\s*,\s*", ", ", " ".join(pcs[i:i + k])).strip())
            if not parts or re.search(r"\d", parts[0]) or len(parts[0].split()) > 4:
                continue
            city, state, zipc = parts
            street = pcs[i - 1] if i > 0 and re.match(r"^\d+\s+\S", pcs[i - 1]) else ""
            return {"Address": street, "City": city, "State": state, "ZipCode": zipc}
    return None


def _find_phone(lines):
    text = "\n".join(_clean_sig_line(ln) for ln in lines)
    # 1) office numbers with a label
    for lab in [r"P\.", r"P:", r"Phone:?", r"Office:?", r"O\.", r"O:", r"Tel\.?:?", r"Direct:?", r"D\.", r"D:"]:
        m = re.search(r"(?<![A-Za-z])%s\s*%s" % (lab, _PHONE), text)
        if m:
            return _fmt_phone(m.group(1))
    # 2) a number with no label in front (not fax / mobile)
    for m in re.finditer(_PHONE, text):
        before = text[max(0, m.start() - 8):m.start()]
        if re.search(r"(?i)(?<![A-Za-z])(f|fax|m|mobile|cell|c)[.:]?\s*$", before):
            continue
        if len(re.sub(r"\D", "", m.group(1))) in (10, 11):
            return _fmt_phone(m.group(1))
    # 3) mobile
    for lab in [r"M\.", r"M:", r"M", r"Mobile:?", r"Cell:?", r"C\."]:
        m = re.search(r"(?<![A-Za-z])%s\s*%s" % (lab, _PHONE), text)
        if m:
            return _fmt_phone(m.group(1))
    return ""


_HDR = re.compile(r"(?i)^(from|sent|to|cc|bcc|subject|date|importance):")


def contact_block(body: str, contact_email: str):
    """Lines of the contact's own message: what follows 'From: ... <contact email>'
    in the quoted thread, up to the next 'From:' header."""
    lines = body.split("\n")
    if not contact_email:
        return []
    for i, ln in enumerate(lines):
        if ln.strip().lower().startswith("from:") and contact_email.lower() in ln.lower():
            j = i + 1
            while j < len(lines) and (_HDR.match(lines[j].strip()) or not lines[j].strip()):
                j += 1
            k = j
            while k < len(lines) and not lines[k].strip().lower().startswith("from:"):
                k += 1
            return lines[j:k]
    return []


def signoff_name(block_lines) -> str:
    """Name under 'Thanks,' / 'Regards,' in the contact's message ('Nate Lindholm')."""
    lines = [_clean_sig_line(ln) for ln in block_lines]
    lines = [ln for ln in lines if ln]
    for i, ln in enumerate(lines):
        if re.match(r"(?i)^(thanks|thank you|regards|best regards|best|cheers|sincerely|respectfully)\b[,!.]?\s*$", ln):
            nxt = lines[i + 1:i + 3]
            if nxt and re.match(r"^[A-Z][a-zA-Z'\-]+(?: [A-Z][a-zA-Z'\-]+){1,2}$", nxt[0]):
                return nxt[0]
            if len(nxt) == 2 and all(re.match(r"^[A-Z][a-zA-Z'\-]+$", x) for x in nxt):
                return f"{nxt[0]} {nxt[1]}"      # "Brett" / "Hagen" on two lines
    return ""


def parse_signature(body: str, contact_name: str, contact_email: str):
    """Address + phone from the contact's signature (their own message in the thread)."""
    result = {"Address": "", "City": "", "State": "", "ZipCode": "", "ContactPhone": ""}
    block = contact_block(body, contact_email)
    if block:
        addr = _find_address(block)
        if addr:
            result.update(addr)
            result["ContactPhone"] = _find_phone(block)
            return result
    # Fallback: lines near the contact's name / email anywhere in the email
    lines = [ln.strip() for ln in body.split("\n")]
    keys = [k for k in {contact_name.lower(), contact_email.lower()} if k]
    starts = [i for i, ln in enumerate(lines) if any(k in ln.lower() for k in keys)
              and not _HDR.match(ln)]
    for i in starts:
        window = lines[max(0, i - 1):i + 12]
        addr = _find_address(window)
        if addr:
            result.update(addr)
            result["ContactPhone"] = _find_phone(window)
            return result
    return result


# ---------------------------------------------------------------------------
# Quote PDF
# ---------------------------------------------------------------------------
_NUM = r"-?[\d,]+(?:\.\d+)?"
_ITEM = re.compile(r"^(?P<line>\d+)\s+(?P<label>.*?)\s+(?P<qty>%s)\s+(?P<uom>[A-Za-z]{1,6})\s+(?P<price>%s)\s+(?P<total>%s)$" % (_NUM, _NUM, _NUM))
_PART = re.compile(r"^(?P<part>[^\s:]+):\s*(?P<desc>.+)$")


def _num(s):
    if s is None or s == "":
        return None
    v = float(s.replace(",", ""))
    return int(v) if v == int(v) else round(v, 5)


def _date(s):
    for fmt in ("%m/%d/%Y", "%m-%d-%Y", "%m/%d/%y"):
        try:
            return datetime.strptime(s, fmt)
        except (TypeError, ValueError):
            pass
    return None


def _page_has_fonts(page) -> bool:
    """Quick check (no content parsing): does the page use any font, directly or in a form?"""
    from pdfminer.pdftypes import resolve1
    try:
        res = resolve1(page.page_obj.resources) or {}
        if resolve1(res.get("Font")):
            return True
        for xo in (resolve1(res.get("XObject")) or {}).values():
            xo = resolve1(xo)
            attrs = getattr(xo, "attrs", {}) or {}
            sub = resolve1(attrs.get("Resources")) or {}
            if resolve1(sub.get("Font")):
                return True
        return False
    except Exception:  # noqa: BLE001 - if unsure, read the page normally
        return True


def quote_pdf_text(pdf_bytes: bytes):
    """Full text if the PDF is a quote, else None.

    Page 1 decides, so large cutsheets / spec sheets are not read in full."""
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        if not pdf.pages:
            return None
        if not _page_has_fonts(pdf.pages[0]):
            return None  # drawing / scanned image: no text, so not a quote (and slow to read)
        first = pdf.pages[0].extract_text() or ""
        if not looks_like_quote(first):
            return None
        return "\n".join([first] + [(pg.extract_text() or "") for pg in pdf.pages[1:]])


def looks_like_quote(text: str) -> bool:
    return bool(re.search(r"QUOTE\s*#\s*:", text) and re.search(r"(?i)sales quote|net total", text))


def parse_quote_pdf(text: str):
    lines = [ln.strip() for ln in text.split("\n") if ln.strip()]
    q = {"warnings": [], "items": []}

    m = re.search(r"QUOTE\s*#\s*:\s*(\S+)", text)
    q["QuoteNumber"] = m.group(1) if m else ""
    m = re.search(r"PREPARED ON\s*:\s*(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})", text)
    q["PreparedOn"] = _date(m.group(1)) if m else None
    q["Principal"] = re.sub(r"\s*SALES QUOTE\s*$", "", lines[0]).strip() if lines else ""

    # QUOTE FOR block: "QUOTE <company>" then "FOR <street>", "<city>, <state> <zip>"
    q["QuoteForCompany"], q["QuoteForCity"] = "", ""
    for i, ln in enumerate(lines):
        mm = re.match(r"^QUOTE\s+(?!#|NAME|FOR\b)(.+)$", ln)
        if mm and not re.match(r"^QUOTE\s*#", ln):
            q["QuoteForCompany"] = mm.group(1).strip()
            for nxt in lines[i + 1:i + 7]:
                if nxt.startswith("Contact:") or nxt.startswith("INFORMATION"):
                    break
                cm = re.match(r"^(?:FOR\s+)?(.+?),\s*([A-Za-z .]+?)\s+(\d{5}(?:-\d{4})?|[A-Z]\d[A-Z]\s?\d[A-Z]\d)$", nxt)
                if cm:
                    q["QuoteForCity"] = cm.group(1).strip()
                    break
            break

    m = re.search(r"Net Total\s+(%s)\s*USD" % _NUM, text) or re.search(r"Net Total\s+(%s)" % _NUM, text)
    q["NetTotal"] = _num(m.group(1)) if m else None

    for i, ln in enumerate(lines):
        mm = _ITEM.match(ln)
        if not mm:
            continue
        part, desc = "", ""
        if i + 1 < len(lines):
            pm = _PART.match(lines[i + 1])
            if pm and not lines[i + 1].startswith(("Product Line", "http")):
                part, desc = pm.group("part"), pm.group("desc").strip()
        if not part:
            q["warnings"].append(f"line {mm.group('line')}: part number / description line not found")
        q["items"].append({
            "line": int(mm.group("line")),
            "part Number": part,
            "item_desc": desc,
            "Quantity": _num(mm.group("qty")),
            "UnitPrice": _num(mm.group("price")),
            "TotalSales": _num(mm.group("total")),
        })

    if not q["QuoteNumber"]:
        q["warnings"].append("Quote # not found")
    if not q["PreparedOn"]:
        q["warnings"].append("PREPARED ON date not found")
    if not q["items"]:
        q["warnings"].append("no line items found")
    if not q["QuoteForCompany"]:
        q["warnings"].append('"QUOTE FOR" company not found')
    if q["items"] and q["NetTotal"] is not None:
        s = round(sum(it["TotalSales"] or 0 for it in q["items"]), 2)
        if abs(s - q["NetTotal"]) > 0.01:
            q["warnings"].append(f"line items add up to {s:,.2f} but the PDF Net Total is {q['NetTotal']:,.2f} (an item may be missing)")
    return q


# ---------------------------------------------------------------------------
# Email -> rows
# ---------------------------------------------------------------------------
_COMPANYISH = re.compile(r"(?i)&|\b(inc|llc|corp|corporation|co|company|ltd|group|supply|electric|sales|buying|selling|solutions|services|industries|distribution)\b")


def _contact_name(display: str) -> str:
    """Outlook display name -> 'First Last'.
    'Helmbrecht, Kyle' -> 'Kyle Helmbrecht'; 'HAGEN Brett' -> 'Brett Hagen'.
    Company names and bare addresses give ''."""
    display = (display or "").strip().strip("'\"")
    if not display or "@" in display or _COMPANYISH.search(display):
        return ""
    if "," in display:
        last, first = [x.strip() for x in display.split(",", 1)]
        return f"{first} {last}".strip()
    w = display.split()
    if len(w) == 2 and len(w[0]) > 1 and w[0].isupper() and not w[1].isupper():
        return f"{w[1]} {w[0].title()}"
    return display


@dataclass
class EmailResult:
    filename: str
    rows: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    skipped: str = ""                  # reason when the email was not processed
    quote_pdfs: list = field(default_factory=list)  # [(zip name, bytes, original name)]


def pdf_name(quote_number: str) -> str:
    return f"{BRAND}_{quote_number}.pdf" if quote_number else ""


def parse_msg_bytes(filename: str, data: bytes, accounts) -> EmailResult:
    res = EmailResult(filename)
    try:
        msg = read_msg(data)
    except Exception as e:  # noqa: BLE001
        res.skipped = f"could not read the email ({e})"
        return res

    if msg.sender_email not in ENABLED_SENDERS:
        res.skipped = f"not an enabled sender (From: {msg.sender_email or msg.sender_name or 'unknown'})"
        return res

    # Customer contact = first "To" recipient outside GJ.
    contact = next(((n, e) for n, e in msg.to if e and not e.endswith(INTERNAL_DOMAIN)), None)
    if not contact:
        contact = ("", "")
        res.warnings.append("no customer in the email's To line; ContactName/ContactEmail left blank")
    c_display, c_email = contact
    c_name = _contact_name(c_display)
    if c_email and not c_name:
        # "To" is a company / shared mailbox: use the name the contact signed with
        c_name = signoff_name(contact_block(msg.body, c_email))
        if not c_name:
            res.warnings.append(f"no person's name for {c_email} (To shows \"{c_display}\"); ContactName left blank")
    if sum(1 for _, e in msg.to if e and not e.endswith(INTERNAL_DOMAIN)) > 1:
        res.warnings.append(f"several people in To; used the first one ({c_email})")

    sig = parse_signature(msg.body, c_name, c_email)
    if not sig["Address"] and not sig["City"]:
        res.warnings.append("contact's signature address not found in the email; Address/City/State/ZipCode left blank")
    if not sig["ContactPhone"]:
        res.warnings.append("contact's phone number not found in the signature")
    country = "USA" if (sig["State"].upper() in US_STATES or sig["State"].lower() in US_STATE_NAMES) else ""
    if not msg.sender_email:
        res.warnings.append("sender address could not be read; inside_sales_email left blank")

    pdfs = [(n, b) for n, b in msg.attachments if n.lower().endswith(".pdf") or b[:5] == b"%PDF-"]
    quotes = []
    for name, b in pdfs:
        try:
            text = quote_pdf_text(b)
        except Exception as e:  # noqa: BLE001
            res.warnings.append(f"could not read attached PDF {name} ({e})")
            continue
        if text is not None:
            quotes.append((name, b, parse_quote_pdf(text)))
    if not quotes:
        names = ", ".join(n for n, _ in msg.attachments) or "none"
        res.warnings.append(f"no quote PDF found in the email (attachments: {names})")
        return res

    for name, b, q in quotes:
        prefix = f"quote {q['QuoteNumber'] or name}: "
        res.warnings += [prefix + w for w in q["warnings"]]
        account, note = lookup_account(q["QuoteForCompany"], q["QuoteForCity"], accounts)
        if not account:
            res.warnings.append(prefix + "ReferralEmail/Company/Distiributor left blank: " + note)
        res.quote_pdfs.append((pdf_name(q["QuoteNumber"]) or name, b, name))
        for it in q["items"]:
            row = {h: None for h in TEMPLATE_HEADERS}
            row.update({
                "ReferralEmail": account,
                "Brand": BRAND,
                "ReceivedDateTime": q["PreparedOn"],
                "QuoteDate": q["PreparedOn"],
                "QuoteNumber": q["QuoteNumber"] or None,
                "Company": account,
                "Address": sig["Address"] or None,
                "City": sig["City"] or None,
                "State": sig["State"] or None,
                "ZipCode": sig["ZipCode"] or None,
                "Country": country or None,
                "ContactName": c_name or None,
                "ContactEmail": c_email or None,
                "ContactPhone": sig["ContactPhone"] or None,
                "part Number": it["part Number"] or None,
                "item_desc": it["item_desc"] or None,
                "Quantity": it["Quantity"],
                "UnitPrice": it["UnitPrice"],
                "TotalSales": it["TotalSales"],
                "PDF": pdf_name(q["QuoteNumber"]) or None,
                "Principal": q["Principal"] or None,
                "Distiributor": account,
                "inside_sales_email": msg.sender_email or None,
            })
            res.rows.append(row)
    return res


# ---------------------------------------------------------------------------
# Outputs
# ---------------------------------------------------------------------------
def build_excel(rows) -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    yellow = PatternFill("solid", fgColor="FFFFFF00")
    ws.append(TEMPLATE_HEADERS)
    for c, h in enumerate(TEMPLATE_HEADERS, 1):
        if h in HIGHLIGHTED:
            ws.cell(1, c).fill = yellow
    col = {h: i + 1 for i, h in enumerate(TEMPLATE_HEADERS)}
    for r, row in enumerate(rows, 2):
        for h in TEMPLATE_HEADERS:
            v = row.get(h)
            cell = ws.cell(r, col[h], v)
            if h in DATE_COLUMNS and v is not None:
                cell.number_format = r"dd\-mm\-yyyy"
            if h == "ZipCode":
                cell.number_format = "@"
                if v is not None:
                    cell.value = str(v)
    for h in TEMPLATE_HEADERS:
        letter = ws.cell(1, col[h]).column_letter
        ws.column_dimensions[letter].width = max(12, min(45, len(h) + 4))
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def rows_for_display(rows):
    """Rows with dates as DD-MM-YYYY text (for the preview table and CSV)."""
    out = []
    for row in rows:
        r = dict(row)
        for h in DATE_COLUMNS:
            if isinstance(r.get(h), datetime):
                r[h] = r[h].strftime("%d-%m-%Y")
        out.append(r)
    return out


def build_csv(rows) -> bytes:
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=TEMPLATE_HEADERS, lineterminator="\r\n")
    w.writeheader()
    for r in rows_for_display(rows):
        w.writerow({k: ("" if v is None else v) for k, v in r.items()})
    return buf.getvalue().encode("utf-8-sig")


def build_pdf_zip(results) -> bytes:
    buf = io.BytesIO()
    seen_bytes, used = set(), {}
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for res in results:
            for name, data, _orig in res.quote_pdfs:
                if data in seen_bytes:
                    continue  # same PDF uploaded twice: keep one copy
                seen_bytes.add(data)
                final = name
                if final in used:
                    used[final] += 1
                    stem = final[:-4] if final.lower().endswith(".pdf") else final
                    final = f"{stem} ({used[name]}).pdf"
                else:
                    used[final] = 1
                z.writestr(final, data)
    return buf.getvalue()
