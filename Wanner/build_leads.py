"""
build_leads_v2.py  -  Wanner lead extraction, rewritten around the signature block.
Reads every .msg file in a folder and writes leads_YYYY-MM-DD.xlsx (one sheet, one row per unique email).

Usage (Command Prompt):
    py build_leads_v2.py "C:\\path\\to\\Leads"
Needs:
    py -m pip install -r requirements.txt   (extract-msg openpyxl pillow pypdf reportlab beautifulsoup4)
"""
import difflib, glob, hashlib, io, os, re, sys
from datetime import date
import extract_msg



# ---------- carried rules (tested on the samples) ----------

# ---------- settings: change numbers here, nowhere else ----------
SCRIPT_VERSION = "3.6"
TEXT_ONLY_LIMIT = 1200     # no attachment: a comment up to this many characters is read in the sheet (no link)
FILE_TEXT_LIMIT = 1200     # one file or several images: a comment up to this long links straight to the file
BIG_TABLE_LINES = 20       # a table with this many short lines or more links to the mail
LEAD_SOURCE_1 = "Website"
LEAD_SOURCE_2 = "Web Enquiry"
DEFAULT_BRAND = "Hydra Cell"

DEFAULT_FOLDER = r"C:\Users\Saransh\Desktop\Leads Automation\Wanner\Leads"
WANNER_RE = re.compile(r"wanner|hydra-cell|kris schauer", re.I)
FROM_RE = re.compile(r"\s*(?:From|Von|De|Da|Od|Fr\u00e5n|Van|Fra)\s*:\s*(.*)", re.I)   # forward header label, any case, common languages
BANNER_LINE = re.compile(r"(Warning!|This email originated|Do not click|THINK BEFORE|Some people who|"
                         r"don.t often get email|You don.t often|Learn why|Learn About|Algunas pessoas|"
                         r"No suele|Einige Personen|Saiba por|Por qu|content is safe|if in doubt,? call the sender)", re.I)
DISCLAIMER = re.compile(r"(Registered at|NOTICE:|CONFIDENTIAL|Confidentiality Notice|disclaimer|privileged|"
                        r"intended (only )?for|intended recipient|If you (have )?received (this|the)|"
                        r"The information (contained|transmitted)|This e-?mail (and|communication|may|reflects|"
                        r"transmission|contains)|WARNING:|Please consider the environment|"
                        r"This email communication is|This e-mail and any attachments)", re.I)
_SUFFIXES = [
    # English-speaking
    "Inc", "Incorporated", "Corp", "Corporation", "Co", "Company", "LLC", "L.L.C", "LLP", "LP", "PLLC", "PC",
    "Ltd", "Limited", "LTD", "LIMITED", "PLC", "Plc", "Pty", "Pty Ltd", "Pvt", "Pvt Ltd", "Private Limited",
    "Pte", "Pte Ltd", "Sdn Bhd", "Sdn", "Bhd", "Berhad", "FZE", "FZC", "FZ-LLC", "WLL", "Trading LLC",
    # German / Austrian / Swiss
    "GmbH", "GMBH", "UG", "AG", "KG", "KGaA", "OHG", "GbR", "eG", "e.K",
    # French / Belgian / Swiss-French
    "SA", "SAS", "SASU", "SARL", "EURL", "SCI", "SNC", "SCA",
    # Spanish / Portuguese / Latin America
    "SL", "SLU", "SLL", "S.L.", "S.A.", "S.A", "S de RL", "S.A. de C.V.", "SA de CV", "SAPI", "SAPI de CV",
    "SRL", "S.R.L.", "Srl", "Ltda", "LTDA", "Lda", "EIRL", "S/A", "SpA", "S.p.A.", "Snc",
    # Dutch / Belgian
    "BV", "B.V.", "NV", "N.V.", "VOF", "CV",
    # Nordic / Baltic
    "AB", "Ab", "Oy", "Oyj", "AS", "ASA", "ApS", "A/S", "UAB", "SIA",
    # Central / Eastern Europe
    "Sp. z o.o.", "sp. z o.o.", "Sp.k.", "s.r.o.", "a.s.", "Kft", "Zrt", "Nyrt", "d.o.o.", "OOO", "ООО", "ZAO",
    # Turkey
    "A.Ş.", "A.S.", "Ltd. Şti.", "Ltd. Sti.", "San. ve Tic.",
    # Japan / Korea / China / Taiwan
    "K.K.", "KK", "Kabushiki Kaisha", "GK", "Co., Ltd.", "Co Ltd", "Corp.",
    # Middle East / Africa
    "(Pty) Ltd", "cc",
]
_CJK = ["有限公司", "股份有限公司", "有限责任公司", "株式会社", "合同会社"]
_parts = sorted((re.escape(s) for s in _SUFFIXES), key=len, reverse=True)
LEGAL = re.compile(r"(?<![A-Za-z])(Inc\.?|Co\.?|Corp\.?|Corporation|LLC|L\.L\.C\.?|Company|Limited|Ltd\.?|LTD\.?|PLC|Pty\.? Ltd\.?|Pvt\.? Ltd\.?|Pty\.?|Pvt\.?|GmbH|UG|AG|KG|OHG|SAS|S\.A\.S\.?|S\.A\. de C\.V\.?|SA de CV|S\.?A\.?|S\.?L\.?|Ltda\.?|Lda\.?|S de RL|SARL|S\.?r\.?l\.?|SRL|SpA|S\.p\.A\.?|Sp\.? ?z ?o\.? ?o\.?|BV|B\.V\.|Oy|AB|Kft\.?|JSC|TOO|LLP|FZCO|FZE|FZ-LLC|Sdn\.? Bhd\.?)(?![A-Za-z])", re.I)
GENERIC = re.compile(r"\b(Supply|Industrial|Industries|Technologies|Solutions|Group|Energy|Constructors|Trading|Services)\b")
TITLE = re.compile(r"Representative|Technician|Manager|Engineer|Sales|Director|President|Center|Site|Plant|Specialist|Advisor|Officer", re.I)
SKIP = re.compile(r"@|http|phone|fax|intended|confidential|e-mail|\d{3}[\s.\-]\d{3}", re.I)
FREE_MAIL = {"gmail.com", "icloud.com", "yahoo.com", "163.com", "outlook.com", "hotmail.com", "mail.com"}
SIGNOFF = re.compile(r"^(kind regards|best regards|warm regards|regards|thanks|thank you|many thanks|thanks in advance|sincerely|sincerely yours|yours truly|best|cheers|respectfully|mahalo|with regards|pozdrawiam|mit freundlichen|freundliche gr|viele gr|cordialement|cordialmente|atenciosamente|saludos|obrigado|obrigada)\b", re.I)
STREET = re.compile(r"\b(ave|avenue|st|street|rd|road|blvd|boulevard|dr|drive|pkwy|parkway|way|ln|lane|ct|court|"
                    r"hwy|highway|suite|ste|floor|plaza|route|pl|place|circle|oaks|ul|str|strasse|straße|weg|platz|gasse)\b", re.I)
CITY_STATE_ZIP = re.compile(r"([A-Za-z][A-Za-z .'\-]+?),?\s+([A-Za-z]{2})\.?[ ,]+(?:zip\s*code|zipcode|zip)?\s*:?\s*(\d{5}(?:-\d{4})?)\b", re.I)
CA_PC = re.compile(r"([A-Za-z][A-Za-z .'\-]+?),?\s+([A-Z]{2})\s+([A-Z]\d[A-Z]\s?\d[A-Z]\d)\b")
UK_PC = re.compile(r"([A-Za-z][A-Za-z .'\-]+?),?\s+([A-Z]{1,2}\d[A-Z\d]?\s*\d[A-Z]{2})\b")
ZIP_FIRST = re.compile(r"^(\d{2}-\d{3}|\d{4,6})\s+([A-Za-z\u00c0-\u017f][A-Za-z\u00c0-\u017f .'\-]+)$")
COUNTRIES = ["United States", "USA", "U.S.A.", "UK", "United Kingdom", "Mexico", "India", "China", "Germany",
             "Brazil", "Canada", "Vietnam", "UAE", "Kazakhstan", "Ireland", "Portugal", "South Africa", "Korea",
             "Malaysia", "Singapore", "Australia", "Saudi Arabia", "Japan", "Taiwan", "Italy", "France", "Spain",
             "Poland", "Colombia", "Netherlands", "Belgium", "Sweden", "Norway", "Denmark", "Finland", "Austria",
             "Switzerland", "Turkey", "Egypt", "Qatar", "Oman", "Kuwait", "Bahrain", "Nigeria", "Kenya", "Argentina",
             "Chile", "Peru", "Indonesia", "Thailand", "Philippines", "New Zealand", "Romania", "Czech Republic", "Hungary"]
SHIP_LABEL = re.compile(r"(ship(ping)?\s*(to|address)|ship-to|deliver(y)?\s*(to|address)|send (it |them |the \w+ )?to|both billing and shipping|use the following address|address is required)", re.I)
EMPTY_ADDR = {"address": "", "city": "", "state": "", "zip": "", "country": ""}
COUNTRY_NAMES = {"USA": "United States", "U.S.A.": "United States", "US": "United States",
                 "U.S.": "United States", "United States of America": "United States",
                 "UK": "United Kingdom", "U.K.": "United Kingdom", "Great Britain": "United Kingdom",
                 "UAE": "United Arab Emirates", "U.A.E.": "United Arab Emirates"}
WANNER_OWN_RE = re.compile(r"\bwanner\s+(engineering|international|pumps?|engineering\s+inc)\b", re.I)
PHONE_RE = re.compile(r"(?<![\w/\-])(\(?\+?\d[\d().\-\s]{6,}\d)(?![\w\-])")
FAX_RE = re.compile(r"\bfax\b|\bF\s*[:|]", re.I)
REQUEST_RE = re.compile(r"\b(quote|quotation|quotes|pricing|price|prices|lead time|availability|available|rfq|request for quote|offer|delivery|discontinued|replacement|replace|spare|spares|kit|seal kit|repair|rebuild|part no|part number|pn\b|model no|qty|quantity|how much|cost|purchase order|po\b|looking for|we need|i need|require|requirement|technical|specification|specifications|motor|drive|anfrage|angebot|preis|lieferzeit|verf\u00fcgbar|cotizaci\u00f3n|or\u00e7amento|\u62a5\u4ef7|\u4ef7\u683c|\u4ea4\u8d27|\u8be2\u4ef7)\b|\\b(gpm|psi|bar|rpm|m3/h|m\\u00b3/h|l/min|lpm|flow|pressure|gallons?)\\b", re.I)
CODE_RE_D = re.compile(r"\b[A-Z]\d{2}[A-Z0-9]{5,}(?:-[A-Z0-9]+)?\b")
WANNER_EVIDENCE = re.compile(r"wanner|hydra[- ]?cell", re.I)
TABLE_WORDS_RE = re.compile(r"\b(NO|EQUIP|MODEL|TAG|SERIAL|QTY|UNIT|DESCRIPTION|PART|ITEM)\b", re.I)
PHONE_CC = {"971": "United Arab Emirates", "49": "Germany", "48": "Poland", "91": "India", "7": "Kazakhstan",
            "44": "United Kingdom", "55": "Brazil", "86": "China", "351": "Portugal", "34": "Spain",
            "33": "France", "39": "Italy", "52": "Mexico", "27": "South Africa"}
CODE_RE = re.compile(r"\b(?:[A-Z]\d{2}[A-Z0-9]{5,}|\d{3,6}-\d{2,3}[A-Z]?|[A-Z]{1,4}\d{2}[A-Z0-9\-]{4,})\b")
SPAM_WORDS = re.compile(r"blood pressure|cholesterol|lisinopril|arterial|insurance|coverage|digestive|bloating|"
                        r"redesign|website|hauling|freight|\bport\b|sourcing|audio|intercom|hpgr|grinding|"
                        r"supplier|factory options", re.I)
PHISH_WORDS = re.compile(r"click here|click this|update (your )?account|verify your|log ?in to|password|wallet|"
                         r"firmware update|terms of service|accounts? (will|has) (be )?(retired|suspended)|"
                         r"payments? (is |are )?(due|overdue)|invoices? (is |are )?(due|overdue)", re.I)
FEDERAL = re.compile(r"NSN|CAGE|solicitation|DLA|federal government", re.I)
PITCH_RE = re.compile(r"introduction|partner|catalog|business development|our products|"
                      r"we offer|we specializ|we are a (professional|leading|trusted)|customi[sz]e|"
                      r"factory|reach out|following (up|our last)|single point of contact|"
                      r"distributor in my area", re.I)
TOPIC_RE = re.compile(r"blood pressure|cholesterol|lisinopril|arterial|insurance|coverage|digestive|bloating|"
                      r"redesign|website|hauling|audio|intercom|hpgr|grinding", re.I)

def customer_start(lines):
    """Index of the first forwarded 'From:' line that is not Wanner staff; 0 if none."""
    for i, l in enumerate(lines):
        mm = FROM_RE.match(l)
        if mm and not WANNER_RE.search(mm.group(1)) and "@" in mm.group(1):
            return i
    return 0

def full_text(body):
    body = re.sub(r"\r", "", body or "")
    body = re.sub(r"<(https?|mailto|tel)[^>]*>", "", body)
    lines = body.split("\n")
    out = []
    for l in lines[customer_start(lines):]:
        s = l.strip()
        if not s:
            if out and out[-1] != "":
                out.append("")
            continue
        if BANNER_LINE.search(s):
            continue
        if re.match(r"(From|Sent|To|CC|Cc|Subject|Importance|Date):", s):
            continue
        if re.match(r"_{5,}|-{5,}", s):
            continue
        if out and DISCLAIMER.search(s):
            break
        out.append(l.rstrip().replace("\t", "    "))   # keep spacing so table columns line up
    while out and out[-1] == "":
        out.pop()
    return "\n".join(out)

def clean_subject(s):
    return re.sub(r"^(\s*(FW|Fw|RE|Re|fw)\s*:\s*)+", "", s or "").strip()

def arrival(msg):
    """Date and time the email reached its mailbox, copied from the Received line as written (offset kept).
    wannerleads is preferred. If the email reached another mailbox, that mailbox is returned as well.
    Returns (date, time, mailbox); empty strings if no delivery line is found."""
    text = re.sub(r"\r?\n[ \t]+", " ", str(msg.header or ""))
    pat = r"for <([^>]+)>;\s*\w{3},\s+(\d{1,2} \w{3} \d{4})\s+(\d{2}:\d{2}:\d{2} [+-]\d{4})"
    from datetime import datetime
    hits = re.findall(pat, text, re.I)
    if not hits:
        return "", "", ""
    chosen = next((h for h in hits if h[0].lower() == "wannerleads@wannerleads.com"), hits[0])
    d = datetime.strptime(chosen[1], "%d %b %Y").strftime("%Y-%m-%d")
    return d, chosen[2].split(" ")[0], chosen[0].lower()

def image_size(data):
    """(width, height) of an image, or None if it cannot be read (needs Pillow)."""
    try:
        from PIL import Image
        import io
        return Image.open(io.BytesIO(data)).size
    except Exception:
        return None

def real_attachments(msg):
    """Returns (kept_names, skipped_logos).
    Skipped: icons under 5 KB, files named as logos/Outlook pictures, and logo-shaped images
    (wider than 2.5 : 1, or 300 px or less in both directions). Skipped logos are reported in notes."""
    kept, skipped = [], []
    for a in msg.attachments:
        n = a.longFilename or ""
        if not n:
            continue
        data = a.data or b""
        size = len(data)
        if n.startswith("~WRD") or re.search(r"outlook|logo", n, re.I):
            skipped.append(n + " (logo by name)")
            continue
        if re.search(r"\.(png|jpg|jpeg|gif)$", n, re.I):
            if size < 5000:
                continue                              # tiny icon
            dims = image_size(data)
            if dims:
                w, h = dims
                if w / max(h, 1) > 2.5 or (w <= 300 and h <= 300):
                    skipped.append("%s (%dx%d)" % (n, w, h))
                    continue
        kept.append(n)
    return kept, skipped

US_STATE_NAMES = {"alabama":"AL","alaska":"AK","arizona":"AZ","arkansas":"AR","california":"CA","colorado":"CO",
    "connecticut":"CT","delaware":"DE","florida":"FL","georgia":"GA","hawaii":"HI","idaho":"ID","illinois":"IL",
    "indiana":"IN","iowa":"IA","kansas":"KS","kentucky":"KY","louisiana":"LA","maine":"ME","maryland":"MD",
    "massachusetts":"MA","michigan":"MI","minnesota":"MN","mississippi":"MS","missouri":"MO","montana":"MT",
    "nebraska":"NE","nevada":"NV","new hampshire":"NH","new jersey":"NJ","new mexico":"NM","new york":"NY",
    "north carolina":"NC","north dakota":"ND","ohio":"OH","oklahoma":"OK","oregon":"OR","pennsylvania":"PA",
    "rhode island":"RI","south carolina":"SC","south dakota":"SD","tennessee":"TN","texas":"TX","utah":"UT",
    "vermont":"VT","virginia":"VA","washington":"WA","west virginia":"WV","wisconsin":"WI","wyoming":"WY","district of columbia":"DC"}

INDIAN_STATES = {
    "andhra pradesh": "AP",
    "arunachal pradesh": "AR",
    "assam": "AS",
    "bihar": "BR",
    "chhattisgarh": "CG",
    "goa": "GA",
    "gujarat": "GJ",
    "haryana": "HR",
    "himachal pradesh": "HP",
    "jharkhand": "JH",
    "karnataka": "KA",
    "kerala": "KL",
    "madhya pradesh": "MP",
    "maharashtra": "MH",
    "manipur": "MN",
    "meghalaya": "ML",
    "mizoram": "MZ",
    "nagaland": "NL",
    "odisha": "OD",
    "punjab": "PB",
    "rajasthan": "RJ",
    "sikkim": "SK",
    "tamil nadu": "TN",
    "telangana": "TG",
    "tripura": "TR",
    "uttar pradesh": "UP",
    "uttarakhand": "UK",
    "west bengal": "WB",
    "andaman and nicobar islands": "AN",
    "chandigarh": "CH",
    "dadra and nagar haveli and daman and diu": "DH",
    "delhi": "DL",
    "jammu and kashmir": "JK",
    "ladakh": "LA",
    "lakshadweep": "LD",
    "puducherry": "PY"}
IN_PIN = re.compile(r"^\s*(?:[^,]+,\s*)*([A-Za-z][A-Za-z .'\-]{2,30}?),\s*([A-Za-z ]{3,40}?),?\s*[-\u2013]\s*(\d{6})\s*\.?\s*$")

def parse_address_lines(block):
    """Street, city, state, zip and country from a list of address lines.
    Each line is split on '|' so an email or web address on the same line does not hide the address."""
    out = dict(EMPTY_ADDR)
    segs = []
    for l in block:
        segs += [s.strip() for s in re.split(r"\s*[|;]\s*", l) if s.strip()]
    segs = [s for s in segs if "@" not in s and "http" not in s.lower() and "www." not in s.lower()]
    segs = segs + [p.strip() for s in segs if "," in s for p in s.split(",") if p.strip()]   # "ul. X 2, 51-503 Wroclaw, Poland"
    _block_has_country = any(re.search(r"(^|[\s(,])%s($|[\s),.])" % re.escape(c), s) for s in segs for c in COUNTRIES)
    for l in segs:
        fs = re.match(r"^\s*([A-Za-z][A-Za-z .'\-]{2,30}?),\s*([A-Za-z ]{4,20}),\s*(USA|U\.S\.A\.|United States)\s*\.?\s*$", l)
        if fs and not out["city"] and fs.group(2).strip().lower() in US_STATE_NAMES:
            out["city"], out["state"], out["country"] = fs.group(1).strip(), US_STATE_NAMES[fs.group(2).strip().lower()], "United States"
            continue
        inp = IN_PIN.match(l)
        if inp and not out["city"] and inp.group(2).strip().lower() in INDIAN_STATES:
            out["city"], out["state"], out["zip"], out["country"] = (inp.group(1).strip(), INDIAN_STATES[inp.group(2).strip().lower()],
                                                                     inp.group(3), "India")
            continue
        m = CITY_STATE_ZIP.search(l)
        if m and not out["city"]:
            raw_city = m.group(1).strip()
            sm = list(STREET.finditer(raw_city))
            if sm:                                        # street words were read as part of the city
                cut = sm[-1].end()
                street_part = (l[:m.start(1)] + raw_city[:cut]).rstrip(" ,")
                raw_city = raw_city[cut:].strip()
                if not out["address"]:
                    out["address"] = street_part
            out["city"], out["state"], out["zip"] = raw_city.strip(" -,."), m.group(2).upper(), m.group(3)
            before = l[:m.start()].rstrip(" ,")
            if before and STREET.search(before) and not out["address"]:
                out["address"] = before
            continue
        zf = ZIP_FIRST.match(l)
        if zf and not out["city"] and not STREET.search(l) and (out["address"] or _block_has_country):
            out["zip"], out["city"] = zf.group(1), zf.group(2).strip()
            continue
        ca = CA_PC.search(l)
        if ca and ca.group(2) not in {"AB","BC","MB","NB","NL","NS","NT","NU","ON","PE","QC","SK","YT"}:
            ca = None
        if ca and not out["city"]:
            out["city"], out["state"], out["zip"] = ca.group(1).strip(" -,."), ca.group(2), ca.group(3)
            out["country"] = out["country"] or "Canada"
            continue
        uk = UK_PC.search(l)
        if uk and not out["city"]:
            out["city"], out["zip"] = uk.group(1).strip(), uk.group(2).upper()
            before = l[:uk.start()].rstrip(" ,")
            if before and STREET.search(before) and not out["address"]:
                out["address"] = before
            continue
        cr_street = re.match(r"^\s*(\d{1,6}\s+(?:CR|County Road|CR-|C\.R\.)\s*\d{1,5}\b[A-Za-z ]{0,20}?)(?=,|\s+[A-Z][a-z]|$)", l, re.I)
        if cr_street and not out["address"]:
            out["address"] = cr_street.group(1).strip()
        if STREET.search(l) and re.search(r"\d", l) and not out["address"] and len(l) < 120:
            out["address"] = l.split(",")[0].strip() if "," in l else l
    out["address"] = re.sub(r"^(A|Add|Address|Office(\s+\d+)?|Ship To|Bill To|Street)\s*[:\-]\s*", "", out["address"], flags=re.I)
    for l in ([] if out["country"] else segs):
        if re.search(r"\b(ship|shipping|deliver|delivery|send|export|import|we|our|please|you)\b", l, re.I):
            continue                                   # a sentence such as "we ship to Poland", not an address line
        for c in COUNTRIES:
            if re.search(r"(^|[\s(,])%s($|[\s),.])" % re.escape(c), l):
                out["country"] = c; break
        if out["country"]:
            break
    if not out["country"] and out["zip"] and UK_PC.search(" " + out["city"] + " " + out["zip"]):
        out["country"] = "United Kingdom"
    if out["city"] and not out["country"] and out["state"] and out["zip"][:1].isdigit():
        out["country"] = "United States"
    out["country"] = COUNTRY_NAMES.get(out["country"], out["country"])
    return out

def decide(subject, comment, spam_flag, spam_reasons, has_attachment=False):
    """Spam label for the formatter: Spam, Check or Not spam, with the reason. Nothing is dropped here."""
    text = (subject or "") + " " + (comment or "")
    if spam_flag == "Yes":
        return "Spam: " + (spam_reasons or "spam score")
    if spam_flag == "Check":
        return "Check: possible spam (" + (spam_reasons or "spam score") + "), verify genuineness"
    has_request = bool(REQUEST_RE.search(text)) or bool(CODE_RE_D.search(text))
    if not has_request:
        if has_attachment:
            return "Check: no request in text, request may be in attachment"
        return "Check: no request in text (no product, price, lead time or availability asked)"
    if WANNER_EVIDENCE.search(text) or CODE_RE_D.search(text):
        return "Not spam"
    return "Not spam: Wanner product not confirmed, check"

def country_from_phone(phone):
    """Country name from an international phone code, e.g. +971 -> United Arab Emirates."""
    m = re.match(r"\(?\+(\d{1,3})\)?", (phone or "").strip())
    if m:
        for k in sorted(PHONE_CC, key=len, reverse=True):
            if m.group(1).startswith(k):
                return PHONE_CC[k]
    return ""

def is_forwarded(lines):
    """True when Wanner Sales or Kris Schauer forwarded the email (their line appears near the top)."""
    top = "\n".join(lines[:30])
    return bool(re.search(r"kris schauer|sales <sales@wanner", top, re.I))

def score_spam(subject, comment, sender_email, direct, upstream_spam, link_mismatch=False):
    """Points from signals other than part codes:
    upstream spam tag 3, phishing wording 3, pitch wording 1 per phrase (max 3),
    topic wording 1, free-mail sender 1, sent directly to the leads mailbox 1.
    Yes at 4 or more, Check at 2 or 3, otherwise No."""
    score, reasons = 0, []
    text = comment + " " + subject
    if upstream_spam:
        score += 3; reasons.append("tagged ***SPAM*** upstream")
    phish_hits = len(PHISH_WORDS.findall(text))
    if phish_hits >= 2 and link_mismatch:
        score += 3; reasons.append("login wording x%d, links to another domain" % phish_hits)
    elif phish_hits >= 2:
        score += 2; reasons.append("login wording x%d" % phish_hits)
    elif phish_hits == 1:
        score += 1; reasons.append("one account/login phrase")
    pitch_hits = min(len(PITCH_RE.findall(text)), 3)
    if pitch_hits:
        score += pitch_hits; reasons.append("pitch wording x%d" % pitch_hits)
    if TOPIC_RE.search(text):
        score += 1; reasons.append("unrelated topic wording")
    if sender_email.split("@")[-1] in FREE_MAIL:
        score += 1; reasons.append("free-mail sender")
    if direct:
        score += 1; reasons.append("sent directly to leads mailbox")
    flag = "Yes" if score >= 4 else ("Check" if score >= 2 else "No")
    return flag, score, reasons

def non_english(text):
    letters = [c for c in text if c.isalpha()]
    if not letters:
        return False
    other = sum(1 for c in letters if ord(c) > 0x2E80)
    return other / len(letters) > 0.2

def is_company_line(l):
    """A company name line is short, has no colon or bullet, and no request wording."""
    if ":" in l or l[:1] in "*-\u2022":
        return False
    if len(l.split()) > 6:
        return False
    return not re.search(r"whether|provide|label|require|please|quote|shipping|price", l, re.I)

def find_company(comment, sender_name, email):
    """Company from the signature (segments split on '|', label such as 'C:' removed, 'Registered ...' cut),
    then from a short line with company words, then from the sender name, then from the email domain."""
    raw = [l.strip() for l in comment.split("\n") if l.strip()][-25:]
    segs = []
    for l in raw:
        segs += [s.strip() for s in re.split(r"\s*[|;]\s*", l) if s.strip()]
    for s in segs:
        if "@" in s or "http" in s.lower() or "www." in s.lower() or WANNER_OWN_RE.search(s):
            continue
        t = re.sub(r"^[A-Za-z]{1,3}:\s*", "", s)
        t = re.sub(r"^(company( name)?|raz\u00e3o social|empresa|firma|nome da empresa)\s*:\s*", "", t, flags=re.I)
        if ":" in t or "/" in t:                    # still a label, e.g. 'Approved manufacturer/source: ...'
            continue
        if LEGAL.search(t) and len(t.split()) >= 2:
            cand = re.split(r"\s+(?:registered|reg\.?)\b|\s+\d{4,}", t, flags=re.I)[0].strip(" ,.")
            if 1 <= len(cand.split()) <= 8 and not re.search(r"whether|provide|label|require|please|quote", cand, re.I):
                return cand, ""
    for s in segs:
        if "@" in s:
            continue
        t = re.sub(r"^[A-Za-z]{1,3}:\s*", "", s)
        if GENERIC.search(t) and 1 <= len(t.split()) <= 6 and is_company_line(t) and not TITLE.search(t):
            return t, ""
    if sender_name and (LEGAL.search(sender_name) or GENERIC.search(sender_name)):
        return sender_name, ""
    # last resort only: the company is taken from the sender's domain, and the notes say so
    dom = email.split("@")[-1].lower() if "@" in email else ""
    if dom and dom not in FREE_MAIL:
        labels = [p for p in dom.split(".") if p not in ("info", "www", "mail", "sales", "support", "no_reply")]
        generic_second = {"co", "com", "org", "net", "gov", "ac", "edu"}
        if len(labels) >= 3 and labels[-2] in generic_second:
            brand = labels[-3]
        else:
            brand = labels[-2] if len(labels) >= 2 else (labels[0] if labels else "")
        if brand:
            return brand.upper(), "from domain"
    return "", "not found"

# =====================================================================================
#  NEW DESIGN: message -> customer part -> signature block -> one picker per field
#  Every picker reads only its own section, fills only what it can confirm, and
#  returns "" when unsure (a blank is safer than a wrong value).
# =====================================================================================


# a short thank-you sign-off ("Thanks so much!", "Thank you very much, I appreciate your help!")
# never a line that still asks for something: no digits, no "?", no request words
THANKS_CLOSING = re.compile(r"^(many |big |again,? )?(thanks|thank you|thx|ty)\b(?![^\n]*(\d|\?|quote|price|pricing|please|"
                            r"need|could|can you|would|attach|send|confirm|advise|order|ship|deliver))[^\n]{0,45}$", re.I)

PLEASANTRY = re.compile(r"^(have a (nice|good|great|wonderful|lovely|blessed) (day|weekend|week|evening)|"
                        r"stay safe|god bless|enjoy your (day|weekend))[\s,.!]*$", re.I)

# a line that starts an older message without a From: header: "On Mon, 5 Oct 2026, X wrote:", "-----Original Message-----"
THREAD_BREAK = re.compile(r"^(-{2,}\s*(original message|forwarded message|mensaje original|urspr\u00fcngliche nachricht)\s*-{2,}|"
                          r".{0,200}\b(wrote|a \u00e9crit|schrieb|escribi\u00f3|escreveu|napisa\u0142\(a\)|napisa\u0142)\s*:)$", re.I)
SIG_REQUEST = re.compile(r"\?|\b(please|kindly|quote|quotation|price|pricing|need|needs|qty|quantity|add|also|could|can you|"
                         r"would|attached|attach|send|confirm|advise|order|deliver|ship|require|lead time)\b", re.I)

def looks_like_signature(s):
    """True when a line can start a signature: a name, "Name, Title", a title, a company or a contact line.
    A line that still asks for something is never a signature."""
    if SIG_REQUEST.search(s) or len(s) > 90:
        return False
    first = re.split(r"\s*(?:,|\||//|/|\s-\s|\s\u2013\s)\s*", s)[0]
    return bool(person_like(tidy_name(s)) or person_like(tidy_name(first)) or CONTACT_LINE.search(s)
                or (len(s) < 60 and TITLE_VOCAB.search(s)) or (len(s) < 80 and LEGAL.search(s)))

def request_text(body):
    """The comment shown in the sheet: same as full_text, minus the signature of each message.
    The closing line ("Thank you,", "Regards,") stays. The lines after it are cut only when they look like
    a signature (a name, title, company or contact line). If the closing is followed by more request text
    ("Thanks!" then "Also please add part X"), nothing is cut. An older message in the thread (after a
    From:/Sent: header, "On ... wrote:" or "Original Message") is kept, marked "----- Earlier message -----".
    Fields are still read from full_text, so nothing else changes."""
    body = re.sub(r"\r", "", body or "")
    body = re.sub(r"<(https?|mailto|tel)[^>]*>", "", body)
    lines = body.split("\n")
    out, state, has_text = [], "", False        # state: "" text, "closing" after a closing line, "sig" in a signature
    body_lines = lines[customer_start(lines):]
    def next_at(k):                             # (index, text) of the next non-empty line after k; (-1, "") at the end
        for j in range(k + 1, len(body_lines)):
            x = body_lines[j].strip()
            if not x or BANNER_LINE.search(x):
                continue
            if FROM_RE.match(x) or re.match(r"(Sent|Date)\s*:", x, re.I) or THREAD_BREAK.match(x) or DISCLAIMER.search(x):
                return -1, ""
            return j, x
        return -1, ""
    def next_text(k):
        return next_at(k)[1]
    def contact_soon(k):
        """A title, company or contact line within the next 4 lines from k (a real signature has one)."""
        j, seen = k - 1, 0
        while seen < 4:
            j, x = next_at(j)
            if j < 0:
                return False
            seen += 1
            if not SIG_REQUEST.search(x) and (CONTACT_LINE.search(x) or LEGAL.search(x)
                                              or (len(x) < 60 and TITLE_VOCAB.search(x))):
                return True
        return False
    def signature_from(k):
        """True when the line at k starts a signature. A single word ("Kevin", but also "Good" in a list)
        counts only if the line after it is signature-like too, or it is the last line of the message."""
        s0 = body_lines[k].strip()
        if not looks_like_signature(s0):
            return False
        if len(s0.split()) > 1 or CONTACT_LINE.search(s0):
            return True
        nxt = next_text(k)
        return not nxt or looks_like_signature(nxt)
    for k, l in enumerate(body_lines):
        s = l.strip()
        if FROM_RE.match(s) or re.match(r"(Sent|Date)\s*:", s, re.I) or (s and THREAD_BREAK.match(s)):
            if has_text and out:                # next message in the thread
                while out and out[-1] == "":
                    out.pop()
                if out[-1] != "----- Earlier message -----":
                    out += ["", "----- Earlier message -----"]
            state, has_text = "", False
            continue
        if out and DISCLAIMER.search(s):
            break
        if state == "sig":
            continue
        if not s:
            if out and out[-1] != "":
                out.append("")
            continue
        if BANNER_LINE.search(s):
            continue
        if re.match(r"(From|Sent|To|CC|Cc|Subject|Importance|Date):", s):
            continue
        if re.match(r"_{5,}|-{5,}", s):
            continue
        if re.match(r"^-{2,4}$", s):              # "--" is the standard signature marker
            j, _ = next_at(k)
            if has_text and (state == "closing" or (j >= 0 and signature_from(j) and contact_soon(j))):
                state = "sig"
            continue
        if re.match(r"^<[^<>@\s]+@[^<>\s]+>[;,]?$", s):    # the wrapped end of a To:/Cc: header line
            continue
        if state == "closing":
            if PLEASANTRY.match(s):             # "Have a nice day!" right after the closing stays
                out.append(l.rstrip())
                continue
            if signature_from(k):
                state = "sig"                   # signature: nothing more from this message
                continue
            state = ""                          # not a signature: the request goes on
        if has_text and len(s) < 60 and (CLOSING_LINE.search(s) or THANKS_CLOSING.match(s)):
            out.append(l.rstrip())              # the closing line stays
            state = "closing"
            continue
        out.append(l.rstrip().replace("\t", "    "))
        has_text = True
    while out and out[-1] == "":
        out.pop()
    return "\n".join(out)

CLOSING_LINE = re.compile(
    r"(^|/\s*)(thanks and (best )?regards|thanks & (best )?regards|best regards|kind regards|warm(est)? regards|"
    r"with (best )?regards|regards|many thanks|thanks in advance|thank you|thanks|sincerely( yours)?|"
    r"yours (truly|sincerely|faithfully)|cheers|respectfully|best|mahalo|pozdrawiam|mit freundlichen gr\S*|"
    r"freundliche gr\S*|viele gr\S*|cordialement|cordialmente|atenciosamente|saludos( cordiales)?|"
    r"obrigad[oa]|melhores cumprimentos)[\s,.!]*$", re.I)
GREETING_LINE = re.compile(
    r"^(good (day|morning|afternoon|evening)|dear|greetings|hello|hi\b|hey|aloha|kindly|please|we |our |you |"
    r"can you|could you|i (am|would|need|want|have|can|was)\b|subject|hope)", re.I)
ROLE_WORDS = re.compile(
    r"\b(team|sales|procurement|purchasing|department|dept|support|info|office|services?|accounts?|operations|"
    r"sourcing|admin|billing|orders|enquir\w*|inquir\w*|marketing|customer|comercial\d*|suppliers?)\b", re.I)
TITLE_VOCAB = re.compile(
    r"\b(manager|engineer|director|buyer|specialist|coordinator|technician|officer|president|owner|supervisor|"
    r"procurement|purchasing|purchaser|sales|analyst|representative|advisor|administrator|lead|head|csr|"
    r"consultant|dispatcher|trainee|executive|planner|operator|agent|assistant|associate|estimator|controller|"
    r"superintendent|foreman|mechanic|chemist|scientist|developer|designer|ceo|cfo|coo|cto|vp|chief|founder|"
    r"principal|inspector|administrativ[ao]|l[i\u00ed]der|gerente|comprador[a]?|compras|ingenier[oa]|engenheir[oa]|"
    r"mitarbeiter|leiter|automatyk|kierownik|dyrektor|acheteur|responsable|cssr|rep|serv)\b", re.I)
TITLE_REJECT = re.compile(r"\b(time|days?|team|department|quote|price|request|need|looking|please|kindly|dear|"
                          r"hello|subject|regards|thanks)\b", re.I)
CONTACT_LINE = re.compile(r"@|https?://|www\.|\b(phone|tel|mobile|mob|cell|fax|direct|office|ph)\b\s*[:.]?|"
                          r"\b[TMFDO]\s*:\s*\+?\d|\+\d|\(\d{2,4}\)\s*\d|\d{3}[.\-\s]\d{3}[.\-\s]\d{3,4}", re.I)
PHONE_LABEL = re.compile(r"\b(phone|tel|telephone|mobile|mob|cell|direct|office|ph|whatsapp)\b|^\s*[TMDO]\s*:", re.I)
NON_PHONE = re.compile(r"serial|s/n|p/n|\bpn\b|part|model|nsn|\bqty\b|quantity|\bitem\b|drg|equip|mnfr|\bpos\b|"
                       r"order|rfq|request|\bno\.\b|cage|solicitation|registered|vat|tax|cnpj|duns", re.I)
NAME_STOP = {"in","christ","god","love","yours","faithfully","team","the","and","of","for","with","from","sent","via","my","iphone","regards","thanks","best","dear","hello","hi"}
NAME_TOKEN = re.compile(r"^[A-Za-z\u00c0-\u024f\u1e00-\u1eff][A-Za-z\u00c0-\u024f\u1e00-\u1eff'.\-]*$")

def lines_of(text):
    return [l.strip() for l in (text or "").split("\n") if l.strip()]

# ---------- the customer's own header lines (From / To / Cc) ----------
def customer_header(raw_body, msg):
    """Display name and address of the customer, plus the To/Cc text of the forwarded block (recipients)."""
    raw = re.sub(r"\r", "", raw_body or "")
    lines = raw.split("\n")
    name, email = "", ""
    for i, l in enumerate(lines):
        m = FROM_RE.match(l)
        if m and not WANNER_RE.search(m.group(1)) and "@" in m.group(1):
            raw_from = m.group(1)
            em = re.search(r"[\w.+\-]+@[\w\-]+(\.[\w\-]+)+", raw_from)
            email = em.group(0).lower() if em else ""
            name = re.sub(r"<.*", "", raw_from).strip().strip("\"'").strip()
            if "@" in name:
                name = ""
            break
    if not email:                                   # not forwarded: use the file's own sender
        raw_from = msg.sender or ""
        em = re.search(r"[\w.+\-]+@[\w\-]+(\.[\w\-]+)+", raw_from)
        email = em.group(0).lower() if em else ""
        name = re.sub(r"<.*", "", raw_from).strip().strip("\"'").strip()
        if "@" in name:
            name = ""
    recips = " ".join(l for l in lines if re.match(r"\s*(to|cc)\s*:", l, re.I)).lower()
    return name, email, recips

# ---------- names ----------
def tidy_name(s):
    s = (s or "").strip().strip("\"'").strip()
    s = re.split(r"\s*[|\[/:@<(]", s)[0].strip()
    s = re.sub(r"[`\u00b4]+", "", s)
    s = re.sub(r"\s+[.,]+$", "", s).strip(" ,.")
    if "," in s:
        a, b = [p.strip() for p in s.split(",", 1)]
        s = (b + " " + a) if (a and b and " " not in a and len(b.split()) <= 2) else s.replace(",", " ")
    s = re.sub(r"\s+", " ", s).strip()
    if s and re.search(r"[A-Za-z]", s) and (s == s.upper() or s == s.lower()):
        s = s.title()
    s = " ".join((t[0].upper() + t[1:]) if t.islower() else t for t in s.split())
    return s

def person_like(s):
    t = (s or "").split()
    return (1 <= len(t) <= 4 and all(NAME_TOKEN.match(x) for x in t) and not re.search(r"\d", s)
            and not LEGAL.search(s) and not ROLE_WORDS.search(s) and not GREETING_LINE.search(s)
            and not TITLE_VOCAB.search(s) and not any(x.lower().strip(".") in NAME_STOP for x in t))

def handle_like(s, email):
    local = (email or "").split("@")[0].lower()
    flat = re.sub(r"[^a-z]", "", (s or "").lower())
    return " " not in (s or "") and (bool(re.search(r"[._\-\d]", s or "")) or (flat and flat == re.sub(r"[^a-z]", "", local)))

def same_person(a, b):
    ta = [x.lower() for x in a.split() if len(x) > 2]
    tb = [x.lower() for x in b.split() if len(x) > 2]
    return any(x == y or (len(y) >= 4 and y in x) or (len(x) >= 4 and x in y) for x in ta for y in tb)

# ---------- signature block ----------
def signature_block(comment, header_name, email, recips):
    """Returns (lines, name_line_index, signed_name, title_on_name_line).
    The block is the newest message's signature: the first closing line that is followed by a name,
    or, when there is no closing, the first line that carries the sender's name."""
    L = lines_of(comment)
    key_tokens = [t.lower() for t in re.split(r"[\s._\-]+", tidy_name(header_name) + " " + (email or "").split("@")[0]) if len(t) > 2]

    def name_on(line):
        cand, extra = line.strip(" -\u2013,"), ""
        m = re.match(r"^(.+?)\s*(?:,|\||//|/|\s-\s|\s\u2013\s)\s*(.+)$", cand)
        if m and TITLE_VOCAB.search(m.group(2)) and person_like(tidy_name(m.group(1))):
            cand, extra = m.group(1), m.group(2)      # "Ray Phav, Dispatcher Assistant", "Dylan Kluver // Automation Engineer"
            if "," in extra and TITLE_VOCAB.search(extra.split(",")[0]):
                extra = extra.split(",")[0].strip()
        cand = tidy_name(cand)
        is_sender = bool(header_name) and same_person(cand, tidy_name(header_name)) or \
                    any(len(k) > 3 and k in cand.lower().replace(" ", "") for k in key_tokens)
        if person_like(cand) and (cand.lower() not in recips or is_sender):
            return cand, extra
        return "", ""

    for i, l in enumerate(L):
        if len(l) < 60 and CLOSING_LINE.search(l):
            for j in range(i + 1, min(i + 3, len(L))):
                nm, extra = name_on(L[j])
                if nm:
                    return L[j:j + 14], 0, nm, extra
            if i + 1 < len(L) and title_from_line(L[i + 1]):   # closing followed by a title (name written above)
                return L[i + 1:i + 14], -1, "", ""
    for i, l in enumerate(L):
        if i == 0 or "@" in l or len(l) > 60:
            continue
        if any(k in l.lower() for k in key_tokens):
            nm, extra = name_on(l)
            if nm and (extra or ((i + 1 < len(L)) and (TITLE_VOCAB.search(L[i + 1]) or CONTACT_LINE.search(L[i + 1])
                                                      or "|" in L[i + 1] or LEGAL.search(L[i + 1])))):
                return L[i:i + 14], 0, nm, extra
    return [], -1, "", ""

def pick_name(header_name, signed, email):
    h, s = tidy_name(header_name), tidy_name(signed)
    h_ok = person_like(h) and not (handle_like(h, email) and len(h.split()) == 1 and re.search(r"[._\-\d]", header_name or ""))
    if s and person_like(s):
        if not h_ok:
            return s
        if same_person(h, s) and len(s.split()) >= 2:
            return s
        return h
    if h_ok:
        return h
    base = (header_name or "").strip() or (email or "").split("@")[0]
    if " " not in base and re.search(r"[._]", base):           # Alondra.Gonzalez -> Alondra Gonzalez
        parts = [p for p in re.split(r"[._]", base) if len(p) > 1 and p.isalpha()]
        if any(ROLE_WORDS.search(p) for p in parts):
            return ""
        if 1 <= len(parts) <= 3:
            return " ".join(p.capitalize() for p in parts)
    return ""

# ---------- title ----------
def title_from_line(l, strict=False):
    l = l.strip()
    if l.isupper() and len(l.split()) >= 4:                    # e.g. "EN AND M TECHNO SALES" (a company in capitals)
        return ""
    if strict and (len(l.split()) > 5 or re.search(r"[,;]", l)):
        return ""
    if "|" in l:
        l = l.split("|")[0].strip()
    if ":" in l:
        left = l.split(":", 1)[0].strip()
        return left if (TITLE_VOCAB.search(left) and len(left.split()) <= 5) else ""
    if "/" in l:
        parts = [p.strip() for p in l.split("/") if TITLE_VOCAB.search(p)]
        if not parts:
            return ""
        l = parts[-1]
    if (not l or len(l) > 70 or len(l.split()) > 7 or CONTACT_LINE.search(l) or re.search(r"\d", l)
            or LEGAL.search(l) or GREETING_LINE.search(l) or TITLE_REJECT.search(l) or WANNER_RE.search(l)):
        return ""
    return l.strip(" ,.-") if TITLE_VOCAB.search(l) else ""

def pick_title(sig, title_on_name_line, comment, name_idx=0):
    if title_on_name_line:
        t = title_from_line(title_on_name_line)
        if t:
            return t
    start = 1 if name_idx == 0 else 0
    for cand in sig[start:start + 3]:
        t = title_from_line(cand)
        if t:
            return t
        if CONTACT_LINE.search(cand):
            break
    for cand in sig[:10] + lines_of(comment)[-30:]:            # fallback: a clear job title anywhere near the end
        t = title_from_line(cand, strict=True)
        if t:
            return t
    return ""

# ---------- phone ----------
def phone_candidates(lines, subject):
    subj_digits = set(re.findall(r"\d{6,}", subject or ""))
    labelled, plain = [], []
    for l in lines:
        l = re.sub(r"^\s*\d+[.)]\s+", "", l)
        for seg in re.split(r"\s*[|;]\s*", l):
            seg = re.sub(r"[\w.+\-]+@[\w\-]+(\.[\w\-]+)+", " ", seg)
            if not seg.strip() or FAX_RE.search(seg) or NON_PHONE.search(seg):
                continue
            for m in PHONE_RE.finditer(seg):
                num = m.group(1).strip().rstrip(".")
                digits = re.sub(r"\D", "", num)
                if not (7 <= len(digits) <= 15) or not re.search(r"[.()\s+\-]", num):
                    continue
                if not re.search(r"[.()\s+]", num) and not re.fullmatch(r"(\d{1,3}-)?\d{3}-\d{3}-\d{4}", num) and not PHONE_LABEL.search(seg):
                    continue                                   # e.g. 84720-8054 is a zip+4, not a phone
                if CITY_STATE_ZIP.search(seg) and not PHONE_LABEL.search(seg):
                    continue
                if any(d in subj_digits for d in re.findall(r"\d{6,}", num)):
                    continue
                (labelled if PHONE_LABEL.search(seg) else plain).append(num)
    return labelled + plain

def pick_phone(sig, comment, subject):
    c = phone_candidates(sig, subject)
    if c:
        return c[0]
    c = phone_candidates(lines_of(comment), subject)
    return c[0] if c else ""

# ---------- company ----------
def company_from_lines(lines):
    for raw in lines:
        for s in re.split(r"\s*[|;]\s*", raw):
            if not s or "@" in s or "http" in s.lower() or "www." in s.lower() or WANNER_RE.search(s):
                continue
            t = re.sub(r"^[A-Za-z]{1,3}:\s*", "", s)
            t = re.sub(r"^(company( name)?|raz\u00e3o social|empresa|firma|nome da empresa)\s*:\s*", "", t, flags=re.I)
            if ":" in t or "/" in t or GREETING_LINE.search(t) or len(TABLE_WORDS_RE.findall(t)) >= 2:
                continue
            if LEGAL.search(t) and len(t.split()) >= 2:
                cand = re.split(r"\s+(?:registered|reg\.?)\b|\s+\d{4,}", t, flags=re.I)[0].strip(" ,")
                if 1 <= len(cand.split()) <= 8 and not re.search(r"whether|provide|label|require|please|quote", cand, re.I):
                    return cand
    return ""

def pick_company(sig, comment, header_name, email, title, person=""):
    c = company_from_lines(sig)
    if c:
        return _clean_company(c), ""
    tested, note = find_company(comment, header_name, email)
    if tested and note != "from domain":
        return _clean_company(tested), ""
    c = company_from_lines(lines_of(comment)[-25:])
    if c:
        return _clean_company(c), ""
    if title and sig:                              # plain company line right under the title
        for i, l in enumerate(sig):
            if title in l and i + 1 < len(sig):
                cand = sig[i + 1]
                if (len(cand.split()) <= 6 and not re.search(r"\d|@|http|www", cand) and not TITLE_VOCAB.search(cand)
                        and not GREETING_LINE.search(cand) and not WANNER_RE.search(cand) and not STREET.search(cand)
                        and not re.search(r"\b(center|centre|plant|site|station|facility|division)\b", cand, re.I)
                        and not (person_like(tidy_name(cand)) and len(cand.split()) <= 3 and not GENERIC.search(cand))
                        and cand.strip().lower() != (person or "").lower()):
                    return cand.strip(" ,."), ""
                break
    if tested:
        return _clean_company(tested), note
    if header_name and (LEGAL.search(header_name) or GENERIC.search(header_name)):
        return header_name, ""
    dom = (email or "").split("@")[-1].lower()
    if dom and dom not in FREE_MAIL:
        labels = [p for p in dom.split(".") if p not in ("info", "www", "mail", "sales", "support", "no_reply")]
        if len(labels) >= 3 and labels[-2] in {"co", "com", "org", "net", "gov", "ac", "edu"}:
            brand = labels[-3]
        else:
            brand = labels[-2] if len(labels) >= 2 else (labels[0] if labels else "")
        if brand:
            return brand.upper(), "from domain"
    return "", "not found"

def _clean_company(c):
    return re.sub(r"^(greetings|regards|thanks)\s+from\s+", "", c or "", flags=re.I).strip(" ,")

# ---------- address ----------
def pick_address(comment, sig, phone):
    L = lines_of(comment)
    ship_block = []
    # priority: shipping, then delivery, then freight to; the signature is the fallback
    PRIORITY = [re.compile(r"\bship(ping)?[\s\-]*(to|address)\b\s*:?|\bship\s*:(?=\s*\d)|both billing and shipping|use the following address|send (it |them |the \w+ )?to|address is required", re.I),
                re.compile(r"\bdeliver(y)?[\s\-]*(to|address)\b\s*:?|\bdeliver(y)?\s*:(?=\s*\d)", re.I),
                re.compile(r"\bfreight[\s\-]*(to|address)\b\s*:?|\bfreight\s*:(?=\s*\d)", re.I)]
    for pat in PRIORITY:
        found = False
        for i, l in enumerate(L):
            mt = pat.search(l)
            if mt:
                after = l[mt.end():].strip(" :-,.")          # address written after the label on the same line
                if after and re.search(r"\d", after):
                    ship_block = [after]
                else:
                    rest = re.split(r"[:\-]\s*", l, maxsplit=1)
                    ship_block = ([rest[1]] if len(rest) > 1 and rest[1].strip() else []) + \
                                 [x for x in L[i + 1:i + 5] if not CLOSING_LINE.search(x)]
                found = True
                break
        if found:
            break
    ship = parse_address_lines(ship_block) if ship_block else dict(EMPTY_ADDR)
    base = sig if sig else L[-25:]
    NOT_ADDRESS = re.compile(r"rights reserved|copyright|\u00a9|unsubscribe|privacy|"
                             r"\b\d+([.,]\d+)?\s*(rpm|hp|psi|gpm|kw|hz|bar|mm|kg|lbs?|pcs|ea|v|m3/h|l/min)\b", re.I)
    base = [re.sub(r"^[^\w(]+", "", x) for x in base if x not in ship_block and not NOT_ADDRESS.search(x)]
    office = parse_address_lines(base)
    for a in (ship, office):
        if WANNER_ADDRESS in (a["address"] or "").lower():
            a.update(EMPTY_ADDR)
    use = ship if (ship["address"] or ship["city"]) else office
    addr = [use["address"], use["city"], use["state"], use["zip"], use["country"]]
    if not addr[4]:
        addr[4] = country_from_phone(phone)
    routing = "ship_to" if (ship["address"] or ship["city"]) else "none - address needed"
    return addr, routing

WANNER_ADDRESS = "1204 chestnut"

# country from the sender's country domain (.pl, .com.br, .co.za ...); generic domains such as .co, .io, .ai, .me are not used
DOMAIN_COUNTRY = {"pl": "Poland", "de": "Germany", "ae": "United Arab Emirates", "br": "Brazil", "in": "India",
                  "kz": "Kazakhstan", "za": "South Africa", "uk": "United Kingdom", "mx": "Mexico", "cn": "China",
                  "vn": "Vietnam", "ca": "Canada", "au": "Australia", "it": "Italy", "fr": "France", "es": "Spain",
                  "nl": "Netherlands", "pt": "Portugal", "ie": "Ireland", "my": "Malaysia", "sg": "Singapore",
                  "sa": "Saudi Arabia", "jp": "Japan", "kr": "Korea", "tw": "Taiwan", "ch": "Switzerland",
                  "at": "Austria", "be": "Belgium", "se": "Sweden", "no": "Norway", "dk": "Denmark", "fi": "Finland",
                  "tr": "Turkey", "eg": "Egypt", "qa": "Qatar", "om": "Oman", "kw": "Kuwait", "ar": "Argentina",
                  "cl": "Chile", "pe": "Peru", "id": "Indonesia", "th": "Thailand", "ph": "Philippines", "nz": "New Zealand"}
def country_from_domain(email):
    tld = (email or "").rsplit(".", 1)[-1].lower() if "@" in (email or "") else ""
    return DOMAIN_COUNTRY.get(tld, "")

# ---------- main ----------
# ---------- duplicate check: same wording = same enquiry (headers and banners ignored) ----------
_DEDUPE_SKIP = re.compile(r"(?i)^(to|cc|from|sent|subject|date):|don't often get email|learn why this is important|think before you click|originated outside|do not click any links|content is safe|if in doubt, call|aka\.ms|mailto")
def _dedupe_words(body):
    keep = []
    for l in re.sub(r"\r", "", body or "").split("\n"):
        s = l.strip()
        if s and not _DEDUPE_SKIP.search(s):
            keep.append(s)
    return re.findall(r"[a-z0-9]+", " ".join(keep).lower())

# ---------- link cases ----------
# ---------- tables from the email's HTML version ----------
# The plain-text body flattens a table to one cell per line. The HTML version keeps rows and columns.
def _html_of(msg):
    """The email's HTML body as text, or "" if there is none or it cannot be read."""
    try:
        h = msg.htmlBody
    except Exception:
        return ""
    if not h:
        return ""
    if isinstance(h, bytes):
        m = re.search(rb"charset=[\"']?([\w\-]+)", h[:3000], re.I)
        for enc in ([m.group(1).decode("ascii", "ignore")] if m else []) + ["utf-8", "cp1252"]:
            try:
                return h.decode(enc)
            except Exception:
                continue
        return h.decode("utf-8", "ignore")
    return str(h)

def _norm(t):
    return re.sub(r"\s+", " ", t or "").strip()

def _key(t):
    """Letters and digits only, lower case: bullets, symbols and spacing do not stop a match."""
    return " ".join(re.findall(r"[^\W_]+", (t or "").lower()))

def html_tables(html, shown, soup=None):
    """Real tables in the request part of the email, as dicts:
    {"el": table element, "rows": [[cell, ...]], "imgs": {row index: [image cids after that row]},
     "notes": [...]}
    A real table has its own rows (not a nested table's), at least 2 rows and a row with 2 or more
    filled cells, and most of its cells also appear in the comment, which has no banners or signature,
    so layout tables for logos and signatures are left out. The innermost such table is kept.
    Merged cells keep their value once, with the span, so the files show them merged as in the email.
    Images inside the table are remembered by row, so the PDF can keep them in place."""
    try:
        from bs4 import BeautifulSoup
    except ImportError:
        return []
    soup = soup if soup is not None else BeautifulSoup(html, "html.parser")
    shown_n = _norm(shown).lower()
    marker = shown_n.find("----- earlier message -----")
    found = []
    for t in soup.find_all("table"):
        grid, anchors, row_cids = {}, [], {}
        own = [tr for tr in t.find_all("tr") if tr.find_parent("table") is t]
        for r, tr in enumerate(own):
            row_cids[r] = [(i.get("src") or "")[4:].strip("<>").lower() for i in tr.find_all("img")
                           if (i.get("src") or "").lower().startswith("cid:")]
            c = 0
            for cell in [x for x in tr.find_all(["td", "th"]) if x.find_parent("tr") is tr]:
                while (r, c) in grid:
                    c += 1
                txt = _norm(cell.get_text(" "))
                cs = max(1, min(int(re.sub(r"\D", "", str(cell.get("colspan", "1"))) or 1), 50))
                rs = max(1, min(int(re.sub(r"\D", "", str(cell.get("rowspan", "1"))) or 1), 200))
                if (cs > 1 or rs > 1) and txt:
                    anchors.append((r, c, rs, cs))
                for dr in range(rs):
                    for dc in range(cs):
                        grid[(r + dr, c + dc)] = txt
                c += cs
        if not grid:
            continue
        nr, nc = max(max(k[0] for k in grid) + 1, len(own)), max(k[1] for k in grid) + 1
        rows, imgs, pending, kept_rows = [], {}, [], []
        for i in range(nr):
            x = [grid.get((i, j), "") for j in range(nc)]
            if any(x):
                if pending:                      # images in empty rows before this one go after the previous row
                    imgs.setdefault(len(rows) - 1, []).extend(pending)
                    pending = []
                rows.append(x)
                kept_rows.append(i)
            pending += row_cids.get(i, [])
        if pending:
            imgs.setdefault(len(rows) - 1, []).extend(pending)
        if not rows:
            continue
        cols = [j for j in range(nc) if any(x[j] for x in rows)]
        rows = [[x[j] for j in cols] for x in rows]
        if len(rows) < 2 or max(sum(1 for v in x if v) for x in rows) < 2:
            continue
        cells = [v for x in rows for v in x if v]
        if sum(1 for v in cells if v.lower()[:40] in shown_n) / len(cells) < 0.6:
            continue
        notes = []
        if marker >= 0 and shown_n.find(cells[0].lower()[:40]) > marker:
            notes.append("This table is from an earlier message in the thread")
        # merged cells: keep the value once, in the top-left cell, and remember the span so the file
        # shows it merged (as in the email) instead of repeating it
        rpos = {o: k for k, o in enumerate(kept_rows)}
        cpos = {o: k for k, o in enumerate(cols)}
        spans = []
        for (r0, c0, rs, cs) in anchors:
            rr = [rpos[i] for i in range(r0, r0 + rs) if i in rpos]
            cc = [cpos[j] for j in range(c0, c0 + cs) if j in cpos]
            if not rr or not cc or (len(rr) == 1 and len(cc) == 1):
                continue
            for i in rr:
                for j in cc:
                    if (i, j) != (rr[0], cc[0]):
                        rows[i][j] = ""
            spans.append((rr[0], cc[0], rr[-1], cc[-1]))
        found.append({"el": t, "rows": rows, "imgs": imgs, "notes": notes, "spans": spans})
    return [f for f in found if not any(o["el"] is not f["el"] and f["el"] in o["el"].parents for o in found)]

def _ordered_blocks(html, shown, tables, att_by_cid, forwarded=True):
    """The customer's request in the email's order, from the HTML version:
    [("text", line), ("table", id of table element), ("img", cid)].
    Wanner's forwarding note, banners and the signature are left out (only text that is in the comment is kept).
    Photos after the closing line are not placed inline."""
    from bs4 import BeautifulSoup, NavigableString, Comment as HtmlComment
    # 1. walk the HTML in order: text blocks, tables, inline photos.
    #    The same parsed copy as html_tables is used, so the tables found there are recognised here.
    soup = None
    if tables:
        soup = list(tables[0]["el"].parents)[-1]
    if soup is None:
        soup = BeautifulSoup(html, "html.parser")
    shown_n = _norm(shown).lower()
    shown_k = _key(shown)
    table_of = {id(tb["el"]): tb for tb in tables}
    # forwarded mail: start at the customer's own From: line, so Wanner's forwarding note is left out
    started = [not forwarded]
    closed = [False]                               # after a closing line ("Regards,"): photos there are not placed inline
    blocks, buf, strong = [], [], set()
    BLOCK = {"p", "div", "br", "tr", "li", "h1", "h2", "h3", "h4", "h5", "h6", "td", "th", "table", "blockquote"}
    def _is_strong(node):
        """Text that is a heading or bold, looking up to its paragraph."""
        for par in node.parents:
            if par.name in ("h1", "h2", "h3", "h4", "h5", "h6", "b", "strong"):
                return True
            st = (par.get("style") or "").replace(" ", "").lower() if hasattr(par, "get") else ""
            if "font-weight:bold" in st or "font-weight:700" in st:
                return True
            if par.name in BLOCK:
                return False
        return False
    def flush():
        t = _norm(" ".join(x for x, _ in buf))
        strong_ = bool(buf) and all(st for x, st in buf if x.strip())
        buf.clear()
        if not t:
            return
        if not started[0]:
            mm = FROM_RE.match(t)
            if mm and "@" in mm.group(1) and not WANNER_RE.search(mm.group(1)):
                started[0] = True
            return
        k_ = _key(t)
        if closed[0] and any(kd == "text" and _key(v) == k_ for kd, v in blocks):   # after the closing: a repeat
            return                                                                   # of earlier text is signature
        if k_ and k_[:60] in shown_k and (not blocks or blocks[-1] != ("text", t)):
            blocks.append(("text", t))
            if strong_:
                strong.add(_key(t))
            closed[0] = bool(len(t) < 60 and (CLOSING_LINE.search(t) or THANKS_CLOSING.match(t)))
    def add_img(cid):
        if started[0] and not closed[0] and cid in att_by_cid:
            blocks.append(("img", cid))
    def walk(node):
        for ch in node.children:
            if isinstance(ch, HtmlComment):
                continue
            if isinstance(ch, NavigableString):
                buf.append((str(ch), _is_strong(ch)))
                continue
            if ch.name in ("script", "style", "head", "title"):
                continue
            if id(ch) in table_of and started[0]:
                flush()
                blocks.append(("table", id(ch)))
                closed[0] = False
                continue
            if ch.name == "img":
                flush()
                src = (ch.get("src") or "").strip()
                if src.lower().startswith("cid:"):
                    add_img(src[4:].strip("<>").lower())
                continue
            if ch.name in BLOCK:
                flush()
            walk(ch)
            if ch.name in BLOCK:
                flush()
    walk(soup.body or soup)
    flush()

    return blocks, table_of, strong

def _missing_words(shown, blocks, tables):
    """Request words (from the comment) that are not in the ordered blocks: (count, examples)."""
    from collections import Counter
    in_out = " ".join([v for k_, v in blocks if k_ == "text"] +
                      [" ".join(" ".join(x) for x in tb["rows"]) for tb in tables])
    need, have = Counter(_key(shown).split()), Counter(_key(in_out).split())
    gap = need - have
    return sum(gap.values()), list(gap.keys())[:8], len(need)

TABLE_BLOCKS = {}          # file path -> the text lines written with the tables (used to clean the comment)
GREETING = re.compile(r"^(hello|hi|hey|dear|good (morning|afternoon|evening|day)|greetings|hope)\b", re.I)
REQUEST_WORDS = re.compile(r"\b(please|kindly|quote|quotation|pricing|price|need|require|request(ed)?|send|advise)\b", re.I)

def _lead_in(t):
    """A short label or heading line that belongs to the table below it ("RFQ BE-666570010",
    "Solicitation #: SPE7L127T2233", "NSN: 5360015422878"). Sentences, greetings and requests do not."""
    t = t.strip()
    if not t or len(t) > 80 or GREETING.match(t) or CLOSING_LINE.search(t) or THANKS_CLOSING.match(t):
        return False
    if re.match(r"^[^:]{1,40}:\s*\S", t):              # "Label: value"
        return not REQUEST_WORDS.search(t.split(":", 1)[0])
    if REQUEST_WORDS.search(t) or t.endswith((".", "!", "?", ":")):
        return False
    return True

def _label_line(t, strong):
    """A line above a table that belongs to it: a short label/heading (_lead_in), or a heading or bold line
    (even one that ends with "."), but never a greeting, a closing or a line that asks for something."""
    if _lead_in(t):
        return True
    t = t.strip()
    return bool(_key(t) in strong and len(t) <= 120 and not GREETING.match(t) and not CLOSING_LINE.search(t)
                and not THANKS_CLOSING.match(t) and not REQUEST_WORDS.search(t))

def table_block(blocks, strong=frozenset()):
    """Only the table part of the request: the label lines right above the first table, every table,
    and the headings or captions between tables. Greeting, request sentences and closing are left out.
    A heading two lines up, with one sentence between it and the table ("RFQ 123" / "Please quote the
    items below." / table), is copied to the top: it stays in the comment too, so nothing goes missing."""
    idx = [i for i, (k_, _) in enumerate(blocks) if k_ == "table"]
    if not idx:
        return []
    start = idx[0]
    while start > 0 and idx[0] - start < 8 and blocks[start - 1][0] == "text" and _label_line(blocks[start - 1][1], strong):
        start -= 1
    out = [b for b in blocks[start:idx[-1] + 1] if b[0] in ("text", "table", "img")]
    if (start >= 2 and blocks[start - 1][0] == "text" and blocks[start - 2][0] == "text"
            and not _label_line(blocks[start - 1][1], strong) and _label_line(blocks[start - 2][1], strong)
            and not GREETING.match(blocks[start - 1][1].strip())):
        out.insert(0, blocks[start - 2])              # copied, not moved: the comment keeps it
    return out

def _table_spans(lines, tables):
    """For each table, the (first, last) comment line that holds its cells, or None."""
    spans, used = [], [False] * len(lines)
    for tb in tables:
        toks = []
        for row in tb["rows"]:
            prev = None
            for v in row:
                if v and v != prev:
                    toks += _key(v).split()
                prev = v
        best = None
        for i, l in enumerate(lines):
            lt = _key(l).split()
            if used[i] or not lt or not toks:
                continue
            p0 = next((q for q in range(0, min(6, len(toks))) if toks[q:q + len(lt)] == lt), None)
            if p0 is None:
                continue
            p, end, got = p0 + len(lt), i, len(lt)
            for j in range(i + 1, len(lines)):
                if used[j]:
                    break
                lt2 = _key(lines[j]).split()
                if not lt2:
                    continue
                q = next((q for q in range(max(0, p - 8), min(p + 25, len(toks))) if toks[q:q + len(lt2)] == lt2), None)
                if q is None:
                    break
                got += len(lt2) if q >= p else 0
                p, end = max(p, q + len(lt2)), j
            if got >= 0.8 * len(toks):
                best = (i, end)
                break
        if best:
            for k in range(best[0], best[1] + 1):
                used[k] = True
        spans.append(best)
    return spans

def strip_block(comment, tables, texts):
    """Remove from the comment the same block that went into the file (lead-in lines, tables, headings
    between tables) and put "[Table details: see the file in links]" in its place.
    Every removed line must be a table line or one of the file's text lines; if not, only the tables
    themselves are replaced (strip_tables). Returns (comment, True if the whole block was removed)."""
    lines = (comment or "").split("\n")
    spans = _table_spans(lines, tables)
    if not all(spans):
        return strip_tables(comment, tables)[0], False
    in_table = set(k for a, b in spans for k in range(a, b + 1))
    text_keys = set(_key(t) for t in texts if _key(t))
    start, end = min(a for a, _ in spans), max(b for _, b in spans)
    k = start - 1                                     # the lead-in lines just above the first table
    while k >= 0 and (not lines[k].strip() or _key(lines[k]) in text_keys):
        if lines[k].strip():
            start = k
        k -= 1
    for k in range(start, end + 1):                   # everything removed must be in the file,
        if lines[k].strip() and k not in in_table and (_key(lines[k]) not in text_keys
                                                       or REQUEST_WORDS.search(lines[k])):
            return strip_tables(comment, tables)[0], False    # and a request line stays in the comment
    out = lines[:start] + ["[Table details: see the file in links]"] + lines[end + 1:]
    text = "\n".join(out)
    return re.sub(r"\n{3,}", "\n\n", text).strip(), True

def strip_tables(comment, tables):
    """The comment with each extracted table replaced by "[Table N: see the file in links]".
    A table is removed only where the comment lines match its cells in order (80% or more of its words);
    otherwise its text stays. Returns (comment, number of tables removed)."""
    lines = (comment or "").split("\n")
    keep = [True] * len(lines)
    marks = {}
    removed = 0
    for n_, tb in enumerate(tables, 1):
        toks = []
        for row in tb["rows"]:
            prev = None
            for v in row:
                if v and v != prev:                # a merged cell repeated across columns counts once
                    toks += _key(v).split()
                prev = v
        if not toks:
            continue
        best = None
        for i, l in enumerate(lines):
            lt = _key(l).split()
            if not keep[i] or not lt:
                continue
            p0 = next((q for q in range(0, min(6, len(toks))) if toks[q:q + len(lt)] == lt), None)
            if p0 is None:
                continue
            p, end, got = p0 + len(lt), i, len(lt)
            for j in range(i + 1, len(lines)):
                if not keep[j]:
                    break
                lt2 = _key(lines[j]).split()
                if not lt2:
                    continue
                # the next words of the table, or a value just used again (a repeated cell such as
                # "Destination | Destination")
                q = next((q for q in range(max(0, p - 8), min(p + 25, len(toks))) if toks[q:q + len(lt2)] == lt2), None)
                if q is None:
                    break
                got += len(lt2) if q >= p else 0
                p, end = max(p, q + len(lt2)), j
            if got >= 0.8 * len(toks):
                best = (i, end)
                break
        if best:
            for k in range(best[0], best[1] + 1):
                keep[k] = False
            marks[best[0]] = "[Table %d: see the file in links]" % n_
            removed += 1
    out = []
    for k, l in enumerate(lines):
        if k in marks:
            out.append(marks[k])
        elif keep[k] and not (l.strip() == "" and out and out[-1].strip() == ""):
            out.append(l)
    return "\n".join(out).strip(), removed

def _header_row(rows):
    return all(v and not re.search(r"\d", v) and len(v) < 40 for v in rows[0])

def _write_request_xlsx(path, subject, html, shown, tables, msg, atts, forwarded=True):
    """The request as an Excel file in the email's order: each text line in column A, each table as a grid
    with borders where it appears. Same safety net as the PDF: if a request word is missing, return False
    (the row then links to the mail)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter
    att_by_cid = {}
    for a in msg.attachments:
        if (a.longFilename or "") in atts:
            cid = (getattr(a, "cid", None) or getattr(a, "contentId", None) or "")
            if cid:
                att_by_cid[str(cid).strip("<>").lower()] = a
    blocks, table_of, strong = _ordered_blocks(html, shown, tables, att_by_cid, forwarded)
    blocks = table_block(blocks, strong)
    if not any(k_ == "table" for k_, _ in blocks):
        return _pdf_fail("the tables could not be placed in the email's order")
    TABLE_BLOCKS[path] = [v for k_, v in blocks if k_ == "text"]
    thin = Side(style="thin", color="999999")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    ws = wb.active
    ws.title = "Request"
    widths, n_tab = {}, 0
    for kind, val in blocks:
        if kind == "text":
            ws.append([val])                       # one line per row; long lines spill to the right
            continue
        if kind != "table":
            continue
        tb = table_of[val]
        n_tab += 1
        rows, notes = tb["rows"], tb["notes"]
        if ws.max_row > 1 and ws.cell(ws.max_row, 1).value is not None:
            ws.append([])
        for n_ in notes:
            ws.append([n_])
            ws.cell(ws.max_row, 1).font = Font(italic=True, color="C00000")
        start = ws.max_row + 1
        for x in rows:
            ws.append(x)
        for (r0, c0, r1, c1) in tb.get("spans", []):
            ws.merge_cells(start_row=start + r0, start_column=c0 + 1, end_row=start + r1, end_column=c1 + 1)
        hdr = _header_row(rows)
        for i, row in enumerate(ws.iter_rows(min_row=start, max_row=ws.max_row, max_col=len(rows[0]))):
            for c in row:
                c.border = box
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if i == 0 and hdr:
                    c.font = Font(bold=True)
                    c.fill = PatternFill("solid", fgColor="DDEBF7")
                col_ = get_column_letter(c.column)     # merged cells have no column_letter
                widths[col_] = max(widths.get(col_, 8), min(len(str(c.value or "")), 60))
        ws.append([])
    for col, w in widths.items():
        ws.column_dimensions[col].width = w + 2
    wb.save(path)
    return True

def _pdf_font():
    """A font with accented letters if one is on this computer (Arial on Windows), else Helvetica."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    for reg, bold in ((r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
                      ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")):
        if os.path.exists(reg) and os.path.exists(bold):
            try:
                pdfmetrics.registerFont(TTFont("LeadSans", reg))
                pdfmetrics.registerFont(TTFont("LeadSans-Bold", bold))
                return "LeadSans", "LeadSans-Bold"
            except Exception:
                pass
    return "Helvetica", "Helvetica-Bold"

PDF_FALLBACK = [""]        # why the last in-order PDF could not be built (for check_links.py)
def _pdf_fail(reason):
    PDF_FALLBACK[0] = reason
    return False

def _write_combined_pdf(path, subject, html, shown, tables, msg, atts, forwarded=True):
    """One PDF in the email's order: request text, each table as a grid, each photo where it appears in the
    email, then the other attached photos and PDFs in attachment order.
    Returns False when it cannot be built safely (reportlab or pypdf missing, a PDF that is password-protected,
    damaged or a fillable form, a photo that cannot be read); the row then links to the mail."""
    try:
        from bs4 import BeautifulSoup, NavigableString, Comment as HtmlComment
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib import colors
        from reportlab.lib.utils import ImageReader
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage
        from pypdf import PdfReader, PdfWriter
        import logging
        logging.getLogger("pypdf").setLevel(logging.ERROR)
    except ImportError as exc:
        return _pdf_fail("library missing: %s (run: py -m pip install -r requirements.txt)" % exc)
    from xml.sax.saxutils import escape
    font, bold = _pdf_font()
    body_st = ParagraphStyle("b", fontName=font, fontSize=9.5, leading=12.5, spaceAfter=5)
    title_st = ParagraphStyle("t", fontName=bold, fontSize=12, leading=15, spaceAfter=8)
    cell_st = ParagraphStyle("c", fontName=font, fontSize=8, leading=10)
    head_st = ParagraphStyle("h", fontName=bold, fontSize=8, leading=10)
    note_st = ParagraphStyle("n", fontName=font, fontSize=8, leading=10, textColor=colors.HexColor("#C00000"))
    frame_w, frame_h = A4[0] - 72, A4[1] - 72

    att_by_name, att_by_cid = {}, {}
    for a in msg.attachments:
        n_ = a.longFilename or ""
        if n_ in atts:
            att_by_name.setdefault(n_, []).append(a)
            cid = (getattr(a, "cid", None) or getattr(a, "contentId", None) or "")
            if cid:
                att_by_cid[str(cid).strip("<>").lower()] = a

    def image_flow(data):
        img = ImageReader(io.BytesIO(data))
        w, h = img.getSize()
        scale = min(frame_w / w, (frame_h - 30) / h, 1.0)
        return RLImage(io.BytesIO(data), width=w * scale, height=h * scale)

    def table_flow(rows, notes, spans=(), a=0):
        """rows[a:a+len(rows)] of a table; spans are in whole-table row numbers."""
        rows = [list(x) for x in rows]
        sp = []
        for (r0, c0, r1, c1) in spans:
            n0, n1 = max(r0, a), min(r1, a + len(rows) - 1)
            if n0 > n1:
                continue
            if n0 != r0:                           # a span cut by a photo: its value goes into this part too
                rows[n0 - a][c0] = full_rows[r0][c0]
            if n1 > n0 or c1 > c0:
                sp.append(("SPAN", (c0, n0 - a), (c1, n1 - a)))
        out = [Paragraph(escape(n_), note_st) for n_ in notes]
        hdr = _header_row(rows)
        ncol = len(rows[0])
        lens = [max(min(len(x[j]), 50) for x in rows) + 4 for j in range(ncol)]
        widths = [frame_w * l_ / sum(lens) for l_ in lens]
        data = [[Paragraph(escape(v), head_st if (i == 0 and hdr) else cell_st) for v in x] for i, x in enumerate(rows)]
        t = Table(data, colWidths=widths, repeatRows=1 if hdr else 0)
        style = [("GRID", (0, 0), (-1, -1), 0.5, colors.grey), ("VALIGN", (0, 0), (-1, -1), "TOP")]
        if hdr:
            style.append(("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DDEBF7")))
        t.setStyle(TableStyle(style + sp))
        return out + [t, Spacer(1, 8)]

    # 1. the request in the email's order: text blocks, tables, inline photos
    blocks, table_of, strong = _ordered_blocks(html, shown, tables, att_by_cid, forwarded)
    blocks = table_block(blocks, strong)           # only the table part: the comment keeps the rest
    if not any(k_ == "table" for k_, _ in blocks):
        return _pdf_fail("the tables could not be placed in the email's order")
    TABLE_BLOCKS[path] = [v for k_, v in blocks if k_ == "text"]
    full_rows = []

    # 2. parts in order: story pages (text, tables split around their photos) and attached PDFs.
    #    Photos not placed inline (before the customer's message or after the closing line) go at the end,
    #    so nothing is dropped.
    parts, story, used = [], [], set()
    def put_img(cid):
        a = att_by_cid.get(cid)
        if a is None or id(a) in used:
            return []
        used.add(id(a))
        return [image_flow(a.data or b""), Spacer(1, 8)]
    for kind, val in blocks:
        if kind == "text":
            story.append(Paragraph(escape(val), body_st))
        elif kind == "img":
            story += put_img(val)
        else:
            tb = table_of[val]
            rows, start = tb["rows"], 0
            full_rows[:] = rows
            notes, spans = tb["notes"], tb.get("spans", [])
            for i in range(len(rows)):
                cids = [c for c in tb["imgs"].get(i, []) if c in att_by_cid]
                if cids:
                    story += table_flow(rows[start:i + 1], notes, spans, start)
                    notes = []
                    for c in cids:
                        story += put_img(c)
                    start = i + 1
            if start < len(rows):
                story += table_flow(rows[start:], notes, spans, start)
    for a in msg.attachments:                      # the other attached photos and PDFs, in attachment order
        n_ = a.longFilename or ""
        if n_ not in atts or id(a) in used:
            continue
        used.add(id(a))
        if _ext(n_) == "pdf":
            parts.append(("story", story))
            story = []
            parts.append(("pdf", a.data or b""))
        else:
            story += [Paragraph(escape(n_), note_st), image_flow(a.data or b""), Spacer(1, 8)]
    parts.append(("story", story))

    writer = PdfWriter()
    for kind, val in parts:
        if kind == "story":
            if not val:
                continue
            buf_pdf = io.BytesIO()
            SimpleDocTemplate(buf_pdf, pagesize=A4, leftMargin=36, rightMargin=36, topMargin=36,
                              bottomMargin=36, title=subject).build(val)
            reader = PdfReader(io.BytesIO(buf_pdf.getvalue()))
        else:
            reader = PdfReader(io.BytesIO(val))
            if reader.is_encrypted and not reader.decrypt(""):
                return _pdf_fail("an attached PDF is password-protected")
            if reader.get_fields():
                return _pdf_fail("an attached PDF is a fillable form")
        for page in reader.pages:
            writer.add_page(page)
    with open(path, "wb") as fh:
        writer.write(fh)
    return True

LINK_IMG = {"png", "jpg", "jpeg"}
def _ext(name):
    return name.rsplit(".", 1)[-1].lower() if "." in name else ""
def _safe(s):
    return re.sub(r"[^\w\-]+", "_", s)[:40].strip("_")
TABLE_HEADERS = {"line", "quantity", "qty", "uom", "unit", "price", "description", "item", "part", "delivery",
                 "fob", "inspection", "cage", "company", "selection", "nsn", "serial", "model", "tag", "amount",
                 "pr", "equip", "mfr", "drawing", "size", "material"}
def has_table(comment):
    """A table comes through as a run of column headers (one cell per line): three or more header words
    within 25 lines."""
    lines = [l.strip().lower() for l in (comment or "").split("\n")]
    for i in range(len(lines)):
        window = lines[i:i + 25]
        hits = set()
        for l in window:
            # a column header is a short line without a colon (not "Model: H25" or "Quantity: 1")
            if not l or ":" in l or len(l) > 40 or len(l.split()) > 4:
                continue
            for w in re.findall(r"[a-z#]+", l):
                if w in TABLE_HEADERS:
                    hits.add(w)
        if len(hits) >= 3:
            # a big table: at least BIG_TABLE_LINES short lines around the header words
            hdr = [j for j, l in enumerate(lines) if any(w in TABLE_HEADERS for w in re.findall(r"[a-z#]+", l))]
            lo, hi = min(hdr), max(hdr) + 25
            short = sum(1 for l in (comment or "").split("\n")[lo:hi] if l.strip() and len(l.strip()) < 40)
            if short >= BIG_TABLE_LINES:
                return True
    return False
def link_case(flag, atts, comment_len, table=False, html_tabs=0):
    """1 spam/check, 2 text short, 3 text long, 4 one file short, 5 one image short,
    6 several images only, 7 one file long, 8 several mixed files, 9 big table,
    10 several PDFs only (merged into one PDF), 11 tables only (table Excel file),
    12 tables with photos or PDFs (one PDF in the email's order)."""
    if flag != "No":
        return "1"
    if html_tabs:                 # real tables found in the email's HTML
        if not atts:
            return "11"           # tables only: one Excel file of the tables
        if all(_ext(a) in LINK_IMG or _ext(a) == "pdf" for a in atts):
            return "12"           # tables with photos or PDFs: one PDF in the email's order
        return "8"                # other file types: the mail
    if table:
        return "9"                # table in the mail: read it in the mail, not in the comment
    if not atts:
        return "2" if comment_len <= TEXT_ONLY_LIMIT else "3"
    if len(atts) == 1 and _ext(atts[0]) not in LINK_IMG and comment_len <= FILE_TEXT_LIMIT:
        return "4"
    if len(atts) == 1 and _ext(atts[0]) in LINK_IMG and comment_len <= FILE_TEXT_LIMIT:
        return "5"
    if len(atts) >= 2 and all(_ext(a) in LINK_IMG for a in atts) and comment_len <= FILE_TEXT_LIMIT and not table:
        return "6"
    if len(atts) >= 2 and all(_ext(a) == "pdf" for a in atts) and comment_len <= FILE_TEXT_LIMIT:
        return "10"               # several PDFs only: one merged PDF
    if len(atts) == 1:
        return "7"
    return "8"
def _mail_target(mail_name):
    return mail_name.replace("%", "%25").replace("#", "%23")
def _folder_key(subject, mail_name):
    return "%s_%s" % (_safe(subject)[:30], hashlib.md5(mail_name.encode("utf-8", "ignore")).hexdigest()[:6])
def _link_target(case, subject, atts, msg, mail_name, folder, extra=None):
    """Returns (text, relative target) for the links cell, or (None, None) for text-only rows."""
    if case in ("1", "3", "7", "8", "9"):
        return "Click Here", _mail_target(mail_name)
    if case in ("4", "5"):
        sub = os.path.join(folder, "attachments", _folder_key(subject, mail_name))
        for a in msg.attachments:
            if a.longFilename in atts and a.data:
                os.makedirs(sub, exist_ok=True)
                with open(os.path.join(sub, a.longFilename), "wb") as fh:
                    fh.write(a.data)
                return "Click Here", "attachments/%s/%s" % (_folder_key(subject, mail_name), a.longFilename)
        return None, None
    if case == "6":
        from PIL import Image
        pages = []
        for a in msg.attachments:
            if a.longFilename in atts and a.data and len(a.data) >= 5000:
                try:
                    pages.append(Image.open(io.BytesIO(a.data)).convert("RGB"))
                except Exception:
                    pass
        if len(pages) < 2:
            return None, None
        sub = os.path.join(folder, "attachments", _folder_key(subject, mail_name))
        os.makedirs(sub, exist_ok=True)
        pages[0].save(os.path.join(sub, "all_images.pdf"), save_all=True, append_images=pages[1:])
        return "Click Here", "attachments/%s/all_images.pdf" % _folder_key(subject, mail_name)
    if case in ("11", "12"):
        html, shown, tabs = extra
        key = _folder_key(subject, mail_name)
        sub = os.path.join(folder, "attachments", key)
        os.makedirs(sub, exist_ok=True)
        forwarded = bool(customer_start(re.sub(r"\r", "", msg.body or "").split("\n")))
        if case == "11":
            if _write_request_xlsx(os.path.join(sub, "request.xlsx"), subject, html, shown, tabs, msg, atts, forwarded):
                return "Click Here", "attachments/%s/request.xlsx" % key
            return "Click Here", _mail_target(mail_name)
        if _write_combined_pdf(os.path.join(sub, "request.pdf"), subject, html, shown, tabs, msg, atts, forwarded):
            return "Click Here", "attachments/%s/request.pdf" % key
        return "Click Here", _mail_target(mail_name)
    if case == "10":
        # every PDF must merge; if pypdf is missing or any PDF cannot be read, link the mail so nothing is hidden
        try:
            from pypdf import PdfReader, PdfWriter
            import logging
            logging.getLogger("pypdf").setLevel(logging.ERROR)     # no console noise from damaged PDFs
        except ImportError:
            return "Click Here", _mail_target(mail_name)
        writer, merged = PdfWriter(), 0
        for a in msg.attachments:
            if a.longFilename in atts and _ext(a.longFilename) == "pdf":
                try:
                    reader = PdfReader(io.BytesIO(a.data or b""))
                    if reader.is_encrypted and not reader.decrypt(""):
                        return "Click Here", _mail_target(mail_name)
                    if reader.get_fields():        # a fillable form can lose its filled-in values when merged
                        return "Click Here", _mail_target(mail_name)
                    for page in reader.pages:
                        writer.add_page(page)
                    merged += 1
                except Exception:
                    return "Click Here", _mail_target(mail_name)
        if merged < 2:
            return "Click Here", _mail_target(mail_name)
        sub = os.path.join(folder, "attachments", _folder_key(subject, mail_name))
        os.makedirs(sub, exist_ok=True)
        with open(os.path.join(sub, "all_pdfs.pdf"), "wb") as fh:
            writer.write(fh)
        return "Click Here", "attachments/%s/all_pdfs.pdf" % _folder_key(subject, mail_name)
    return None, None
LINK_HEADER_COMMENT = 'Please click on "Click Here" to view the customers request.'

# ---------- brand and lead source ----------
BRAND_PATTERNS = {
    "Hydra Cell": re.compile(r"\bhydra[\s\-]?cell\b", re.I),
    "Vector": re.compile(r"\bvector\b(?!\s+graphics?\b)", re.I),
    "Stan-Cor": re.compile(r"\bstan[\s\-]?cor\b", re.I),
}
def pick_brand(subject, comment, flag):
    """Brand from the subject and comment text only. One brand found -> that brand; several -> blank;
    none -> Hydra Cell. Mails marked Spam (Yes) -> blank."""
    if flag == "Yes":
        return ""
    text = (subject or "") + " " + (comment or "")
    found = [name for name, pat in BRAND_PATTERNS.items() if pat.search(text)]
    if len(found) > 1:
        return ""
    if len(found) == 1:
        return found[0]
    return DEFAULT_BRAND

_CHAR_FIX = {**dict.fromkeys(map(ord, "\u00a0\u2007\u2009\u202f\u3000"), " "), **dict.fromkeys(map(ord, "\u200b\u200c\u200d\u2060\ufeff"), None)}
def _clean_chars(text):
    """Non-breaking spaces become normal spaces; zero-width characters are removed."""
    return (text or "").translate(_CHAR_FIX)
def _cap_lines(text, cap=3000):
    """Lines longer than the cap (pasted blobs) are cut for field reading only; the sheet keeps the full text."""
    return "\n".join(l if len(l) <= cap else l[:cap] for l in text.split("\n"))

def _save_unique(wb, path):
    """Save the workbook; if the file is locked (open in Excel), save as name_1, name_2 ... instead."""
    base, ext = os.path.splitext(path)
    last = None
    for n in range(0, 20):
        target = path if n == 0 else "%s_%d%s" % (base, n, ext)
        try:
            wb.save(target)
            if n:
                print("Note: %s was locked or not writable, saved as %s" % (os.path.basename(path), os.path.basename(target)))
            return target
        except OSError as exc:
            last = exc
    raise last
def _print_summary(header, rows, failed, link_fallbacks):
    """Console summary: a sudden rise in blank fields means a sender changed their format."""
    col = {h: i for i, h in enumerate(header)}
    flags = [r[col["spam_flag"]] for r in rows]
    print("Run summary (script v%s): %d rows | Spam %d | Check %d | Not spam %d"
          % (SCRIPT_VERSION, len(rows), flags.count("Yes"), flags.count("Check"), flags.count("No")))
    watch = ["first_name", "last_name", "title", "phone", "company", "address", "city", "state", "zip", "country"]
    live = [r for r in rows if r[col["spam_flag"]] != "Yes"]
    print("Blank fields (spam rows excluded): " + ", ".join("%s %d" % (f, sum(1 for r in live if not r[col[f]])) for f in watch))
    if failed:
        print("Could not read %d file(s) (a Check row was written for each):" % len(failed))
        for n, why in failed:
            print("   %s  (%s)" % (n, why))
    if link_fallbacks:
        print("Link fell back to the mail for %d row(s) because a saved file could not be written." % len(link_fallbacks))

def main(folder):
    files = sorted(glob.glob(os.path.join(folder, "*.msg")))
    if not files:
        print("No .msg files found in:", folder); return
    rows, skipped, failed = [], [], []
    link_fallbacks = []
    kept_words = []
    link_inputs = []
    def process(path):
        msg = extract_msg.Message(path)
        body = _clean_chars(msg.body or "")
        _w = _dedupe_words(body)
        _subj_key = re.sub(r"[^a-z0-9]", "", re.sub(r"^(fw|re)\s*:\s*", "", (msg.subject or "").strip(), flags=re.I).lower())
        _who = customer_header(body, msg)[1]
        _dup = None
        for _ks, _kw, _kname, _kwho in kept_words:
            if _ks == _subj_key and (_kw == _w or (len(_w) > 20 and _kwho == _who and difflib.SequenceMatcher(None, _kw, _w, autojunk=False).ratio() >= 0.97)):
                _dup = _kname; break
        if _dup:
            skipped.append((os.path.basename(path), _dup)); return

        lines = re.sub(r"\r", "", body).split("\n")
        subject = clean_subject(msg.subject)
        comment_full = full_text(body)
        comment = _cap_lines(comment_full)
        header_name, email, recips = customer_header(body, msg)
        sender_note = ""
        if email and WANNER_RE.search(email):          # the forwarder was picked up, not the customer
            email = ""
            sender_note = "Customer sender not found in the forwarded text (header not recognised) - check"
        sig, name_idx, signed, title_on_line = signature_block(comment, header_name, email, recips)

        name = pick_name(header_name, signed, email)
        if name and (re.search(r"[|\[\]/:@0-9]", name) or LEGAL.search(name) or len(name.split()) > 4):
            name = ""
        first, last = (name.rsplit(" ", 1) if " " in name else (name, "")) if name else ("", "")
        title = pick_title(sig, title_on_line, comment, name_idx)
        phone = pick_phone(sig, comment, subject)
        company, company_note = pick_company(sig, comment, header_name, email, title, name)
        (address, city, state, zip_, country), routing_source = pick_address(comment, sig, phone)
        country_note = ""
        if not country:
            country = country_from_domain(email)
            if country:
                country_note = "Country from email domain - check"

        direct = not is_forwarded(lines)
        d, t, arrival_box = arrival(msg)
        atts, skipped_logos = real_attachments(msg)
        upstream = bool(re.search(r"\*\*\*SPAM\*\*\*", msg.subject or ""))
        has_code = bool(CODE_RE.search(comment + " " + subject))
        def _root(host):
            p = host.lower().split(".")
            return ".".join(p[-2:]) if len(p) >= 2 else host.lower()
        hosts = re.findall(r"https?://([^/\s\)\]>\"]+)", body + " " + " ".join(re.findall(r"<(https?://[^>]+)>", body)))
        sender_root = _root(email.split("@")[-1]) if "@" in email else ""
        link_mismatch = bool(hosts) and any(_root(h) != sender_root for h in hosts)
        flag, score, reasons = score_spam(subject, comment, email, direct, upstream, link_mismatch)
        has_req = bool(REQUEST_RE.search(subject + " " + comment)) or bool(CODE_RE_D.search(subject + " " + comment))
        if flag == "No" and direct and not has_req and not atts:
            flag = "Yes"; reasons = list(reasons) + ["no request, sent directly, no attachment"]

        notes = []
        if sender_note:
            notes.append(sender_note)
        if flag != "No":
            notes.append("Spam score %d: %s" % (score, ", ".join(reasons)))
        if flag == "Yes" and len(PHISH_WORDS.findall(comment + " " + subject)) >= 2:
            notes.append("Phishing - do not click links; report to IT")
        if not d:
            notes.append("Arrival time not found in headers - check")
        elif arrival_box != "wannerleads@wannerleads.com":
            notes.append("Time is arrival at %s (not wannerleads)" % arrival_box)
        if not company:
            notes.append("Company not found - confirm")
        elif company_note == "from domain":
            notes.append("Company from domain - check")
        if country_note:
            notes.append(country_note)
        if email.split("@")[-1] in FREE_MAIL:
            notes.append("Free-mail sender")
        if re.search(r"discontinued", comment, re.I):
            notes.append("Item marked discontinued")
        if FEDERAL.search(comment):
            notes.append("Federal solicitation - confirm before quoting")
        if re.search(r"urgent|asap|production down|time-sensitive", comment, re.I):
            notes.append("Urgent request")
        if re.search(r"reminder", subject + " " + comment, re.I):
            notes.append("Reminder - check earlier reply")
        if any(re.search(r"\.(jpg|jpeg|png)$", a, re.I) for a in atts):
            notes.append("Photo attached - read model/serial from image")
        if skipped_logos:
            notes.append("Logo skipped: " + ", ".join(skipped_logos))
        if not has_code and flag == "No":
            notes.append("No Wanner model or part number in text - confirm product")
        if non_english(comment):
            notes.append("Non-English text - check translation")
        if direct and flag == "No":
            notes.append("Sent directly to leads mailbox")

        if atts:
            notes.append("Files: " + "; ".join(atts))
        shown = request_text(body) or comment_full
        try:
            html = _html_of(msg)
            tabs = html_tables(html, shown) if html else []
        except Exception:
            html, tabs = "", []
        brand_value = pick_brand(subject, comment, flag)
        _row = [subject, (d + " " + t).strip(), first, last, title, email, phone, company,
                     address, city, state, zip_, country,
                     LEAD_SOURCE_1, LEAD_SOURCE_2, brand_value,
                     shown, flag,
                     " | ".join([decide(subject, comment, flag, "; ".join(reasons), bool(atts))] + notes)]
        _link = (subject, atts, len(comment_full), flag, msg, os.path.basename(path), has_table(comment),
                 (html, shown, tabs))
        rows.append(_row); link_inputs.append(_link)     # both lists grow together
        kept_words.append((_subj_key, _w, os.path.basename(path), _who))

    for path in files:
        try:
            process(path)
        except Exception as exc:       # keep the lead: a Check row with a mail link, never a silent loss
            name = os.path.splitext(os.path.basename(path))[0]
            failed.append((os.path.basename(path), "%s: %s" % (type(exc).__name__, str(exc)[:80])))
            rows.append([name, "", "", "", "", "", "", "", "", "", "", "", "", LEAD_SOURCE_1, LEAD_SOURCE_2, "", "", "Check",
                         "Check: file could not be read automatically (%s) - open the mail and enter the details by hand" % type(exc).__name__])
            link_inputs.append((name, [], 0, "Check", None, os.path.basename(path), False, ("", "", [])))

    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.comments import Comment
    out = os.path.join(folder, "leads_%s.xlsx" % date.today().isoformat())
    header = ["subject", "received_datetime", "first_name", "last_name", "title", "email", "phone", "company",
              "address", "city", "state", "zip", "country",
              "lead_source_1", "lead_source_2", "brand",
              "comment", "spam_flag", "notes", "links"]
    wb = Workbook(); ws = wb.active; ws.title = "Leads"
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
        c.alignment = Alignment(wrap_text=True, vertical="top")
    link_idx = header.index("links") + 1
    ws.cell(1, link_idx).comment = Comment(LINK_HEADER_COMMENT, "", width=320, height=60)
    for r, li in zip(rows, link_inputs):
        subject_, atts_, clen, flag_, msg_, mail_name, table_, extra_ = li
        ws.append(list(r) + [""])
        rr = ws.max_row
        case = link_case(flag_, atts_, clen, table_, len(extra_[2]))
        try:
            text, target = _link_target(case, subject_, atts_, msg_, mail_name, folder, extra_)
        except Exception:                 # e.g. a saved file is open in a viewer: fall back to the mail link
            text, target = "Click Here", _mail_target(mail_name)
            link_fallbacks.append(subject_)
        if case in ("11", "12") and target and not target.lower().endswith(".msg"):
            ccell = ws.cell(rr, header.index("comment") + 1)
            texts = TABLE_BLOCKS.get(os.path.join(folder, *target.split("/")), [])
            ccell.value = strip_block(ccell.value, extra_[2], texts)[0] or ccell.value
        cell = ws.cell(rr, link_idx)
        if text:
            cell.value = text
            cell.hyperlink = target
            cell.font = Font(color="0563C1", underline="single")
    # brand dropdown: the formatter can choose a brand where the rules could not decide
    from openpyxl.worksheet.datavalidation import DataValidation
    brand_col = get_column_letter(header.index("brand") + 1)
    dv = DataValidation(type="list", formula1='"Hydra Cell,Vector,Stan-Cor"', allow_blank=True,
                        showErrorMessage=True, errorTitle="Brand",
                        error="Choose Hydra Cell, Vector or Stan-Cor.", promptTitle="Brand",
                        prompt="Choose a brand from the list if the rules could not decide.")
    ws.add_data_validation(dv)
    dv.add("%s2:%s%d" % (brand_col, brand_col, max(ws.max_row, 2)))
    wrap_cols = {header.index("comment") + 1, header.index("notes") + 1}
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=(c.column in wrap_cols), vertical="top")
    widths = {"subject": 40, "title": 28, "email": 30, "phone": 18, "company": 28, "address": 30,
              "comment": 70, "notes": 70, "links": 16}
    for i_, h_ in enumerate(header, 1):
        ws.column_dimensions[get_column_letter(i_)].width = widths.get(h_, 14)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    out = _save_unique(wb, out)
    print("Wrote %d rows to %s" % (len(rows), out))
    _print_summary(header[:-1], rows, failed, link_fallbacks)
    if skipped:
        print("Skipped %d duplicate file(s):" % len(skipped))
        for n, original in skipped:
            print("   %s  (same text as %s)" % (n, original))

if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else DEFAULT_FOLDER)
