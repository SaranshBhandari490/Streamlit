# Grissinger Johnson Sales – quote emails to Excel

Upload Outlook `.msg` quote emails. The app finds the quote PDF in each email,
fills the 24 highlighted columns of the GJ template (52 columns), and offers
three downloads: Excel, CSV (UTF-8) and a ZIP of the quote PDFs.

## Files
| File | Purpose |
|---|---|
| `gj_app.py` | Streamlit page (main file) |
| `gj_parser.py` | All reading and extraction rules (`PARSER_VERSION`) |
| `gj_accounts.csv` | Accounts list used for ReferralEmail / Company / Distiributor |
| `requirements.txt` | streamlit, pdfplumber, pandas, openpyxl |

Keep all four in the same (top) folder of the repo. Main file: `gj_app.py`.
No `extract-msg` is needed: the .msg reader is built into `gj_parser.py`.

## Which emails are processed
Only emails sent **To** an enabled contact. Currently: Kyle Helmbrecht
(khelmbrecht@vanmeterinc.com). Others are listed as "not an enabled contact".
To add a contact later, add one line to `ENABLED_CONTACTS` in `gj_parser.py`.

## Where each column comes from
| Column | Source |
|---|---|
| ReferralEmail, Company, Distiributor | PDF "QUOTE FOR" company + city, looked up in `gj_accounts.csv` (Van Meter Inc. + Cottage Grove -> Van Meter Cottage Grove). No match -> blank + warning |
| Brand | Always "Grissinger Johnson Sales" |
| ReceivedDateTime, QuoteDate | PDF "PREPARED ON" (Excel date, MM/DD/YYYY) |
| QuoteNumber | PDF "QUOTE #" (top right) |
| Address, City, State, ZipCode | Contact's email signature, as printed (ZipCode stored as text) |
| Country | USA when the signature state is a US state |
| ContactName, ContactEmail | Email "To" recipient |
| ContactPhone | Signature phone (P./Phone/Office first, then M./Mobile), as NNN-NNN-NNNN |
| part Number, item_desc | The "PART: description" line under each quote item |
| Quantity, UnitPrice, TotalSales | Quantity, Net Price, Net Total of each item |
| PDF | Grissinger Johnson Sales_<QuoteNumber>.pdf (same name used in the ZIP) |
| Principal | Manufacturer name at the top left of the PDF |
| inside_sales_email | Sender of the email |
| PhoneResearched, QuoteExpiryDate, others | Blank |

## Checks and warnings
* PDFs that aren't quotes (cutsheets, spec sheets) are ignored.
* Warns when the line items don't add up to the PDF Net Total.
* Warns when the signature address/phone, Quote #, Prepared On, or account match is missing.
* Duplicate uploads keep their rows; the ZIP holds each PDF once.
* If `gj_parser.py` is older than the app expects, the page stops with a red message.
