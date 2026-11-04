# Cadre Quote Emails → Excel

A Streamlit app that takes Cadre quote emails (`.msg`), reads the quote PDF attached to each
one, and downloads a single combined Excel file in the client's 68-column template. The 20
green columns are filled; all other columns are left blank.

## Run it
```
pip install -r requirements.txt
streamlit run cadre_app.py
```
Upload one or more `.msg` files (multi-select works), check the preview (all 68 columns, no
index column), then click **Download Excel file**, **Download CSV (UTF-8)**, or
**Download quote PDFs (ZIP)**. The ZIP holds the quote PDFs the data was extracted from, named
like the PDF column in the Excel (`Cadre Wire Group_<QuoteNumber>.pdf`). Other attachments (spec sheets etc.) are not included. Make sure no file named `random.py` sits in the project folder,
because it breaks Python's own `random` module.

## Where each column comes from
| Column | Source |
|---|---|
| ReferralEmail | Sender of the `.msg` (lowercased). Blank if unreadable |
| Brand | Always `Cadre Wire Group` |
| QuoteNumber / QuoteDate | Top right of the PDF (`Quote`, `Date`) |
| Company, Address, City, State, ZipCode | "Quoted For" block (never Ship To), copied exactly as printed, except City (see below) |
| County | Blank |
| Country | Always `USA` (USA / US / United States of America all become USA; blank becomes USA for US states) |
| FirstName / LastName | "Contact" name in the PDF header. First word = FirstName, the rest = LastName. ALL-CAPS names become Title Case |
| item_id | Item code on the first line of each line item |
| item_desc | Every line under the item code, joined with ", ". Blank if none. Lead-time notes are kept |
| UnitPrice | Price with the unit suffix (MFT, EAC, FT...) removed. Real decimals are kept |
| TotalSales | Extension |
| QuoteValidDate | "Quote Good Through" date |
| CustomerNumber | "Customer" number on the PDF |
| PDF | `Cadre Wire Group_<QuoteNumber>.pdf` |

## Rules
- One row per line item. If tax is greater than 0, an extra `TAX` row is added directly under
  that quote's items, with the amount in TotalSales only (item_desc and UnitPrice blank).
- QuoteDate and QuoteValidDate are real Excel dates shown as MM/DD/YYYY.
- ZipCode is stored as text exactly as printed, so leading zeros and ZIP+4 are kept.
- Address, State and ZipCode are never changed. City is Title-cased by `cadre_app.py` (ALL-CAPS or all-lowercase words; mixed-case words are kept). Country follows the USA rule.
- Company is copied as printed. A sidebar option can Title-case ALL-CAPS company names.
- Multi-page PDFs are read in full. Duplicate quotes are kept, not skipped.

## Built-in checks
If `cadre_parser.py` on the server is older than the app expects (for example it was not replaced
when the app was updated), the page shows a red message and stops instead of exporting wrong data.
Nothing is shown when the files match.

The app shows a warning when a PDF has no line items, is missing the quote number, valid date,
customer number or address, or when the line items do not add up to the PDF's product total
(which would mean a line item was missed).
