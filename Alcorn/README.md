# Alcorn Quotation PDF → Excel

A Streamlit app that lets you upload one or more Alcorn quotation PDFs and
downloads a single combined Excel file shaped like your export template
(57 columns), with the 19 auto-fillable fields populated and highlighted
in yellow, same as your sample.

## Auto-filled columns
ReferralManagerCode, Brand, QuoteNumber, QuoteDate, Customer Number/ID,
Company, Address, City, State, ZipCode, Country, FirstName, LastName,
item_id, item_desc, Quantity, Unit Price, TotalSales, PDF

All other columns are included but left blank for you to fill in.

## How to run it

1. Install dependencies (Python 3.9+ recommended):
   ```
   pip install -r requirements.txt
   ```
2. Start the app:
   ```
   streamlit run app.py
   ```
3. A browser tab will open. Use the file uploader to select one or more
   PDF quotations (multi-select is supported — hold Ctrl/Cmd while
   choosing files, or drag a batch in), then click **Download combined
   Excel file**.

## Notes / limitations
- The parser is tuned to Alcorn's standard quotation layout (the sample
  you shared: Sold To / Ship To / Reference-PO-Customer No.-Salesperson-
  Order Date row / item table). If a PDF uses a noticeably different
  layout, some fields may come back blank — you'll see a warning in the
  app listing any file that couldn't be parsed, and you can fill those
  rows in manually.
- One row is created per line item on each quotation.
- If you regularly get quotes in a different layout, send me a sample
  and I can extend the parser to handle it too.
