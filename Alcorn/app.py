import hashlib
import io
import pdfplumber
import streamlit as st
import pandas as pd

import quote_parser
from quote_parser import parse_pdf, build_workbook, build_pdf_zip, ALL_COLUMNS, PARSER_VERSION, debug_address_blocks
from msg_reader import read_msg, iter_pdf_attachments, iter_all_attachments, MsgError

st.set_page_config(page_title="Alcorn Quote → Excel", layout="wide")

st.title("Alcorn Quotation Mail → Excel")
st.write(
    "Upload one or more Outlook mails (.msg) that have Alcorn quotation PDFs "
    "attached. Every PDF inside each mail is parsed and appended as rows into "
    "a single Excel file matching your export template (57 columns). Only the "
    "fields that exist on the PDF (highlighted in yellow, same as your sample) "
    "are filled in — everything else is left blank for you to complete. "
    "Plain PDF files can still be uploaded too."
)

st.caption(f"Parser version: {PARSER_VERSION}  |  pdfplumber {pdfplumber.__version__}  |  file: {quote_parser.__file__}")

uploaded_files = st.file_uploader(
    "Upload .msg mail(s) or PDF quotation(s)",
    type=["msg", "pdf"],
    accept_multiple_files=True,
)

if uploaded_files:
    # ---- Step 1: turn every upload into a flat list of PDFs -----------------
    # sources: (mail_name, pdf_name, pdf_bytes)
    sources = []
    errors = []
    mail_summary = []  # one line per uploaded file
    attachment_log = []  # every attachment seen, and what was done with it
    seen_hashes = {}   # sha1 of PDF bytes -> label of first occurrence

    for f in uploaded_files:
        raw = f.getvalue()
        if f.name.lower().endswith(".msg"):
            try:
                mail = read_msg(raw)
            except (MsgError, Exception) as e:
                errors.append(f"{f.name}: could not read the mail ({e})")
                continue
            pdfs = list(iter_pdf_attachments(mail))
            pdf_names = {n for n, _ in pdfs}
            for att_name, att_size in iter_all_attachments(mail):
                if att_name not in pdf_names:
                    attachment_log.append({
                        "Mail file": f.name, "Attachment": att_name,
                        "Size (KB)": round(att_size / 1024, 1),
                        "Result": "Ignored (not a PDF: logo / signature / image / other file)",
                    })
            if not pdfs:
                errors.append(f"{f.name}: no PDF attachments found in this mail.")
            added = 0
            for pdf_name, pdf_bytes in pdfs:
                digest = hashlib.sha1(pdf_bytes).hexdigest()
                if digest in seen_hashes:
                    errors.append(
                        f"{f.name} → {pdf_name}: identical to {seen_hashes[digest]}; skipped as a duplicate."
                    )
                    continue
                seen_hashes[digest] = f"{f.name} → {pdf_name}"
                sources.append((f.name, pdf_name, pdf_bytes))
                added += 1
            mail_summary.append({
                "Mail file": f.name,
                "Subject": mail["subject"],
                "From": mail["sender"],
                "Date": mail["date"],
                "PDFs found": len(pdfs),
                "PDFs used": added,
            })
        else:
            digest = hashlib.sha1(raw).hexdigest()
            if digest in seen_hashes:
                errors.append(f"{f.name}: identical to {seen_hashes[digest]}; skipped as a duplicate.")
                continue
            seen_hashes[digest] = f.name
            sources.append(("(uploaded PDF)", f.name, raw))

    if mail_summary:
        st.subheader(f"Mails read ({len(mail_summary)})")
        st.dataframe(pd.DataFrame(mail_summary), use_container_width=True)

    if st.checkbox("Show debug info (what the parser read from Sold To / Ship To)"):
        st.caption(f"Parser file: {quote_parser.__file__}")
        for mail_name, pdf_name, pdf_bytes in sources:
            try:
                info = debug_address_blocks(io.BytesIO(pdf_bytes))
                st.write(f"**{pdf_name}** ({mail_name}) — divider at x={info['x_mid']}")
                st.write("Sold To lines:", info["sold_lines"])
                st.write("Ship To lines:", info["ship_lines"])
            except Exception as e:
                st.write(f"{pdf_name}: debug failed ({e})")

    # ---- Step 2: parse each PDF with the unchanged quotation rules ---------
    all_rows = []
    source_pdfs = []  # (name, bytes) of every PDF that produced data

    for mail_name, pdf_name, pdf_bytes in sources:
        label = pdf_name if mail_name == "(uploaded PDF)" else f"{mail_name} → {pdf_name}"
        try:
            rows = parse_pdf(io.BytesIO(pdf_bytes), pdf_name)
            # A PDF with no line items AND no Alcorn quote number is not an
            # Alcorn quotation (spec sheet, drawing, other company's quote...).
            # Skip it instead of adding an empty row, and list it below.
            if rows and not any(r.get("item_id") for r in rows) and not rows[0].get("QuoteNumber"):
                attachment_log.append({
                    "Mail file": mail_name, "Attachment": pdf_name,
                    "Size (KB)": round(len(pdf_bytes) / 1024, 1),
                    "Result": "Skipped: PDF is not in the Alcorn quotation layout (spec sheet, other format, etc.)",
                })
                continue
            if not rows:
                errors.append(f"{label}: no line items found — check the PDF layout.")
            all_rows.extend(rows)
            if rows:
                # same name as in the Excel file's PDF column
                source_pdfs.append((rows[0]["PDF"], pdf_bytes))
        except Exception as e:
            errors.append(f"{label}: failed to parse ({e})")

    if attachment_log:
        st.subheader(f"Other attachments not used ({len(attachment_log)})")
        st.caption("Nothing is dropped silently: these files were in the mail but did not produce rows.")
        st.dataframe(pd.DataFrame(attachment_log), use_container_width=True)

    if errors:
        st.warning("Some files had issues:\n\n" + "\n".join(f"- {e}" for e in errors))

    if all_rows:
        df = pd.DataFrame(all_rows, columns=ALL_COLUMNS)

        st.subheader(f"Preview ({len(df)} row(s) from {len(source_pdfs)} PDF(s) in {len(uploaded_files)} file(s))")
        st.dataframe(df, use_container_width=True)

        # "Needs review": values that may be wrong, e.g. a Reference that isn't
        # a person's name. In the Excel file these cells get an orange fill and
        # a comment.
        review_rows, seen = [], set()
        for r in all_rows:
            for col, msg in r.get("_review", []):
                key = (r["PDF"], col, msg)
                if key not in seen:
                    seen.add(key)
                    review_rows.append({"PDF": r["PDF"], "Column": col, "Note": msg})
        if review_rows:
            st.subheader(f"Needs review ({len(review_rows)})")
            st.caption("These cells get an orange fill and a comment in the downloaded Excel file.")
            st.dataframe(pd.DataFrame(review_rows), use_container_width=True)

        buffer = build_workbook(all_rows)
        zip_buffer = build_pdf_zip(source_pdfs)

        col_excel, col_zip = st.columns(2)
        with col_excel:
            st.download_button(
                label="Download combined Excel file",
                data=buffer,
                file_name="Alcorn_combined_export.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        with col_zip:
            st.download_button(
                label=f"Download source PDFs (zip, {len(source_pdfs)} file(s))",
                data=zip_buffer,
                file_name="Alcorn_source_PDFs.zip",
                mime="application/zip",
            )
    else:
        st.error("No data could be extracted from the uploaded file(s).")
else:
    st.info("Upload one or more .msg mails (or PDF quotations) to get started.")
