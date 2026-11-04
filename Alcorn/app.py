import io
import pdfplumber
import streamlit as st
import pandas as pd

import quote_parser
from quote_parser import parse_pdf, build_workbook, build_pdf_zip, ALL_COLUMNS, PARSER_VERSION, debug_address_blocks

st.set_page_config(page_title="Alcorn Quote → Excel", layout="wide")

st.title("Alcorn Quotation PDF → Excel")
st.write(
    "Upload one or more Alcorn quotation PDFs. Each will be parsed and "
    "appended as rows into a single Excel file matching your export "
    "template (57 columns). Only the fields that exist on the PDF "
    "(highlighted in yellow, same as your sample) are filled in — "
    "everything else is left blank for you to complete."
)

st.caption(f"Parser version: {PARSER_VERSION}  |  pdfplumber {pdfplumber.__version__}  |  file: {quote_parser.__file__}")

uploaded_files = st.file_uploader(
    "Upload PDF quotation(s)",
    type=["pdf"],
    accept_multiple_files=True,
)

if uploaded_files:
    if st.checkbox("Show debug info (what the parser read from Sold To / Ship To)"):
        st.caption(f"Parser file: {quote_parser.__file__}")
        for f in uploaded_files:
            try:
                info = debug_address_blocks(io.BytesIO(f.getvalue()))
                st.write(f"**{f.name}** — divider at x={info['x_mid']}")
                st.write("Sold To lines:", info["sold_lines"])
                st.write("Ship To lines:", info["ship_lines"])
            except Exception as e:
                st.write(f"{f.name}: debug failed ({e})")

    all_rows = []
    errors = []
    source_pdfs = []  # (name, bytes) of every PDF that produced data

    for f in uploaded_files:
        try:
            file_bytes = io.BytesIO(f.getvalue())
            rows = parse_pdf(file_bytes, f.name)
            if not rows:
                errors.append(f"{f.name}: no line items found — check the PDF layout.")
            all_rows.extend(rows)
            if rows:
                # same name as in the Excel file's PDF column
                source_pdfs.append((rows[0]["PDF"], f.getvalue()))
        except Exception as e:
            errors.append(f"{f.name}: failed to parse ({e})")

    if errors:
        st.warning("Some files had issues:\n\n" + "\n".join(f"- {e}" for e in errors))

    if all_rows:
        df = pd.DataFrame(all_rows, columns=ALL_COLUMNS)

        st.subheader(f"Preview ({len(df)} row(s) from {len(uploaded_files)} PDF(s))")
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
    st.info("Upload one or more PDF quotations to get started.")
