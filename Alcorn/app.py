import io
import streamlit as st
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

from pdf_parser import parse_pdf, ALL_COLUMNS, HIGHLIGHT_COLUMNS

st.set_page_config(page_title="Alcorn Quote → Excel", layout="wide")

st.title("Alcorn Quotation PDF → Excel")
st.write(
    "Upload one or more Alcorn quotation PDFs. Each will be parsed and "
    "appended as rows into a single Excel file matching your export "
    "template (57 columns). Only the fields that exist on the PDF "
    "(highlighted in yellow, same as your sample) are filled in — "
    "everything else is left blank for you to complete."
)

uploaded_files = st.file_uploader(
    "Upload PDF quotation(s)",
    type=["pdf"],
    accept_multiple_files=True,
)

if uploaded_files:
    all_rows = []
    errors = []

    for f in uploaded_files:
        try:
            file_bytes = io.BytesIO(f.getvalue())
            rows = parse_pdf(file_bytes, f.name)
            if not rows:
                errors.append(f"{f.name}: no line items found — check the PDF layout.")
            all_rows.extend(rows)
        except Exception as e:
            errors.append(f"{f.name}: failed to parse ({e})")

    if errors:
        st.warning("Some files had issues:\n\n" + "\n".join(f"- {e}" for e in errors))

    if all_rows:
        df = pd.DataFrame(all_rows, columns=ALL_COLUMNS)

        st.subheader(f"Preview ({len(df)} row(s) from {len(uploaded_files)} PDF(s))")
        st.dataframe(df, use_container_width=True)

        # Build the Excel file with the same yellow highlighting on the
        # auto-filled columns as your original template.
        wb = Workbook()
        ws = wb.active
        ws.title = "Combined"

        yellow = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")

        for col_idx, col_name in enumerate(ALL_COLUMNS, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            if col_name in HIGHLIGHT_COLUMNS:
                cell.fill = yellow

        for row_idx, row in enumerate(df.itertuples(index=False), start=2):
            for col_idx, value in enumerate(row, start=1):
                ws.cell(row=row_idx, column=col_idx, value=value)

        # Reasonable column widths
        for col_idx, col_name in enumerate(ALL_COLUMNS, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = max(12, min(35, len(col_name) + 2))

        buffer = io.BytesIO()
        wb.save(buffer)
        buffer.seek(0)

        st.download_button(
            label="Download combined Excel file",
            data=buffer,
            file_name="Alcorn_combined_export.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.error("No data could be extracted from the uploaded file(s).")
else:
    st.info("Upload one or more PDF quotations to get started.")
