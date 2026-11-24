import re

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Cadre Quote Emails → Excel", layout="wide")

# Safety check: this page needs a recent cadre_parser.py. If the parser file on the server is
# older (e.g. it was not replaced when the app was updated), stop with a clear message
# instead of exporting wrong data. Nothing is shown when the parser is up to date.
MIN_PARSER_VERSION = (2, 10)

import cadre_parser  # noqa: E402


def _version_tuple(value):
    try:
        return tuple(int(part) for part in str(value).split("."))
    except ValueError:
        return (0,)


if _version_tuple(getattr(cadre_parser, "PARSER_VERSION", "0")) < MIN_PARSER_VERSION:
    st.error(
        "cadre_parser.py on this server is outdated, so the results would be wrong. "
        "Replace cadre_parser.py with the latest version, commit, and reboot the app.\n\n"
        f"Found parser version: {getattr(cadre_parser, 'PARSER_VERSION', 'none (no version in file)')} "
        f"(needs {'.'.join(map(str, MIN_PARSER_VERSION))} or newer)\n\n"
        f"Loaded from: {getattr(cadre_parser, '__file__', 'unknown')}"
    )
    st.stop()

from cadre_parser import ALL_COLUMNS, build_pdf_zip, build_workbook, parse_msg_bytes  # noqa: E402


def title_city(city):
    """City in Title Case. Words in ALL CAPS or all lowercase are converted;
    words already in mixed case (e.g. McAllen) are left as they are."""
    if not isinstance(city, str):
        return city

    def fix(word):
        if word.isupper() or word.islower():
            w = word.title()
            return re.sub(r"(?<=[a-z])'([A-Z])\b", lambda m: "'" + m.group(1).lower(), w)
        return word

    return " ".join(fix(w) for w in city.split())


st.title("Cadre Quote Emails → Excel")
st.write(
    "Upload one or more Cadre quote emails (.msg). The quote PDF attached to each email is read, "
    "and all rows are combined into one Excel file in the client template. The 20 green "
    "columns are filled; every other column is left blank."
)
with st.sidebar:
    st.header("Options")
    title_case = st.checkbox(
        "Title-case ALL-CAPS Company names",
        value=False,
        help="Off by default: Company is copied exactly as printed. When on, an ALL-CAPS company "
             "(e.g. MAVTEL USA, INC) becomes Mavtel Usa, Inc. Address, City, State and ZipCode are "
             "always copied as printed.",
    )

uploaded_files = st.file_uploader(
    "Upload quote email(s) (.msg)",
    type=["msg"],
    accept_multiple_files=True,
)

if uploaded_files:
    all_rows, warnings, pdf_files = [], [], []
    for f in uploaded_files:
        try:
            rows, file_warnings = parse_msg_bytes(
                f.getvalue(), f.name, title_case=title_case, pdf_sink=pdf_files
            )
            all_rows.extend(rows)
            warnings.extend(file_warnings)
        except Exception as e:
            warnings.append(f"{f.name}: failed to parse ({e})")

    if warnings:
        st.warning("Please check the following:\n\n" + "\n".join(f"- {w}" for w in warnings))

    if all_rows:
        # City rule (the only place it is applied): Title Case, for the table, Excel and CSV.
        for row in all_rows:
            row["City"] = title_city(row.get("City"))

        df = pd.DataFrame(all_rows, columns=ALL_COLUMNS)

        # Display / CSV copy: all 68 template columns, dates as MM/DD/YYYY (no time), no index.
        view = df.copy()
        for col in ("QuoteDate", "QuoteValidDate"):
            view[col] = pd.to_datetime(view[col]).dt.strftime("%m/%d/%Y")

        st.subheader(f"Preview ({len(df)} row(s) from {len(uploaded_files)} email(s))")
        st.dataframe(view, use_container_width=True, hide_index=True)

        with st.expander("Per-quote summary"):
            summary = (
                df.groupby(["QuoteNumber", "ReferralEmail", "Company"], dropna=False)
                .agg(Rows=("item_id", "size"), TotalSales=("TotalSales", "sum"))
                .reset_index()
            )
            st.dataframe(summary, use_container_width=True)

        col1, col2, col3 = st.columns(3)
        with col1:
            st.download_button(
                label="Download Excel file",
                data=build_workbook(all_rows),
                file_name="Cadre_combined_export.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        with col2:
            st.download_button(
                label="Download CSV (UTF-8)",
                data=view.to_csv(index=False).encode("utf-8-sig"),
                file_name="Cadre_combined_export.csv",
                mime="text/csv",
            )
        with col3:
            st.download_button(
                label="Download quote PDFs (ZIP)",
                data=build_pdf_zip(pdf_files),
                file_name="Cadre_quote_PDFs.zip",
                mime="application/zip",
                help="The quote PDFs the data was extracted from, named like the PDF column in the Excel (Cadre Wire Group_<QuoteNumber>.pdf).",
            )
    else:
        st.error("No data could be extracted from the uploaded email(s).")
else:
    st.info("Upload one or more .msg quote emails to get started.")
