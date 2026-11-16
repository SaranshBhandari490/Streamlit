"""Grissinger Johnson Sales: quote emails (.msg) -> Excel template.

Run:  streamlit run gj_app.py
"""
import traceback
from pathlib import Path

import streamlit as st

try:
    import pandas as pd
    import gj_parser as gp
except Exception:  # show the real reason on the page instead of a generic error
    st.error("The app could not start. Send this text to support:")
    st.code(traceback.format_exc())
    st.stop()

APP_BUILD = "1.1"
REQUIRED_PARSER = "1.0"


def _ver(v):
    try:
        return tuple(int(x) for x in str(v).split("."))
    except ValueError:
        return (0,)


st.set_page_config(page_title="GJ Sales quote converter", layout="wide")
st.title("Grissinger Johnson Sales: quote emails to Excel")

parser_version = getattr(gp, "PARSER_VERSION", None)
if parser_version is None or _ver(parser_version) < _ver(REQUIRED_PARSER):
    st.error(
        f"gj_parser.py on this server is outdated (found {parser_version or 'no version'}, "
        f"need {REQUIRED_PARSER} or newer). Replace gj_parser.py next to gj_app.py and reboot the app."
    )
    st.stop()

ACCOUNTS_FILE = Path(__file__).with_name("gj_accounts.csv")


@st.cache_data(show_spinner=False)
def _accounts(data: bytes):
    return gp.load_accounts(data)


@st.cache_data(show_spinner=False)
def _parse(name: str, data: bytes, accounts: tuple, enabled: tuple):
    return gp.parse_msg_bytes(name, data, list(accounts))


with st.sidebar:
    st.subheader("Settings")
    st.caption("Enabled contacts: " + ", ".join(gp.ENABLED_CONTACTS.values()))
    acc_upload = st.file_uploader("Accounts list (optional, replaces gj_accounts.csv)", type=["csv"])

if acc_upload is not None:
    accounts = _accounts(acc_upload.getvalue())
elif ACCOUNTS_FILE.exists():
    accounts = _accounts(ACCOUNTS_FILE.read_bytes())
else:
    accounts = []
    st.warning("gj_accounts.csv is missing, so ReferralEmail / Company / Distiributor will be blank. "
               "Add it next to gj_app.py or upload it in the sidebar.")

files = st.file_uploader("Upload quote emails (.msg)", type=["msg"], accept_multiple_files=True)
if not files:
    st.info("Upload one or more Outlook .msg files to begin.")
    st.stop()

results = []
with st.spinner("Reading emails..."):
    for f in files:
        results.append(_parse(f.name, f.getvalue(), tuple(accounts), tuple(sorted(gp.ENABLED_CONTACTS))))

rows = [r for res in results for r in res.rows]

skipped = [res for res in results if res.skipped]
if skipped:
    with st.expander(f"Skipped {len(skipped)} email(s)", expanded=True):
        for res in skipped:
            st.write(f"**{res.filename}**: {res.skipped}")

warned = [res for res in results if res.warnings]
for res in warned:
    st.warning(f"**{res.filename}**\n\n" + "\n".join(f"- {w}" for w in res.warnings))

processed = len(results) - len(skipped)
st.success(f"{len(rows)} row(s) from {processed} email(s).")

if not rows:
    st.stop()

df = pd.DataFrame(gp.rows_for_display(rows), columns=gp.TEMPLATE_HEADERS)
df["ZipCode"] = df["ZipCode"].astype("string")
st.dataframe(df, hide_index=True)

c1, c2, c3 = st.columns(3)
c1.download_button("Download Excel", gp.build_excel(rows), file_name="GJ_Sales_combined_export.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
c2.download_button("Download CSV (UTF-8)", gp.build_csv(rows), file_name="GJ_Sales_combined_export.csv",
                   mime="text/csv")
c3.download_button("Download quote PDFs (ZIP)", gp.build_pdf_zip(results), file_name="GJ_Sales_quote_PDFs.zip",
                   mime="application/zip")

summary = (
    pd.DataFrame([{ "QuoteNumber": r["QuoteNumber"], "Company": r["Company"], "ContactName": r["ContactName"],
                    "TotalSales": r["TotalSales"] or 0} for r in rows])
    .groupby(["QuoteNumber", "Company", "ContactName"], dropna=False)
    .agg(Lines=("TotalSales", "size"), Total=("TotalSales", "sum"))
    .reset_index()
)
st.subheader("Summary by quote")
st.dataframe(summary, hide_index=True)
