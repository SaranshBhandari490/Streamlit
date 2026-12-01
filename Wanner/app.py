"""
app.py - Streamlit screen for build_leads.py (Wanner lead extraction).

Upload .msg emails -> the same build_leads.py runs on them -> download one ZIP with the leads workbook
and every file its "Click Here" links open (the emails, request.xlsx / request.pdf, merged PDFs, photos).
Extract the ZIP into one folder and open the workbook from there: the links then work as they do locally.

Run on your own PC:   py -m streamlit run app.py
Host it:              put app.py, build_leads.py, requirements.txt and .gitignore in a private GitHub
                      repository and deploy it on Streamlit Community Cloud (keep the app private).
"""
import contextlib
import datetime
import glob
import io
import os
import re
import shutil
import sys
import time
import urllib.parse
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_leads as bl  # noqa: E402  (the extraction itself, unchanged)

RUNS_DIR = os.path.join(HERE, "runs")
KEEP_RUNS_HOURS = 24                     # older run folders are deleted at the start of a new run

READ_ME = """HOW TO USE THIS FOLDER

1. Extract the whole ZIP into one folder (right-click > Extract All). Do not open the workbook from
   inside the ZIP: the links only work once everything is extracted.
2. Open {workbook} from the extracted folder.
3. "Click Here" in the links column opens the email (.msg, needs Outlook), the table file
   (request.xlsx), the in-order PDF (request.pdf) or the photo/PDF, exactly as on the local run.
4. Keep the workbook, the .msg files and the "attachments" folder together. If one is moved, its links break.

Script version: {version}
Created: {created}
"""


def _safe_name(name):
    """A file name that is safe to save: no folders, no characters Windows refuses."""
    name = os.path.basename(name or "email.msg")
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .") or "email.msg"
    if not name.lower().endswith(".msg"):
        name += ".msg"
    return name


def _clean_old_runs():
    if not os.path.isdir(RUNS_DIR):
        return
    limit = time.time() - KEEP_RUNS_HOURS * 3600
    for d in glob.glob(os.path.join(RUNS_DIR, "*")):
        try:
            if os.path.isdir(d) and os.path.getmtime(d) < limit:
                shutil.rmtree(d, ignore_errors=True)
        except OSError:
            pass


def build_package(uploads, runs_dir=RUNS_DIR):
    """uploads: list of (file name, bytes). Runs build_leads on them in a new run folder.
    Returns (run folder, workbook path or None, ZIP bytes or None, console log, link check list)."""
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    run = os.path.join(runs_dir, stamp)
    os.makedirs(run, exist_ok=True)
    used = set()
    for name, data in uploads:
        safe = _safe_name(name)
        base, ext = os.path.splitext(safe)
        k = 2
        while safe.lower() in used:                  # two uploads with the same name: keep both
            safe = "%s_%d%s" % (base, k, ext)
            k += 1
        used.add(safe.lower())
        with open(os.path.join(run, safe), "wb") as fh:
            fh.write(data)

    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        try:
            bl.main(run)
        except Exception as exc:                     # show the error on screen instead of a blank page
            print("ERROR: %s: %s" % (type(exc).__name__, exc))
    books = sorted(glob.glob(os.path.join(run, "leads_*.xlsx")), key=os.path.getmtime)
    if not books:
        return run, None, None, log.getvalue(), []
    wb_path = books[-1]

    # every file a link points to must be in the ZIP, at the same relative path
    from openpyxl import load_workbook
    ws = load_workbook(wb_path).active
    targets, checks = set(), []
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if c.hyperlink and c.hyperlink.target:
                t = c.hyperlink.target
                rel = urllib.parse.unquote(t).replace("\\", "/")     # links encode % and # in file names
                targets.add(rel)
                checks.append((row[0].value, rel, os.path.exists(os.path.join(run, *rel.split("/")))))

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(wb_path, os.path.basename(wb_path))
        z.writestr("READ ME FIRST.txt", READ_ME.format(workbook=os.path.basename(wb_path),
                                                       version=bl.SCRIPT_VERSION,
                                                       created=datetime.datetime.now().strftime("%Y-%m-%d %H:%M")))
        for msg_path in sorted(glob.glob(os.path.join(run, "*.msg"))):
            z.write(msg_path, os.path.basename(msg_path))
        att_root = os.path.join(run, "attachments")
        for root, _dirs, files in os.walk(att_root):
            for f in files:
                full = os.path.join(root, f)
                z.write(full, os.path.relpath(full, run).replace(os.sep, "/"))
    return run, wb_path, buf.getvalue(), log.getvalue(), checks


def _ui():
    import streamlit as st
    import pandas as pd
    from openpyxl import load_workbook

    st.set_page_config(page_title="Wanner Leads", layout="wide")
    st.title("Wanner lead extraction")
    st.caption("Script version %s. Upload the .msg emails, run, then download the ZIP." % bl.SCRIPT_VERSION)

    files = st.file_uploader("Emails (.msg)", type=["msg"], accept_multiple_files=True)
    if st.button("Run", type="primary", disabled=not files):
        _clean_old_runs()
        with st.spinner("Reading %d email(s)..." % len(files)):
            st.session_state["result"] = build_package([(f.name, f.getvalue()) for f in files])

    res = st.session_state.get("result")
    if not res:
        return
    run, wb_path, zip_bytes, log, checks = res
    if not wb_path:
        st.error("No workbook was written. Details below.")
        st.code(log or "(no output)")
        return

    broken = [c for c in checks if not c[2]]
    st.success("Done: %s" % os.path.basename(wb_path))
    st.download_button("Download ZIP (workbook + linked files)", data=zip_bytes,
                       file_name=os.path.basename(wb_path).replace(".xlsx", ".zip"),
                       mime="application/zip", type="primary")
    st.info("Extract the whole ZIP into one folder, then open the workbook from there. "
            "Opening it from inside the ZIP breaks the links. Files on this server are temporary.")
    if broken:
        st.warning("%d link(s) point to a file that is missing: %s"
                   % (len(broken), ", ".join(str(b[0]) for b in broken[:5])))

    ws = load_workbook(wb_path).active
    data = list(ws.values)
    df = pd.DataFrame(data[1:], columns=data[0]) if data else pd.DataFrame()
    if "spam_flag" in df.columns:
        c1, c2, c3 = st.columns(3)
        c1.metric("Not spam", int((df["spam_flag"] == "No").sum()))
        c2.metric("Check", int((df["spam_flag"] == "Check").sum()))
        c3.metric("Spam", int((df["spam_flag"] == "Yes").sum()))
        pick = st.multiselect("Show", ["No", "Check", "Yes"], default=["No", "Check", "Yes"],
                              format_func=lambda v: {"No": "Not spam", "Check": "Check", "Yes": "Spam"}[v])
        df = df[df["spam_flag"].isin(pick)]
    st.dataframe(df, use_container_width=True, hide_index=True)
    with st.expander("Run summary"):
        st.code(log or "(no output)")


if __name__ == "__main__":          # Streamlit runs this file as the main script
    _ui()
