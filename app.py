import tempfile
from pathlib import Path

import duckdb
import pandas as pd
import streamlit as st

import engine

PREVIEW = 1000
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="TXT Validator", layout="wide")
st.title("Automated Raw File Review and File Converter Tool")

with st.sidebar:
    st.header("Settings")
    file_type = st.radio("File type", ["Fixed-width", "Delimited"])
    delimited = file_type == "Delimited"
    delimiter, quotechar, has_header = None, "", False
    if delimited:
        choices = {"Comma (,)": ",", "Pipe (|)": "|", "Tab": "\t",
                   "Semicolon (;)": ";", "Tilde (~)": "~", "Other": None}
        pick = st.selectbox("Delimiter", list(choices))
        delimiter = choices[pick] or st.text_input("Type one character", max_chars=1)
        quotechar = '"' if st.checkbox('Values may be wrapped in "quotes"', True) else ""
        has_header = st.checkbox("First line is a header")
    encoding = st.selectbox("File encoding", ["utf-8-sig", "cp1252", "latin-1", "gb18030"],
                            format_func=lambda e: "utf-8" if e == "utf-8-sig" else e)
    extra = st.text_input("Characters to allow (not flagged)", "",
                          help="Letters, digits and spaces are always allowed. Example: -./")
    trim = st.checkbox("Trim spaces in converted file", True)

left, right = st.columns(2)
txt = left.file_uploader("TXT file", type=["txt", "dat"])
spec = right.file_uploader("Layout file", type=["xlsx", "csv"])
if not (txt and spec):
    st.info("Upload both files to begin.")
    st.stop()

try:
    layout = engine.read_layout(spec, spec.name)
except Exception as e:
    st.error(f"Could not read the layout: {e}")
    st.stop()

with st.expander("Layout preview"):
    st.dataframe(layout, hide_index=True)
for warning in ([] if delimited else engine.layout_warnings(layout)):
    st.warning(warning)

signature = (txt.file_id, spec.file_id, file_type, delimiter, quotechar,
             has_header, encoding, extra, trim)
if st.session_state.get("signature") != signature:
    old = st.session_state.pop("job", None)
    if old:
        old["con"].close()
        old["dir"].cleanup()

if st.button("Run conversion and validation", type="primary"):
    if delimited and not delimiter:
        st.error("Choose a delimiter first.")
        st.stop()
    old = st.session_state.pop("job", None)
    if old:
        old["con"].close()
        old["dir"].cleanup()
    work = tempfile.TemporaryDirectory()
    root = Path(work.name)
    con = duckdb.connect(str(root / "work.duckdb"))
    try:
        with st.status("Working...", expanded=True) as status:
            st.write("Reading the TXT file")
            if not engine.stage_file(txt, root / "staged.csv", len(layout), encoding,
                                     delimiter, quotechar, has_header):
                raise ValueError("The TXT file has no records.")
            engine.load_table(con, root / "staged.csv", len(layout), delimited)
            (root / "staged.csv").unlink()
            st.write("Running checks")
            results = engine.run_checks(con, layout, delimited, extra)
            st.write("Building the converted Excel file")
            bar = st.progress(0.0)
            sheets = engine.export_data(
                con, layout, delimited, root / "converted.xlsx", trim,
                progress=lambda n: bar.progress(min(n / results["total"], 1.0)))
            bar.progress(1.0)
            st.write("Building the findings report")
            engine.export_findings(con, layout, results, txt.name, root / "findings.xlsx")
            status.update(label="Done", state="complete", expanded=False)
    except UnicodeError:
        con.close()
        st.error("The file does not match the selected encoding. Try cp1252 or another option.")
        st.stop()
    except Exception as e:
        con.close()
        st.error(f"Processing failed: {e}")
        st.stop()
    st.session_state.signature = signature
    st.session_state.job = {"con": con, "dir": work, "root": root,
                            "results": results, "sheets": sheets}

job = st.session_state.get("job")
if not job:
    st.stop()
con, r, root = job["con"], job["results"], job["root"]
unit = "fields" if delimited else "length"
stem = Path(txt.name).stem

st.header("Validation Summary")
if r["rows_with_issues"]:
    st.error(f"{r['rows_with_issues']:,} of {r['total']:,} records have at least one issue.")
else:
    st.success(f"All {r['total']:,} records passed.")

for col, (label, value) in zip(st.columns(4), [
        ("Total records", r["total"]), ("Duplicate records", r["dup_rows"]),
        ("Special character records", r["special_rows"]),
        (f"Wrong {unit}", r["length_rows"])]):
    col.metric(label, f"{value:,}")

st.subheader("Record length check" if not delimited else "Field count check")
for col, (label, value) in zip(st.columns(5), [
        (f"Expected {unit}", r["expected"]), (f"Maximum {unit} found", r["max_found"]),
        (f"Minimum {unit} found", r["min_found"]), ("Above expected", r["longer"]),
        ("Below expected", r["shorter"])]):
    col.metric(label, f"{value:,}")

left, right = st.columns(2)
left.caption("Records with issues, by check")
left.bar_chart(pd.DataFrame(
    {"Records": [r["dup_rows"], r["special_rows"], r["length_rows"]]},
    index=["Duplicates", "Special characters", f"Wrong {unit}"]))
right.caption(f"Records per {unit}")
right.dataframe(pd.DataFrame(r["distribution"], columns=[unit.title(), "Records"]),
                hide_index=True)


def show(title, count, header, rows):
    with st.expander(f"{title} ({count:,})"):
        if not count:
            st.write("No findings.")
            return
        if count > PREVIEW:
            st.caption(f"Showing the first {PREVIEW:,}. The findings report has all of them.")
        st.dataframe(pd.DataFrame(rows, columns=header), hide_index=True)


def first(table, order):
    return con.execute(f"SELECT * FROM {table} ORDER BY {order} LIMIT {PREVIEW}").fetchall()


show("Duplicate records", r["dup_rows"], engine.DUP_HEADER, first("dup", "grp, row_no"))
show("Special / Unicode characters", r["special_rows"], engine.SPECIAL_HEADER,
     list(engine.special_details(first("special", "row_no"), layout, r["pattern"], delimited)))
show("Row length errors" if not delimited else "Field count errors", r["length_rows"],
     engine.length_header(delimited), first("length_err", "row_no"))

st.header("Downloads")
st.caption(f"The converted file has {job['sheets']} sheet(s), up to 1,000,000 records each.")
a, b = st.columns(2)
with open(root / "findings.xlsx", "rb") as f:
    a.download_button("Download validation findings", f, f"{stem}_findings.xlsx", XLSX)
with open(root / "converted.xlsx", "rb") as f:
    b.download_button("Download converted file", f, f"{stem}_converted.xlsx", XLSX)