import os
import shutil
import tempfile
from pathlib import Path

import duckdb
import pandas as pd
import streamlit as st

import engine
from engine import DELIMITED, FIXED, PARQUET

PREVIEW = 1000
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="TXT / Parquet Validator", layout="wide")
st.title("TXT / Parquet to Excel Converter and Validator")


def discard(job):
    """Close the database and delete every temporary file of a finished job."""
    if job:
        job["con"].close()
        job["dir"].cleanup()


def fmt(value):
    return f"{value:,}" if isinstance(value, int) else str(value)


left, right = st.columns(2)
data = left.file_uploader("Data file: TXT or Parquet (drag and drop)",
                          type=["txt", "dat", "parquet"])
spec = right.file_uploader("Layout file (drag and drop)", type=["xlsx", "csv"])
is_parquet = bool(data) and data.name.lower().endswith(".parquet")

with st.sidebar:
    st.header("Settings")
    delimiter, quotechar, has_header, encoding, exact = None, "", False, "utf-8-sig", False
    if is_parquet:
        st.caption("Parquet file: columns are matched to the layout's Field Names.")
        exact = st.checkbox(
            "Every field must be exactly its layout length", False,
            help="Leave off if the Parquet values were saved without their padding spaces. "
                 "Then only fields longer than the layout length are errors.")
        file_type = "Parquet"
    else:
        file_type = st.radio("TXT file type", ["Fixed-width", "Delimited"])
        if file_type == "Delimited":
            choices = {"Comma (,)": ",", "Pipe (|)": "|", "Tab": "\t",
                       "Semicolon (;)": ";", "Tilde (~)": "~", "Other": None}
            pick = st.selectbox("Delimiter", list(choices))
            delimiter = choices[pick] or st.text_input("Type one character", max_chars=1)
            quotechar = '"' if st.checkbox('Values may be wrapped in "quotes"', True) else ""
            has_header = st.checkbox("First line is a header")
        encoding = st.selectbox("File encoding", ["utf-8-sig", "cp1252", "latin-1", "gb18030"],
                                format_func=lambda e: "utf-8" if e == "utf-8-sig" else e)
    extra = st.text_input("Characters to allow (not flagged)", "",
                          help="Letters, digits and spaces are always allowed. Example: $#-")
    trim = st.checkbox("Trim spaces in converted file", True)

if not (data and spec):
    st.info("Upload both files to begin.")
    st.stop()

try:
    layout = engine.read_layout(spec, spec.name)
except Exception as e:
    st.error(f"Could not read the layout: {e}")
    st.stop()

plan = None
if is_parquet:
    try:
        plan = engine.parquet_plan(engine.parquet_columns(data), layout)
    except Exception as e:
        st.error(f"Could not use the Parquet file: {e}")
        st.stop()
    mode = PARQUET if plan[0] == "columns" else FIXED
    if plan[0] == "lines":
        st.info(f"The Parquet file has one column ({plan[1]}), so each value is treated as a "
                "fixed-width line.")
    elif plan[2]:
        st.info("Parquet columns not in the layout (ignored): " + ", ".join(plan[2]))
else:
    mode = DELIMITED if file_type == "Delimited" else FIXED

with st.expander("Layout preview"):
    st.dataframe(layout, hide_index=True)
for warning in (engine.layout_warnings(layout) if mode == FIXED else []):
    st.warning(warning)

signature = (data.file_id, spec.file_id, mode, delimiter, quotechar, has_header,
             encoding, extra, trim, exact)
if st.session_state.get("signature") != signature:
    discard(st.session_state.pop("job", None))

if st.button("Run conversion and validation", type="primary"):
    if mode == DELIMITED and not delimiter:
        st.error("Choose a delimiter first.")
        st.stop()
    discard(st.session_state.pop("job", None))
    work = tempfile.TemporaryDirectory()
    root = Path(work.name)
    memory = os.environ.get("DUCKDB_MEMORY_LIMIT")  # optional, e.g. 1GB on small servers
    con = duckdb.connect(str(root / "work.duckdb"),
                         config={"memory_limit": memory} if memory else {})
    error = None
    try:
        with st.status("Working...", expanded=True) as status:
            st.write("Reading the file")
            if is_parquet:
                data.seek(0)
                with open(root / "input.parquet", "wb") as f:
                    shutil.copyfileobj(data, f, 1024 * 1024)
                engine.load_parquet(con, root / "input.parquet", plan)
                (root / "input.parquet").unlink()
            else:
                engine.stage_file(data, root / "staged.csv", len(layout), encoding,
                                  delimiter, quotechar, has_header)
                engine.load_table(con, root / "staged.csv", len(layout), mode != FIXED)
                (root / "staged.csv").unlink()
            if not engine.count_rows(con):
                raise ValueError("The file has no records.")
            st.write("Running checks")
            results = engine.run_checks(con, layout, mode, extra, exact)
            st.write("Building the converted Excel file")
            bar = st.progress(0.0)
            sheets = engine.export_data(
                con, layout, mode != FIXED, root / "converted.xlsx", trim,
                progress=lambda n: bar.progress(min(n / results["total"], 1.0)))
            bar.progress(1.0)
            st.write("Building the findings report")
            engine.export_findings(con, layout, results, data.name, root / "findings.xlsx")
            status.update(label="Done", state="complete", expanded=False)
    except UnicodeError:
        error = "The file does not match the selected encoding. Try cp1252 or another option."
    except Exception as e:
        error = f"Processing failed: {e}"
    if error:
        con.close()
        work.cleanup()  # nothing is left behind after a failed run
        st.error(error)
        st.stop()
    st.session_state.signature = signature
    st.session_state.job = {"con": con, "dir": work, "root": root,
                            "results": results, "sheets": sheets}

job = st.session_state.get("job")
if not job:
    st.stop()
con, r, root = job["con"], job["results"], job["root"]
L = engine.labels(r["mode"])
stem = Path(data.name).stem

st.header("Validation Summary")
if r["rows_with_issues"]:
    st.error(f"{r['rows_with_issues']:,} of {r['total']:,} records have at least one issue.")
else:
    st.success(f"All {r['total']:,} records passed.")

for col, (label, value) in zip(st.columns(4), [
        ("Total records", r["total"]), ("Duplicate records", r["dup_rows"]),
        ("Special character records", r["special_rows"]), (L["wrong"], r["length_rows"])]):
    col.metric(label, fmt(value))

st.subheader(L["section"])
for col, (label, value) in zip(st.columns(5), [
        (L["expected"], r["expected"]), (L["max"], r["max_found"]), (L["min"], r["min_found"]),
        (L["above"], r["longer"]), (L["below"], r["shorter"])]):
    col.metric(label, fmt(value))

if r["field_stats"]:
    st.caption("Field length quick view. "
               + ("Every field must match its layout length." if r["exact_fields"] else
                  "Only fields longer than the layout length are errors; shorter values "
                  "are normal when padding spaces were not saved."))
    st.dataframe(pd.DataFrame(r["field_stats"], columns=engine.FIELD_HEADER), hide_index=True)

left, right = st.columns(2)
left.caption("Records with issues, by check")
left.bar_chart(pd.DataFrame(
    {"Records": [r["dup_rows"], r["special_rows"], r["length_rows"]]},
    index=["Duplicates", "Special characters", L["wrong"]]))
right.caption(f"Records by {L['dist'].lower()}")
right.dataframe(pd.DataFrame(r["distribution"], columns=[L["dist"], "Records"]), hide_index=True)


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


mode = r["mode"]
show("Duplicate records", r["dup_rows"], engine.dup_header(mode), first("dup", "grp, row_no"))
show("Special / Unicode characters", r["special_rows"], engine.special_header(mode),
     list(engine.special_details(first("special", "row_no"), layout, r["pattern"],
                                 mode != FIXED)))
show(L["errors"], r["length_rows"], engine.length_header(mode), first("length_err", "row_no"))

st.header("Downloads")
st.caption(f"The converted file has {job['sheets']} sheet(s), up to 1,000,000 records each.")
a, b, c = st.columns(3)
with open(root / "findings.xlsx", "rb") as f:
    a.download_button("Download validation findings", f, f"{stem}_findings.xlsx", XLSX)
with open(root / "converted.xlsx", "rb") as f:
    b.download_button("Download converted file", f, f"{stem}_converted.xlsx", XLSX)
if c.button("Clear my data from the server"):
    discard(st.session_state.pop("job", None))
    st.session_state.pop("signature", None)
    st.rerun()  