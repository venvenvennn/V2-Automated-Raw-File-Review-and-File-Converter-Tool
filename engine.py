"""Core logic: layout parsing, loading, validation and Excel export (no UI code)."""
import csv
import io
import re

import pandas as pd
import xlsxwriter

ROWS_PER_SHEET = 1_000_000
BATCH = 20_000


# ---------- layout ----------
def read_layout(file, filename):
    if filename.lower().endswith((".xlsx", ".xls")):
        df = pd.read_excel(file, dtype=str)
    else:
        df = pd.read_csv(file, dtype=str, sep=None, engine="python", encoding="utf-8-sig")
    norm = {re.sub(r"[^a-z]", "", str(c).lower()): c for c in df.columns}
    need = {"fieldname": "Field Name", "startposition": "Start Position",
            "endposition": "End Position", "length": "Length"}
    missing = [v for k, v in need.items() if k not in norm]
    if missing:
        raise ValueError(f"Layout is missing column(s): {', '.join(missing)}")
    df = df[[norm[k] for k in need]].dropna(how="all")
    df.columns = list(need.values())
    if df.empty:
        raise ValueError("Layout has no fields.")
    if df.isna().any().any():
        raise ValueError("Layout has blank cells.")
    for col in ["Start Position", "End Position", "Length"]:
        nums = pd.to_numeric(df[col], errors="coerce")
        if nums.isna().any() or (nums % 1 != 0).any() or (nums < 1).any():
            raise ValueError(f"'{col}' must contain whole numbers of 1 or more.")
        df[col] = nums.astype(int)
    names, seen = [], set()
    for raw in df["Field Name"].astype(str).str.strip():
        name, i = raw, 2
        while name.lower() in seen:
            name, i = f"{raw}_{i}", i + 1
        seen.add(name.lower())
        names.append(name)
    df["Field Name"] = names
    return df.reset_index(drop=True)


def layout_warnings(layout):
    out, prev_end = [], 0
    for name, start, end, length in layout.sort_values("Start Position").itertuples(index=False):
        if end < start:
            out.append(f"{name}: End Position is before Start Position.")
        elif end - start + 1 != length:
            out.append(f"{name}: Length is {length}, but positions {start}-{end} give {end - start + 1}.")
        if start <= prev_end:
            out.append(f"{name}: overlaps the previous field.")
        elif start > prev_end + 1:
            out.append(f"Gap: positions {prev_end + 1}-{start - 1} belong to no field.")
        prev_end = max(prev_end, end)
    return out


# ---------- loading ----------
def stage_file(source, out_path, n_cols, encoding="utf-8-sig", delimiter=None,
               quotechar='"', has_header=False):
    """Stream the TXT into a clean CSV: row_no, line, n_fields[, f0..fn].
    row_no is the line number in the original file. Returns the record count."""
    source.seek(0)
    text = io.TextIOWrapper(source, encoding=encoding, newline=None)
    count = 0
    try:
        with open(out_path, "w", encoding="utf-8", newline="") as out:
            writer = csv.writer(out, quoting=csv.QUOTE_ALL, lineterminator="\n")
            for row_no, raw in enumerate(text, 1):
                if has_header and row_no == 1:
                    continue
                line = raw.rstrip("\n")
                if delimiter is None:
                    writer.writerow([row_no, line, 0])
                else:
                    opts = {"delimiter": delimiter}
                    if quotechar:
                        opts["quotechar"] = quotechar
                    else:
                        opts["quoting"] = csv.QUOTE_NONE
                    parts = next(csv.reader([line], **opts), [])
                    padded = (parts + [""] * n_cols)[:n_cols]
                    writer.writerow([row_no, line, len(parts), *padded])
                count += 1
    finally:
        text.detach()
    return count


def load_table(con, csv_path, n_cols, delimited):
    cols = {"row_no": "BIGINT", "line": "VARCHAR", "n_fields": "INTEGER"}
    if delimited:
        cols.update({f"f{i}": "VARCHAR" for i in range(n_cols)})
    spec = ", ".join(f"'{k}': '{v}'" for k, v in cols.items())
    path = str(csv_path).replace("'", "''")
    con.execute("DROP TABLE IF EXISTS raw")
    con.execute(
        f"CREATE TABLE raw AS SELECT * FROM read_csv('{path}', header=false, auto_detect=false, "
        f"columns={{{spec}}}, delim=',', quote='\"', escape='\"', new_line='\\n', "
        "allow_quoted_nulls=false, max_line_size=20000000)")


# ---------- validation ----------
def special_pattern(extra_allowed=""):
    extra = "".join("\\" + c if c in "\\[]^-" else c for c in extra_allowed)
    return f"[^A-Za-z0-9 {extra}]"


def run_checks(con, layout, delimited, extra_allowed=""):
    n = len(layout)
    expected = int(layout["End Position"].max())
    pattern = special_pattern(extra_allowed)
    lit = pattern.replace("'", "''")
    # In delimited files the delimiter itself must not count as a special character.
    target = " || ".join(f"coalesce(f{i}, '')" for i in range(n)) if delimited else "line"

    con.execute("DROP TABLE IF EXISTS dup")
    con.execute("""
        CREATE TABLE dup AS
        SELECT dense_rank() OVER (ORDER BY first_row) AS grp, cnt, row_no, first_row, line
        FROM (SELECT row_no, line,
                     count(*) OVER (PARTITION BY line) AS cnt,
                     min(row_no) OVER (PARTITION BY line) AS first_row
              FROM raw) t
        WHERE cnt > 1""")

    where = f"regexp_matches({target}, '{lit}')"
    con.execute("DROP TABLE IF EXISTS special")
    con.execute(f"CREATE TABLE special AS SELECT * FROM raw WHERE {where}")

    con.execute("DROP TABLE IF EXISTS length_err")
    if delimited:
        con.execute(f"""
            CREATE TABLE length_err AS
            SELECT row_no, {n} AS expected, n_fields AS actual, n_fields - {n} AS difference,
                   CASE WHEN n_fields > {n} THEN 'Too many fields' ELSE 'Too few fields' END AS issue,
                   line
            FROM raw WHERE n_fields <> {n}""")
    else:
        con.execute(f"""
            CREATE TABLE length_err AS
            SELECT row_no, {expected} AS expected, length(line) AS actual,
                   length(line) - {expected} AS difference,
                   CASE WHEN length(line) > {expected} THEN 'Too long' ELSE 'Too short' END AS issue,
                   line
            FROM raw WHERE length(line) <> {expected}""")

    one = lambda sql: con.execute(sql).fetchone()[0] or 0
    measure = "n_fields" if delimited else "length(line)"
    target_value = n if delimited else expected
    return {
        "delimited": delimited,
        "pattern": pattern,
        "total": one("SELECT count(*) FROM raw"),
        "dup_rows": one("SELECT count(*) FROM dup"),
        "dup_groups": one("SELECT max(grp) FROM dup"),
        "special_rows": one("SELECT count(*) FROM special"),
        "length_rows": one("SELECT count(*) FROM length_err"),
        "longer": one(f"SELECT count(*) FROM raw WHERE {measure} > {target_value}"),
        "shorter": one(f"SELECT count(*) FROM raw WHERE {measure} < {target_value}"),
        "expected": target_value,
        "max_found": one(f"SELECT max({measure}) FROM raw"),
        "min_found": one(f"SELECT min({measure}) FROM raw"),
        "rows_with_issues": one(
            "SELECT count(*) FROM (SELECT row_no FROM dup UNION SELECT row_no FROM special "
            "UNION SELECT row_no FROM length_err) u"),
        "distribution": con.execute(
            f"SELECT {measure} AS len, count(*) FROM raw GROUP BY 1 ORDER BY 1").fetchall(),
    }


def summary_rows(r, file_name):
    unit = "field count" if r["delimited"] else "record length"
    status = lambda c: "PASS" if c == 0 else "FAIL"
    return [
        ("File", file_name, ""),
        ("Total records", r["total"], ""),
        ("Records with at least one issue", r["rows_with_issues"], status(r["rows_with_issues"])),
        ("Duplicate records (all copies)", r["dup_rows"], status(r["dup_rows"])),
        ("Duplicate groups", r["dup_groups"], ""),
        ("Records with special/Unicode characters", r["special_rows"], status(r["special_rows"])),
        (f"Records with wrong {unit}", r["length_rows"], status(r["length_rows"])),
        (f"Expected {unit}", r["expected"], ""),
        (f"Maximum {unit} found", r["max_found"], ""),
        (f"Minimum {unit} found", r["min_found"], ""),
        ("Records above expected", r["longer"], ""),
        ("Records below expected", r["shorter"], ""),
    ]


def iter_query(con, sql):
    cur = con.execute(sql)
    while rows := cur.fetchmany(BATCH):
        yield from rows


def special_details(rows, layout, pattern, delimited):
    """rows: (row_no, line, n_fields[, f0..]) -> (row, characters, locations, line)."""
    regex = re.compile(pattern)
    spans = list(zip(layout["Field Name"], layout["Start Position"], layout["End Position"]))
    for row in rows:
        row_no, line = row[0], row[1]
        found, where = [], []
        if delimited:
            for (name, _, _), value in zip(spans, row[3:]):
                for m in regex.finditer(value or ""):
                    found.append(m.group())
                    where.append(f"{name}, char {m.start() + 1}")
        else:
            for m in regex.finditer(line):
                pos = m.start() + 1
                name = next((s[0] for s in spans if s[1] <= pos <= s[2]), "(outside layout)")
                found.append(m.group())
                where.append(f"{name}, position {pos}")
        chars = " ".join(f"{c if c.isprintable() else '?'} (U+{ord(c):04X})"
                         for c in dict.fromkeys(found))
        more = f"; +{len(where) - 20} more" if len(where) > 20 else ""
        yield row_no, chars, "; ".join(where[:20]) + more, line


DUP_HEADER = ["Group", "Copies", "Line Number", "First Seen At Line", "Record"]
SPECIAL_HEADER = ["Line Number", "Characters", "Where Found", "Record"]


def length_header(delimited):
    unit = "Fields" if delimited else "Length"
    return ["Line Number", f"Expected {unit}", f"Actual {unit}", "Difference", "Issue", "Record"]


# ---------- Excel ----------
def _new_book(path):
    book = xlsxwriter.Workbook(str(path), {"constant_memory": True})
    book.use_zip64()
    return book, book.add_format({"bold": True, "bg_color": "#DDEBF7", "border": 1})


def _write_sheets(book, bold, base, header, rows, per_sheet=ROWS_PER_SHEET, progress=None):
    """Write rows, starting a new sheet every per_sheet rows. Text stays text."""
    sheet, sheets, r, total = None, 0, 0, 0

    def new_sheet():
        nonlocal sheet, sheets, r
        sheets += 1
        sheet = book.add_worksheet(f"{base}_{sheets}")
        sheet.write_row(0, 0, header, bold)
        sheet.freeze_panes(1, 0)
        sheet.set_column(0, len(header) - 1, 18)
        r = 1

    for row in rows:
        if sheet is None or r > per_sheet:
            new_sheet()
        for c, value in enumerate(row):
            if isinstance(value, int):
                sheet.write_number(r, c, value)
            else:
                # write_string keeps leading zeros and never runs "=..." as a formula
                sheet.write_string(r, c, (value or "")[:32767])
        r += 1
        total += 1
        if progress and total % 50_000 == 0:
            progress(total)
    if sheet is None:
        new_sheet()
    return sheets


def export_data(con, layout, delimited, path, trim=True, per_sheet=ROWS_PER_SHEET, progress=None):
    cols = []
    for i, (_, start, end, _) in enumerate(layout.itertuples(index=False)):
        expr = f"f{i}" if delimited else f"substr(line, {start}, {max(end - start + 1, 0)})"
        cols.append(f"trim({expr})" if trim else expr)
    book, bold = _new_book(path)
    sheets = _write_sheets(book, bold, "Data", list(layout["Field Name"]),
                           iter_query(con, f"SELECT {', '.join(cols)} FROM raw ORDER BY row_no"),
                           per_sheet, progress)
    book.close()
    return sheets


def export_findings(con, layout, results, file_name, path):
    delimited = results["delimited"]
    book, bold = _new_book(path)
    summary = book.add_worksheet("Summary")
    summary.set_column(0, 0, 44)
    summary.set_column(1, 2, 20)
    summary.write_row(0, 0, ["Check", "Result", "Status"], bold)
    for i, row in enumerate(summary_rows(results, file_name), 1):
        summary.write_row(i, 0, row)
    _write_sheets(book, bold, "Duplicates", DUP_HEADER,
                  iter_query(con, "SELECT * FROM dup ORDER BY grp, row_no"))
    _write_sheets(book, bold, "Special_Chars", SPECIAL_HEADER, special_details(
        iter_query(con, "SELECT * FROM special ORDER BY row_no"),
        layout, results["pattern"], delimited))
    _write_sheets(book, bold, "Length_Errors", length_header(delimited),
                  iter_query(con, "SELECT * FROM length_err ORDER BY row_no"))
    book.close()