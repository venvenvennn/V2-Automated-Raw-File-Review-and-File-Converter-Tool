"""Core logic: layout parsing, loading (TXT or Parquet), validation and Excel export."""
import csv
import io
import re

import pandas as pd
import xlsxwriter

ROWS_PER_SHEET = 1_000_000
BATCH = 20_000
FIXED, DELIMITED, PARQUET = "fixed", "delimited", "parquet"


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


def _q(name):
    return '"' + str(name).replace('"', '""') + '"'


def _lit(text):
    return "'" + str(text).replace("'", "''") + "'"


# ---------- loading: TXT ----------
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


def load_table(con, csv_path, n_cols, fielded):
    cols = {"row_no": "BIGINT", "line": "VARCHAR", "n_fields": "INTEGER"}
    if fielded:
        cols.update({f"f{i}": "VARCHAR" for i in range(n_cols)})
    spec = ", ".join(f"'{k}': '{v}'" for k, v in cols.items())
    con.execute("DROP TABLE IF EXISTS raw")
    con.execute(
        f"CREATE TABLE raw AS SELECT * FROM read_csv({_lit(csv_path)}, header=false, "
        f"auto_detect=false, columns={{{spec}}}, delim=',', quote='\"', escape='\"', "
        "allow_quoted_nulls=false, max_line_size=20000000)")


# ---------- loading: Parquet ----------
def parquet_columns(file):
    """Column names of an uploaded Parquet file (reads only the footer)."""
    import pyarrow.parquet as pq
    file.seek(0)
    names = list(pq.ParquetFile(file).schema_arrow.names)
    file.seek(0)
    return names


def parquet_plan(names, layout):
    """How to read the Parquet file.
    ('columns', [parquet column per layout field], [unused columns]) when it has one column
    per layout field, or ('lines', column, []) when it has a single column holding whole
    fixed-width lines."""
    lookup = {}
    for n in names:
        lookup.setdefault(n.strip().lower(), n)
    wanted = [f.strip().lower() for f in layout["Field Name"]]
    missing = [f for f, w in zip(layout["Field Name"], wanted) if w not in lookup]
    if not missing:
        used = [lookup[w] for w in wanted]
        return "columns", used, [n for n in names if n not in used]
    if len(names) == 1:
        return "lines", names[0], []
    raise ValueError("The Parquet file has no column for: " + ", ".join(missing)
                     + ". Column names must match the layout's Field Names.")


def load_parquet(con, path, plan):
    """Load into the same 'raw' table as TXT. Returns the effective mode."""
    kind, cols = plan[0], plan[1]
    src = f"read_parquet({_lit(path)}, file_row_number = true)"
    con.execute("DROP TABLE IF EXISTS raw")
    if kind == "lines":
        con.execute(
            f"CREATE TABLE raw AS SELECT file_row_number + 1 AS row_no, "
            f"coalesce(CAST({_q(cols)} AS VARCHAR), '') AS line, CAST(0 AS INTEGER) AS n_fields "
            f"FROM {src}")
        return FIXED
    text = [f"CAST({_q(c)} AS VARCHAR)" for c in cols]
    joined = ", ".join(f"coalesce({t}, '')" for t in text)
    fields = ", ".join(f"{t} AS f{i}" for i, t in enumerate(text))
    con.execute(
        f"CREATE TABLE raw AS SELECT file_row_number + 1 AS row_no, "
        f"concat_ws(' | ', {joined}) AS line, CAST({len(cols)} AS INTEGER) AS n_fields, {fields} "
        f"FROM {src}")
    return PARQUET


def count_rows(con):
    return con.execute("SELECT count(*) FROM raw").fetchone()[0]


# ---------- validation ----------
def special_pattern(extra_allowed=""):
    extra = "".join("\\" + c if c in "\\[]^-" else c for c in extra_allowed)
    return f"[^A-Za-z0-9 {extra}]"


def labels(mode):
    if mode == DELIMITED:
        return dict(wrong="Wrong field count", expected="Expected fields",
                    max="Maximum fields found", min="Minimum fields found",
                    above="Above expected", below="Below expected",
                    section="Field count check", errors="Field count errors",
                    dist="Field count")
    if mode == PARQUET:
        return dict(wrong="Wrong field length", expected="Expected record length",
                    max="Maximum record length found", min="Minimum record length found",
                    above="Records with a field too long", below="Records with a field too short",
                    section="Field length check", errors="Field length errors",
                    dist="Record length")
    return dict(wrong="Wrong length", expected="Expected length",
                max="Maximum length found", min="Minimum length found",
                above="Above expected", below="Below expected",
                section="Record length check", errors="Row length errors",
                dist="Record length")


FIELD_HEADER = ["Field", "Layout Length", "Max Length Found", "Min Length Found",
                "Rows Too Long", "Rows Too Short"]


def run_checks(con, layout, mode, extra_allowed="", exact_fields=False):
    """exact_fields (Parquet only): every field must be exactly its layout Length.
    When False, a field is only an error when it is longer than its layout Length,
    because Parquet usually stores values without their padding spaces."""
    fielded = mode != FIXED
    n = len(layout)
    names = list(layout["Field Name"])
    lens = [int(x) for x in layout["Length"]]
    pattern = special_pattern(extra_allowed)
    lit = pattern.replace("'", "''")
    # In delimited/Parquet data the field values are checked, not the joined line.
    target = " || ".join(f"coalesce(f{i}, '')" for i in range(n)) if fielded else "line"
    part = ", ".join(f"f{i}" for i in range(n)) if mode == PARQUET else "line"

    con.execute("DROP TABLE IF EXISTS dup")
    con.execute(f"""
        CREATE TABLE dup AS
        SELECT dense_rank() OVER (ORDER BY first_row) AS grp, cnt, row_no, first_row, line
        FROM (SELECT row_no, line,
                     count(*) OVER (PARTITION BY {part}) AS cnt,
                     min(row_no) OVER (PARTITION BY {part}) AS first_row
              FROM raw) t
        WHERE cnt > 1""")

    con.execute("DROP TABLE IF EXISTS special")
    con.execute(f"CREATE TABLE special AS SELECT * FROM raw WHERE regexp_matches({target}, '{lit}')")

    con.execute("DROP TABLE IF EXISTS length_err")
    field_stats, longer, shorter = [], None, None
    if mode == DELIMITED:
        expected = measure_target = n
        measure = "n_fields"
        con.execute(f"""
            CREATE TABLE length_err AS
            SELECT row_no, {n} AS expected, n_fields AS actual, n_fields - {n} AS difference,
                   CASE WHEN n_fields > {n} THEN 'Too many fields' ELSE 'Too few fields' END AS issue,
                   line
            FROM raw WHERE n_fields <> {n}""")
    elif mode == FIXED:
        expected = measure_target = int(layout["End Position"].max())
        measure = "length(line)"
        con.execute(f"""
            CREATE TABLE length_err AS
            SELECT row_no, {expected} AS expected, length(line) AS actual,
                   length(line) - {expected} AS difference,
                   CASE WHEN length(line) > {expected} THEN 'Too long' ELSE 'Too short' END AS issue,
                   line
            FROM raw WHERE length(line) <> {expected}""")
    else:  # PARQUET: one column per field, so lengths are checked field by field
        expected = measure_target = sum(lens)
        measure = " + ".join(f"coalesce(length(f{i}), 0)" for i in range(n))
        over = [f"length(f{i}) > {L}" for i, L in enumerate(lens)]
        under = [f"coalesce(length(f{i}), 0) < {L}" for i, L in enumerate(lens)]
        any_over, any_under = "(" + " OR ".join(over) + ")", "(" + " OR ".join(under) + ")"
        flag = f"({any_over} OR {any_under})" if exact_fields else any_over
        parts = []
        for i, (name, L) in enumerate(zip(names, lens)):
            size = f"CAST(coalesce(length(f{i}), 0) AS VARCHAR)"
            parts.append(f"CASE WHEN {over[i]} THEN {_lit(name)} || ' (' || {size} || ' > {L})'"
                         + (f" WHEN {under[i]} THEN {_lit(name)} || ' (' || {size} || ' < {L})'"
                            if exact_fields else "") + " END")
        issue = (f"CASE WHEN {any_over} AND {any_under} THEN 'Too long and too short' "
                 f"WHEN {any_over} THEN 'Too long' ELSE 'Too short' END"
                 if exact_fields else "'Too long'")
        con.execute(f"""
            CREATE TABLE length_err AS
            SELECT row_no, {expected} AS expected, ({measure}) AS actual,
                   ({measure}) - {expected} AS difference, {issue} AS issue,
                   concat_ws('; ', {', '.join(parts)}) AS details, line
            FROM raw WHERE {flag}""")
        longer = con.execute(f"SELECT count(*) FROM raw WHERE {any_over}").fetchone()[0]
        shorter = (con.execute(f"SELECT count(*) FROM raw WHERE {any_under}").fetchone()[0]
                   if exact_fields else "n/a")
        aggs = []
        for i, L in enumerate(lens):
            aggs += [f"max(length(f{i}))", f"min(length(f{i}))",
                     f"count(*) FILTER (WHERE {over[i]})",
                     f"count(*) FILTER (WHERE {under[i]})"]
        row = con.execute("SELECT " + ", ".join(aggs) + " FROM raw").fetchone()
        for i, (name, L) in enumerate(zip(names, lens)):
            a, b, c, d = row[4 * i: 4 * i + 4]
            field_stats.append((name, L, a or 0, b or 0, c or 0, d if exact_fields else "n/a"))

    one = lambda sql: con.execute(sql).fetchone()[0] or 0
    if mode != PARQUET:
        longer = one(f"SELECT count(*) FROM raw WHERE {measure} > {measure_target}")
        shorter = one(f"SELECT count(*) FROM raw WHERE {measure} < {measure_target}")
    return {
        "mode": mode, "pattern": pattern, "exact_fields": exact_fields,
        "total": one("SELECT count(*) FROM raw"),
        "dup_rows": one("SELECT count(*) FROM dup"),
        "dup_groups": one("SELECT max(grp) FROM dup"),
        "special_rows": one("SELECT count(*) FROM special"),
        "length_rows": one("SELECT count(*) FROM length_err"),
        "longer": longer, "shorter": shorter, "expected": expected,
        "max_found": one(f"SELECT max({measure}) FROM raw"),
        "min_found": one(f"SELECT min({measure}) FROM raw"),
        "rows_with_issues": one(
            "SELECT count(*) FROM (SELECT row_no FROM dup UNION SELECT row_no FROM special "
            "UNION SELECT row_no FROM length_err) u"),
        "distribution": con.execute(
            f"SELECT {measure} AS len, count(*) FROM raw GROUP BY 1 ORDER BY 1").fetchall(),
        "field_stats": field_stats,
    }


def summary_rows(r, file_name):
    L = labels(r["mode"])
    status = lambda c: "PASS" if c == 0 else "FAIL"
    return [
        ("File", file_name, ""),
        ("Total records", r["total"], ""),
        ("Records with at least one issue", r["rows_with_issues"], status(r["rows_with_issues"])),
        ("Duplicate records (all copies)", r["dup_rows"], status(r["dup_rows"])),
        ("Duplicate groups", r["dup_groups"], ""),
        ("Records with special/Unicode characters", r["special_rows"], status(r["special_rows"])),
        ("Records with " + L["wrong"].lower(), r["length_rows"], status(r["length_rows"])),
        (L["expected"], r["expected"], ""),
        (L["max"], r["max_found"], ""),
        (L["min"], r["min_found"], ""),
        (L["above"], r["longer"], ""),
        (L["below"], r["shorter"], ""),
    ]


def iter_query(con, sql):
    cur = con.execute(sql)
    while rows := cur.fetchmany(BATCH):
        yield from rows


def word_at(text, index):
    """The space-separated word in text that contains position index."""
    for m in re.finditer(r"\S+", text):
        if m.start() <= index < m.end():
            return m.group()
    return text[index]  # the character is itself a tab or other whitespace


def special_details(rows, layout, pattern, fielded):
    """rows: (row_no, line, n_fields[, f0..]) -> (row, words, characters, locations, line)."""
    regex = re.compile(pattern)
    spans = list(zip(layout["Field Name"], layout["Start Position"], layout["End Position"]))
    last_end = max(s[2] for s in spans)
    for row in rows:
        row_no, line = row[0], row[1]
        words, found, where = [], [], []
        if fielded:
            for (name, _, _), value in zip(spans, row[3:]):
                for m in regex.finditer(value or ""):
                    words.append(word_at(value, m.start()))
                    found.append(m.group())
                    where.append(f"{name}, char {m.start() + 1}")
        else:
            for m in regex.finditer(line):
                pos = m.start() + 1
                name, start, end = next(
                    (s for s in spans if s[1] <= pos <= s[2]),
                    ("(outside layout)", last_end + 1 if pos > last_end else 1, len(line)))
                # Cut at the field edges so neighbouring fields do not join the word.
                words.append(word_at(line[start - 1:end], pos - start))
                found.append(m.group())
                where.append(f"{name}, position {pos}")
        chars = " ".join(f"{c if c.isprintable() else '?'} (U+{ord(c):04X})"
                         for c in dict.fromkeys(found))
        more = f"; +{len(where) - 20} more" if len(where) > 20 else ""
        yield (row_no, "; ".join(dict.fromkeys(words)), chars,
               "; ".join(where[:20]) + more, line)


def _row_name(mode):
    return "Row Number" if mode == PARQUET else "Line Number"


def dup_header(mode):
    return ["Group", "Copies", _row_name(mode), "First Seen At", "Record"]


def special_header(mode):
    return [_row_name(mode), "Word", "Characters", "Where Found", "Record"]


def length_header(mode):
    unit = "Fields" if mode == DELIMITED else "Length"
    head = [_row_name(mode), f"Expected {unit}", f"Actual {unit}", "Difference", "Issue"]
    return head + (["Fields Affected"] if mode == PARQUET else []) + ["Record"]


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


def export_data(con, layout, fielded, path, trim=True, per_sheet=ROWS_PER_SHEET, progress=None):
    cols = []
    for i, (_, start, end, _) in enumerate(layout.itertuples(index=False)):
        expr = f"f{i}" if fielded else f"substr(line, {start}, {max(end - start + 1, 0)})"
        cols.append(f"trim({expr})" if trim else expr)
    book, bold = _new_book(path)
    sheets = _write_sheets(book, bold, "Data", list(layout["Field Name"]),
                           iter_query(con, f"SELECT {', '.join(cols)} FROM raw ORDER BY row_no"),
                           per_sheet, progress)
    book.close()
    return sheets


def export_findings(con, layout, results, file_name, path):
    mode = results["mode"]
    book, bold = _new_book(path)
    summary = book.add_worksheet("Summary")
    summary.set_column(0, 0, 44)
    summary.set_column(1, 2, 20)
    summary.write_row(0, 0, ["Check", "Result", "Status"], bold)
    for i, row in enumerate(summary_rows(results, file_name), 1):
        summary.write_row(i, 0, row)
    if results["field_stats"]:
        _write_sheets(book, bold, "Field_Lengths", FIELD_HEADER, results["field_stats"])
    _write_sheets(book, bold, "Duplicates", dup_header(mode),
                  iter_query(con, "SELECT * FROM dup ORDER BY grp, row_no"))
    _write_sheets(book, bold, "Special_Chars", special_header(mode), special_details(
        iter_query(con, "SELECT * FROM special ORDER BY row_no"),
        layout, results["pattern"], mode != FIXED))
    _write_sheets(book, bold, "Length_Errors", length_header(mode),
                  iter_query(con, "SELECT * FROM length_err ORDER BY row_no"))
    book.close()