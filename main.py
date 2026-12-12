"""Import an Excel (.xlsx) or CSV file into a PostgreSQL table.

Each data row becomes a dict keyed by the (normalised) header names, the
columns can be renamed or filtered with a mapping, and the rows are inserted
in batches inside one transaction.

Run ``python main.py --help`` for all options.
"""

import argparse
import csv
import json
import logging
import os
import re
import sys
from datetime import date
from pathlib import Path

import openpyxl
from dotenv import load_dotenv

log = logging.getLogger("importer")

# Exit codes
EXIT_OK = 0
EXIT_INPUT_ERROR = 1  # bad file, bad mapping, bad arguments
EXIT_DB_ERROR = 3  # connection or insert failed (nothing was committed)

DB_ENV_VARS = ("DB_HOST", "DB_PORT", "DB_NAME", "DB_USER", "DB_PASSWORD")


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------


def fmt_key(key_name):
    """Turn a header such as "First Name", "IDNumber" or "E-mail Address."
    into a safe column name: first_name, id_number, e_mail_address."""
    key_name = str(key_name).strip()
    # split camelCase / PascalCase: "FirstName" -> "First Name", "IDNumber" -> "ID Number"
    key_name = re.sub(r"(?<=[a-z0-9])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])", " ", key_name)
    key_name = key_name.lower()
    # spaces, dashes and dots become underscores
    key_name = re.sub(r"[\s\-.]+", "_", key_name)
    # drop anything that is not a letter, digit or underscore
    key_name = re.sub(r"[^a-z0-9_]", "", key_name)
    # collapse repeated underscores and trim them from the ends
    key_name = re.sub(r"_+", "_", key_name).strip("_")
    return key_name


EMAIL_RE = re.compile(r"[^@\s]+@[^@\s]+\.[^@\s]+")


def valid_email(email):
    """Basic structural e-mail check (something@domain.tld, no spaces)."""
    if not email:
        return False
    return EMAIL_RE.fullmatch(str(email).strip()) is not None


def _sa_id_date(val, today=None):
    """Date of birth encoded in the first six digits (YYMMDD) of a South
    African ID number. Dates in the future are moved back a century."""
    today = today or date.today()
    yy, mm, dd = int(val[0:2]), int(val[2:4]), int(val[4:6])
    dob = date(2000 + yy, mm, dd)  # raises ValueError for an invalid date
    if dob > today:
        dob = dob.replace(year=dob.year - 100)
    return dob


def validate_idno(val):
    """Validate a 13 digit South African ID number: length, digits only,
    a real date of birth in the first six digits and the Luhn check digit."""
    if val is None:
        return False
    val = str(val).strip()
    if len(val) != 13 or not val.isdigit():
        return False

    try:
        _sa_id_date(val)
    except ValueError:
        return False

    # Luhn check: double every second digit from the right (excluding the
    # check digit), add the digits of the result, and the total must end in 0.
    total = 0
    for i, ch in enumerate(reversed(val)):
        digit = int(ch)
        if i % 2 == 1:
            digit *= 2
            if digit > 9:
                digit -= 9
        total += digit
    return total % 10 == 0


def return_dob(val, today=None):
    """Return the date of birth from a valid SA ID number as "YYYY-MM-DD",
    or None if the ID number is not valid."""
    if not validate_idno(val):
        return None
    return _sa_id_date(str(val).strip(), today).isoformat()


def clean_value(value):
    """Strip text values and turn empty strings into None (NULL)."""
    if isinstance(value, str):
        value = value.strip()
        return value or None
    return value


# --------------------------------------------------------------------------
# Reading files
# --------------------------------------------------------------------------


def _header_keys(header):
    """Normalise header cells. Blank headers are skipped (None) and duplicate
    names get a numeric suffix (name, name_2, name_3...)."""
    keys, seen = [], {}
    for cell in header:
        if cell is None or str(cell).strip() == "":
            keys.append(None)
            continue
        key = fmt_key(cell)
        if key in seen:
            seen[key] += 1
            key = f"{key}_{seen[key]}"
        else:
            seen[key] = 1
        keys.append(key)
    return keys


def _rows_to_dicts(rows, header_row, limit=None):
    """Turn a sequence of row tuples into dicts using the header row
    (1-based). Completely empty rows are skipped."""
    data, keys = [], None
    for row_num, row in enumerate(rows, start=1):
        if row_num < header_row:
            continue
        if row_num == header_row:
            keys = _header_keys(row)
            continue
        values = [clean_value(v) for v in row]
        if all(v is None for v in values):
            continue
        record = {}
        for i, key in enumerate(keys):
            if key is not None:
                record[key] = values[i] if i < len(values) else None
        data.append(record)
        if limit and len(data) >= limit:
            break

    if keys is None:
        raise ValueError(f"header row {header_row} not found in file")
    return data


def load_csv_file(path, delimiter=",", header_row=1, limit=None, encoding="utf-8-sig"):
    """Read a CSV/TXT file into a list of dicts."""
    with open(path, newline="", encoding=encoding) as f:
        return _rows_to_dicts(csv.reader(f, delimiter=delimiter), header_row, limit)


def load_xlsx_file(path, sheet=None, header_row=1, limit=None):
    """Read an .xlsx worksheet (the active one unless ``sheet`` is given)
    into a list of dicts. Formula cells give their last calculated value."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet else wb.active
        return _rows_to_dicts(ws.iter_rows(values_only=True), header_row, limit)
    finally:
        wb.close()


def load_file(path, sheet=None, delimiter=",", header_row=1, limit=None):
    """Pick the reader from the file extension."""
    suffix = Path(path).suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        return load_xlsx_file(path, sheet=sheet, header_row=header_row, limit=limit)
    if suffix in (".csv", ".txt"):
        return load_csv_file(path, delimiter=delimiter, header_row=header_row, limit=limit)
    raise ValueError(f"unsupported file type '{suffix}' (use .xlsx or .csv)")


# --------------------------------------------------------------------------
# Transforming rows
# --------------------------------------------------------------------------


def parse_mapping(map_args=None, map_file=None):
    """Build a {source_column: target_column} mapping from a JSON file and/or
    repeated ``--map source=target`` arguments. Source names are normalised
    with fmt_key so they match the file's headers."""
    mapping = {}
    if map_file:
        with open(map_file, encoding="utf-8") as f:
            loaded = json.load(f)
        if not isinstance(loaded, dict):
            raise ValueError("mapping file must contain a JSON object")
        mapping.update(loaded)
    for item in map_args or []:
        if "=" not in item:
            raise ValueError(f"invalid --map '{item}', expected source=target")
        source, target = item.split("=", 1)
        mapping[source] = target
    return {fmt_key(src): str(tgt).strip() for src, tgt in mapping.items()}


def apply_mapping(rows, mapping):
    """Keep only the mapped columns, renamed to their target names."""
    if not mapping:
        return rows
    if rows:
        missing = [src for src in mapping if src not in rows[0]]
        if missing:
            raise ValueError(f"mapped column(s) not in file: {', '.join(missing)}")
    return [{tgt: row.get(src) for src, tgt in mapping.items()} for row in rows]


def add_birthdate_from_id(rows, id_column, dob_column="birthdate"):
    """Validate the SA ID number in ``id_column`` and add ``dob_column``
    (None when the ID is missing or invalid). Returns the invalid count."""
    invalid = 0
    for row in rows:
        idno = row.get(id_column)
        if isinstance(idno, (int, float)):
            # Excel stores ID numbers as numbers, which drops leading zeros
            idno = str(int(idno)).zfill(13)
        if idno is not None:
            # remove stray characters such as spaces, dots or quotes
            idno = re.sub(r"\D", "", str(idno)) or None
            row[id_column] = idno
        dob = return_dob(idno)
        if dob is None:
            invalid += 1
        row[dob_column] = dob
    return invalid


def check_emails(rows, email_column):
    """Set invalid e-mail addresses to None. Returns the invalid count."""
    invalid = 0
    for row in rows:
        email = row.get(email_column)
        if email is not None and not valid_email(email):
            log.warning("invalid e-mail address dropped: %r", email)
            row[email_column] = None
            invalid += 1
    return invalid


# --------------------------------------------------------------------------
# Database
# --------------------------------------------------------------------------


def parse_table_name(table):
    """Split "schema.table" (or just "table") into its parts."""
    parts = table.split(".")
    if len(parts) > 2 or not all(p.strip() for p in parts):
        raise ValueError(f"invalid table name '{table}', expected schema.table or table")
    return [p.strip() for p in parts]


def build_insert(table, columns, on_conflict_do_nothing=False):
    """Build the INSERT statement for execute_values with properly quoted
    identifiers (never string-formatted)."""
    from psycopg2 import sql

    query = sql.SQL("INSERT INTO {table} ({columns}) VALUES %s").format(
        table=sql.Identifier(*parse_table_name(table)),
        columns=sql.SQL(", ").join(sql.Identifier(c) for c in columns),
    )
    if on_conflict_do_nothing:
        query = query + sql.SQL(" ON CONFLICT DO NOTHING")
    return query


def column_list(rows):
    """All column names in order of first appearance."""
    columns = []
    for row in rows:
        for key in row:
            if key not in columns:
                columns.append(key)
    return columns


def db_settings_from_env():
    """Connection settings from DB_* environment variables."""
    missing = [name for name in DB_ENV_VARS if not os.getenv(name) and name != "DB_PASSWORD"]
    if missing:
        raise ValueError(f"missing environment variable(s): {', '.join(missing)}")
    return {
        "host": os.getenv("DB_HOST"),
        "port": os.getenv("DB_PORT"),
        "dbname": os.getenv("DB_NAME"),
        "user": os.getenv("DB_USER"),
        "password": os.getenv("DB_PASSWORD"),
    }


def insert_rows(db_settings, table, rows, batch_size=1000, on_conflict_do_nothing=False):
    """Insert all rows in one transaction. Rolls back everything on error.
    Returns the number of rows sent to the database."""
    import psycopg2
    from psycopg2.extras import execute_values

    columns = column_list(rows)
    query = build_insert(table, columns, on_conflict_do_nothing)
    values = [tuple(row.get(c) for c in columns) for row in rows]

    conn = psycopg2.connect(**db_settings)
    try:
        with conn:  # commits on success, rolls back on exception
            with conn.cursor() as cur:
                for start in range(0, len(values), batch_size):
                    batch = values[start : start + batch_size]
                    execute_values(cur, query, batch, page_size=batch_size)
                    log.info("inserted rows %d-%d of %d", start + 1, start + len(batch), len(values))
    finally:
        conn.close()
    return len(values)


# --------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------


def setup_logging():
    level_name = (os.getenv("LOG_LEVEL") or "info").upper()
    level = getattr(logging, level_name, logging.INFO)
    if not isinstance(level, int):
        level = logging.INFO
    logging.basicConfig(stream=sys.stderr, level=level, format="%(levelname)s %(message)s")


def build_parser():
    p = argparse.ArgumentParser(
        description="Import an Excel (.xlsx) or CSV file into a PostgreSQL table.",
    )
    p.add_argument("file", help="path to the .xlsx or .csv file")
    p.add_argument("--table", required=True, help="target table, as schema.table or table")
    p.add_argument("--sheet", help="worksheet name (Excel only, default: active sheet)")
    p.add_argument("--delimiter", default=",", help='CSV delimiter (default ","; use ";" or "\\t" as needed)')
    p.add_argument("--header-row", type=int, default=1, help="row number that holds the column names (default 1)")
    p.add_argument("--map", action="append", metavar="SOURCE=TARGET", help="rename a column; repeat for more. Only mapped columns are imported")
    p.add_argument("--map-file", help="JSON file with {\"source column\": \"target_column\"}")
    p.add_argument("--id-column", help="column with SA ID numbers: validate them and add a birthdate column")
    p.add_argument("--dob-column", default="birthdate", help="name of the column added by --id-column (default birthdate)")
    p.add_argument("--email-column", help="column with e-mail addresses: invalid ones are set to NULL")
    p.add_argument("--on-conflict-do-nothing", action="store_true", help="add ON CONFLICT DO NOTHING to the insert")
    p.add_argument("--batch-size", type=int, default=1000, help="rows per insert batch (default 1000)")
    p.add_argument("--limit", type=int, help="only read the first N data rows (handy for testing)")
    p.add_argument("--dry-run", action="store_true", help="read and validate the file but do not touch the database")
    return p


def main(argv=None):
    load_dotenv()
    setup_logging()
    args = build_parser().parse_args(argv)
    delimiter = "\t" if args.delimiter in ("\\t", "tab") else args.delimiter

    # 1. read and transform
    try:
        parse_table_name(args.table)
        if args.header_row < 1:
            raise ValueError("--header-row must be 1 or more")
        if args.batch_size < 1:
            raise ValueError("--batch-size must be 1 or more")
        mapping = parse_mapping(args.map, args.map_file)
        rows = load_file(args.file, sheet=args.sheet, delimiter=delimiter, header_row=args.header_row, limit=args.limit)
        rows = apply_mapping(rows, mapping)
        if args.id_column:
            id_col = args.id_column if mapping else fmt_key(args.id_column)
            invalid = add_birthdate_from_id(rows, id_col, args.dob_column)
            if invalid:
                log.warning("%d row(s) have a missing or invalid ID number in '%s'", invalid, id_col)
        if args.email_column:
            email_col = args.email_column if mapping else fmt_key(args.email_column)
            check_emails(rows, email_col)
    except (OSError, ValueError, KeyError) as error:
        log.error("could not read %s: %s", args.file, error)
        return EXIT_INPUT_ERROR

    if not rows:
        log.warning("no data rows found in %s", args.file)
        return EXIT_OK

    log.info("read %d row(s) with columns: %s", len(rows), ", ".join(column_list(rows)))
    log.debug("first row: %s", rows[0])

    if args.dry_run:
        log.info("dry run: nothing inserted into %s", args.table)
        return EXIT_OK

    # 2. insert
    try:
        count = insert_rows(db_settings_from_env(), args.table, rows, args.batch_size, args.on_conflict_do_nothing)
    except ValueError as error:
        log.error("%s", error)
        return EXIT_INPUT_ERROR
    except Exception as error:  # psycopg2 errors: connection, permissions, constraint...
        log.error("database error, nothing was inserted: %s", error)
        return EXIT_DB_ERROR

    log.info("done: %d row(s) sent to %s", count, args.table)
    return EXIT_OK


if __name__ == "__main__":
    sys.exit(main())
