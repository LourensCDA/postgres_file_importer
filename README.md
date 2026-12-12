# postgres_file_importer

A small command-line tool that imports an Excel (`.xlsx`) or CSV file into a PostgreSQL table.

- Reads the header row and turns each data row into a record, with clean column names
  (`First Name` -> `first_name`, `IDNumber` -> `id_number`).
- Optional column mapping to rename columns and pick which ones to import.
- Optional checks: e-mail addresses, and South African ID numbers (with a birthdate column worked out from the ID).
- Inserts in batches inside one transaction: either every row goes in, or nothing does.
- Table and column names are quoted with `psycopg2.sql`, never pasted into the SQL as plain strings.
- `--dry-run` reads and checks the file without touching the database.

## Requirements

- Python 3.10 or newer
- [pipenv](https://pypi.org/project/pipenv/)
- A PostgreSQL database with the target table already created

## Install

```sh
pip install pipenv
pipenv install          # add --dev to also install pytest
```

## Configuration (.env)

Copy `.env.example` to `.env` and fill in your connection details. `.env` is ignored by git.

```ini
LOG_LEVEL=info          # debug, info, warning, error or critical
DB_HOST=localhost
DB_PORT=5432
DB_NAME=my_database
DB_USER=my_user
DB_PASSWORD=change-me
```

Normal environment variables work too, and they take priority over `.env`.

## Usage

```sh
pipenv run python main.py FILE --table SCHEMA.TABLE [options]
```

| Option | What it does |
| --- | --- |
| `--table` | Target table, `schema.table` or `table` (required) |
| `--sheet` | Worksheet name for Excel files (default: the active sheet) |
| `--delimiter` | CSV delimiter, default `,` (use `";"` or `"\t"` as needed) |
| `--header-row` | Row number that holds the column names (default 1) |
| `--map SOURCE=TARGET` | Rename a column; repeat for more. When any mapping is given, only mapped columns are imported |
| `--map-file` | JSON file with `{"Source Column": "target_column"}` |
| `--email-column` | Set invalid e-mail addresses in this column to NULL |
| `--id-column` | Validate SA ID numbers in this column and add a birthdate column |
| `--dob-column` | Name of the column added by `--id-column` (default `birthdate`) |
| `--on-conflict-do-nothing` | Add `ON CONFLICT DO NOTHING`, so rows that hit a unique constraint are skipped |
| `--batch-size` | Rows per insert batch (default 1000) |
| `--limit` | Only read the first N data rows, handy for testing |
| `--dry-run` | Read and check the file, but do not insert anything |

Column names given to `--id-column` and `--email-column` refer to the target name when a mapping is used,
and to the cleaned file header otherwise.

### Examples

Check the sample file without a database:

```sh
pipenv run python main.py samples/people.csv --table public.people --dry-run
```

Import it, renaming columns with the sample mapping and dropping bad e-mail addresses:

```sh
pipenv run python main.py samples/people.csv --table public.people \
    --map-file samples/mapping.json --email-column email
```

A semicolon CSV with a title line above the headers:

```sh
pipenv run python main.py files/export.csv --table staging.export --delimiter ";" --header-row 2
```

A named Excel sheet, renaming two columns on the command line and skipping duplicates:

```sh
pipenv run python main.py files/members.xlsx --sheet Members --table staging.members \
    --map "Member No=member_no" --map "Full Name=full_name" --on-conflict-do-nothing
```

The target table must exist and its column names must match the (mapped) column names in the file.
For the sample mapping that would be:

```sql
CREATE TABLE public.people (
    id         serial PRIMARY KEY,
    first_name text,
    surname    text,
    email      text
);
```

### South African ID numbers

`--id-column id_number` checks every value in that column: 13 digits, a real date of birth in the first six digits,
and the check digit. A `birthdate` column (or the name given with `--dob-column`) is added with the date of birth
for valid numbers and NULL for missing or invalid ones. The number of invalid rows is logged as a warning.

Numbers stored as numbers in Excel (which loses leading zeros) and numbers with spaces or dots are cleaned up first.
A date of birth that would be in the future is moved back a century, so `30...` is 1930 and `05...` is 2005.

## Exit codes

| Code | Meaning |
| --- | --- |
| 0 | Success (or a dry run, or an empty file) |
| 1 | Input problem: file not found or unreadable, bad mapping, bad table name, missing DB settings |
| 2 | Invalid command-line arguments |
| 3 | Database error; the transaction was rolled back and nothing was inserted |

## Tests

The tests cover the helpers and the file readers and do not need a database.

```sh
pipenv install --dev
pipenv run pytest
```

The ID numbers in the tests are synthetic, made with a test helper that calculates the check digit.
The sample data is made up.
