"""Tests for the pure helpers and file readers. No database needed.

All ID numbers below are synthetic: made-up dates and sequence numbers with a
check digit calculated by ``with_check_digit``. They do not belong to anyone.
"""

import json
import sys
from datetime import date
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import main  # noqa: E402


def with_check_digit(first12):
    """Independent implementation of the SA ID check digit, used to build
    synthetic test numbers."""
    odd_sum = sum(int(first12[i]) for i in range(0, 12, 2))
    doubled = str(int(first12[1:12:2]) * 2)
    total = odd_sum + sum(int(c) for c in doubled)
    return first12 + str((10 - total % 10) % 10)


# ---------------------------------------------------------------- fmt_key

@pytest.mark.parametrize(
    "raw, expected",
    [
        ("First Name", "first_name"),
        ("  Surname  ", "surname"),
        ("FirstName", "first_name"),
        ("IDNumber", "id_number"),
        ("ID_NO", "id_no"),
        ("E-mail Address", "e_mail_address"),
        ("Policy No.", "policy_no"),
        ("Amount (ZAR)", "amount_zar"),
        ("already_snake_case", "already_snake_case"),
        (2024, "2024"),
    ],
)
def test_fmt_key(raw, expected):
    assert main.fmt_key(raw) == expected


# ------------------------------------------------------------ valid_email

@pytest.mark.parametrize("email", ["jane@example.com", "a.b+tag@mail.example.co.za", " x@y.org "])
def test_valid_email_accepts(email):
    assert main.valid_email(email)


@pytest.mark.parametrize("email", ["", None, "no-at-sign.com", "two@@example.com", "spaces in@example.com", "x@nodot"])
def test_valid_email_rejects(email):
    assert not main.valid_email(email)


# ---------------------------------------------------------- validate_idno

def test_helper_matches_known_values():
    assert with_check_digit("800101500908") == "8001015009087"
    assert with_check_digit("950715012308") == "9507150123086"


@pytest.mark.parametrize("idno", ["8001015009087", "9507150123086", "0402295123085", 8001015009087, " 8001015009087 "])
def test_validate_idno_valid(idno):
    assert main.validate_idno(idno)


@pytest.mark.parametrize(
    "idno",
    [
        None,
        "",
        "8001015009088",   # wrong check digit
        "800101500908",    # 12 digits
        "80010150090870",  # 14 digits
        "80010150O9087",   # letter O instead of zero
        with_check_digit("801301500908"),  # month 13
        with_check_digit("010229500908"),  # 29 Feb in a non-leap year
    ],
)
def test_validate_idno_invalid(idno):
    assert not main.validate_idno(idno)


# ------------------------------------------------------------- return_dob

def test_return_dob_century_handling():
    today = date(2026, 6, 1)
    assert main.return_dob("8001015009087", today) == "1980-01-01"
    assert main.return_dob("0402295123085", today) == "2004-02-29"
    # 2030 would be in the future, so it must be 1930
    assert main.return_dob(with_check_digit("300101500908"), today) == "1930-01-01"
    # later in the same year than "today" -> previous century
    assert main.return_dob(with_check_digit("261231500908"), today) == "1926-12-31"
    assert main.return_dob(with_check_digit("260101500908"), today) == "2026-01-01"


def test_return_dob_invalid_id():
    assert main.return_dob("8001015009088") is None
    assert main.return_dob(None) is None


# ------------------------------------------------------------ file reading

def test_load_csv_file(tmp_path):
    f = tmp_path / "people.csv"
    f.write_text(
        "First Name;Surname;E-mail Address;\n"
        "Jane ; Doe;jane@example.com;\n"
        ";;;\n"
        "John;Smith;;\n",
        encoding="utf-8",
    )
    rows = main.load_csv_file(f, delimiter=";")
    assert rows == [
        {"first_name": "Jane", "surname": "Doe", "e_mail_address": "jane@example.com"},
        {"first_name": "John", "surname": "Smith", "e_mail_address": None},
    ]


def test_load_csv_header_row_limit_and_duplicates(tmp_path):
    f = tmp_path / "report.csv"
    f.write_text("Report title\n\nName,Name,Code\nA,B,1\nC,D,2\nE,F,3\n", encoding="utf-8")
    rows = main.load_csv_file(f, header_row=3, limit=2)
    assert rows == [{"name": "A", "name_2": "B", "code": "1"}, {"name": "C", "name_2": "D", "code": "2"}]


def test_load_csv_missing_header_row(tmp_path):
    f = tmp_path / "short.csv"
    f.write_text("a,b\n", encoding="utf-8")
    with pytest.raises(ValueError):
        main.load_csv_file(f, header_row=5)


def test_sample_csv_loads():
    rows = main.load_file(Path(__file__).resolve().parent.parent / "samples" / "people.csv")
    assert len(rows) >= 3
    assert set(rows[0]) == {"first_name", "last_name", "email", "city"}


def test_load_xlsx_file(tmp_path):
    f = tmp_path / "people.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Other"
    ws = wb.create_sheet("Members")
    ws.append(["Member No", "FirstName", "ID Number"])
    ws.append([1, "Jane", 8001015009087])
    ws.append([None, None, None])
    ws.append([2, "John", "9507150123086"])
    wb.save(f)

    rows = main.load_file(f, sheet="Members")
    assert rows == [
        {"member_no": 1, "first_name": "Jane", "id_number": 8001015009087},
        {"member_no": 2, "first_name": "John", "id_number": "9507150123086"},
    ]


def test_unsupported_extension(tmp_path):
    with pytest.raises(ValueError):
        main.load_file(tmp_path / "data.json")


# ------------------------------------------------------ transformations

def test_parse_and_apply_mapping(tmp_path):
    map_file = tmp_path / "map.json"
    map_file.write_text(json.dumps({"First Name": "firstname"}), encoding="utf-8")
    mapping = main.parse_mapping(["Surname=lastname"], str(map_file))
    assert mapping == {"first_name": "firstname", "surname": "lastname"}

    rows = [{"first_name": "Jane", "surname": "Doe", "extra": "x"}]
    assert main.apply_mapping(rows, mapping) == [{"firstname": "Jane", "lastname": "Doe"}]


def test_mapping_errors():
    with pytest.raises(ValueError):
        main.parse_mapping(["no_equals_sign"])
    with pytest.raises(ValueError):
        main.apply_mapping([{"a": 1}], {"missing": "b"})


def test_add_birthdate_from_id():
    young = with_check_digit("050315500908")  # leading zero, stored as a number in Excel
    rows = [
        {"id_number": 8001015009087},
        {"id_number": int(young)},
        {"id_number": "800101 5009 087"},
        {"id_number": "1234567890123"},
        {"id_number": None},
    ]
    invalid = main.add_birthdate_from_id(rows, "id_number")
    assert invalid == 2
    assert rows[0] == {"id_number": "8001015009087", "birthdate": "1980-01-01"}
    assert rows[1] == {"id_number": young, "birthdate": "2005-03-15"}
    assert rows[2]["birthdate"] == "1980-01-01"
    assert rows[3]["birthdate"] is None
    assert rows[4]["birthdate"] is None


def test_check_emails():
    rows = [{"email": "jane@example.com"}, {"email": "not-an-email"}, {"email": None}]
    assert main.check_emails(rows, "email") == 1
    assert [r["email"] for r in rows] == ["jane@example.com", None, None]


# ------------------------------------------------------------- database

def test_parse_table_name():
    assert main.parse_table_name("public.people") == ["public", "people"]
    assert main.parse_table_name("people") == ["people"]
    for bad in ["a.b.c", ".people", "public.", ""]:
        with pytest.raises(ValueError):
            main.parse_table_name(bad)


def test_build_insert_uses_identifiers():
    query = main.build_insert("staging.people", ["first_name", "last_name"], on_conflict_do_nothing=True)
    text = repr(query)
    assert "Identifier('staging', 'people')" in text
    assert "Identifier('first_name')" in text
    assert "ON CONFLICT DO NOTHING" in text


def test_column_list_keeps_order():
    assert main.column_list([{"b": 1, "a": 2}, {"a": 3, "c": 4}]) == ["b", "a", "c"]


def test_dry_run_exit_code(tmp_path, monkeypatch):
    monkeypatch.delenv("DB_HOST", raising=False)
    f = tmp_path / "people.csv"
    f.write_text("name,email\nJane,jane@example.com\n", encoding="utf-8")
    assert main.main([str(f), "--table", "public.people", "--dry-run"]) == main.EXIT_OK
    assert main.main([str(tmp_path / "missing.csv"), "--table", "public.people", "--dry-run"]) == main.EXIT_INPUT_ERROR
    assert main.main([str(f), "--table", "a.b.c", "--dry-run"]) == main.EXIT_INPUT_ERROR
