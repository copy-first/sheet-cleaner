"""Run with: python -m pytest. All data here is made up."""
import csv
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

import sheet_cleaner as s


def cell(v, **rule):
    """The cleaned value, or "?" and the reason when it was left alone."""
    rules = s.check_rules({"columns": {"x": rule}}, "test")
    try:
        return s.clean_cell(v, rules["columns"]["x"], s.Source([], []))[0]
    except s.NotSure as e:
        return f"? {e}"


def run(tmp_path, text, rules="", encoding="utf-8"):
    (tmp_path / "in.csv").write_bytes(text.encode(encoding))
    (tmp_path / "rules.toml").write_text(rules, encoding="utf-8")
    r = s.load_rules(tmp_path / "rules.toml")
    return s.clean(s.read(tmp_path / "in.csv", r["file"]), r)


# ---------------------------------------------------------------- text

@pytest.mark.parametrize("before, after", [
    ("  two   words ", "two words"), ("a b", "a b"), ("cafÃ©", "café"), ("Itâ€™s", "It’s"), ("cafÃƒÂ©", "café"), ("Å\u0081Ã³dÅº", "Łódź"),
    ("﻿name​", "name"), ("line one \r\n  line two", "line one\nline two"), ("", ""),
    # these must stay as they are
    ("SÃO PAULO", "SÃO PAULO"), ("café", "café"), ("Привет", "Привет"), ("«A» — 10 €", "«A» — 10 €"), ("00123", "00123"), ("1E5", "1E5"), ("\U0001f469‍\U0001f52c", "\U0001f469‍\U0001f52c"),
])
def test_text(before, after):
    assert cell(before) == after


@pytest.mark.parametrize("v, why", [("Andr�", "Letters were lost"), ("=1+1", "Begins with ="), ("#REF!", "error of a formula"), ("#N/A", "error of a formula")])
def test_text_left_alone(v, why):
    assert why in cell(v)


def test_text_rules():
    sku = {"case": "upper", "replace": [[r"(?i)^ab[ -]*(\d{4})$", r"AB-\1"]], "pattern": r"AB-\d{4}"}
    assert [cell(v, **sku) for v in ("ab 1001", "AB-1001", "ab1001")] == ["AB-1001"] * 3
    assert "pattern" in cell("AB-10", **sku)
    assert cell("NEW YORK", case="title") == "New York" and cell("o'neil-smith", case="title") == "O'neil-Smith"
    assert cell("", required=True) == "? Empty." and cell("", case="upper") == ""


# ---------------------------------------------------------------- dates

@pytest.mark.parametrize("v, want", [
    ("2025-01-06", date(2025, 1, 6)), ("2025/1/6", date(2025, 1, 6)), ("20250106", date(2025, 1, 6)), ("January 6, 2025", date(2025, 1, 6)), ("6 Jan 2025", date(2025, 1, 6)), ("06-JAN-2025", date(2025, 1, 6)),
    ("Mon, 6 January 2025", date(2025, 1, 6)), ("6th Sept 2025", date(2025, 9, 6)), ("23/01/2025", date(2025, 1, 23)), ("01/23/2025", date(2025, 1, 23)), ("05.05.2025", date(2025, 5, 5)),
    ("2025-01-06T14:30:05", datetime(2025, 1, 6, 14, 30, 5)), ("2025-01-06 00:00:00.000", date(2025, 1, 6)), ("23/01/2025 2:05 PM", datetime(2025, 1, 23, 14, 5)), ("23/01/2025 12:05 am", datetime(2025, 1, 23, 0, 5)),
    ("1850-03-01", date(1850, 3, 1)),
])
def test_dates_that_can_be_read_in_one_way(v, want):
    assert cell(v, type="date") == want


@pytest.mark.parametrize("v, why", [
    ("03/07/2025", "3 July 2025 or 7 March 2025?"), ("3.7.2025", "3 July 2025 or 7 March 2025?"), ("31/02/2025", "no such day"), ("2025-02-30", "no such day"), ("23/01/25", "two digits"), ("23-Jan-25", "two digits"),
    ("6 janvier 2025", "not an English month"), ("45661", "excel_numbers"), ("soon", "Not a date"), ("2025", "Not a date"), ("01/2025", "Not a date"), ("2025-01-06 25:00", "No such time"), ("2025-01-06 10:00:00.5", "parts of a second"),
    ("2025-01-06T10:00:00Z", "Not a date"), ("12/13-2025", "Not a date"),
])
def test_dates_left_alone(v, why):
    assert cell(v, type="date").startswith("?") and why in cell(v, type="date")


def test_date_settings():
    assert cell("03/07/2025", type="date", order="day-first") == date(2025, 7, 3)
    assert cell("03/07/2025", type="date", order="month-first") == date(2025, 3, 7)
    assert "Does not fit" in cell("01/23/2025", type="date", order="day-first")       # not turned around in silence
    assert cell("23-Jan-25", type="date", short_years=2000) == date(2025, 1, 23)
    assert cell("45661", type="date", excel_numbers=True) == date(2025, 1, 4)
    assert "?" in cell("03/07/25", type="date", short_years=2000)


# ---------------------------------------------------------------- numbers

@pytest.mark.parametrize("v, want", [
    ("12", "12"), ("-12.50", "-12.50"), ("1,234.50", "1234.50"), ("1.234,50", "1234.50"), ("1 234,5", "1234.5"), ("1 234 567", "1234567"), ("1'234.5", "1234.5"), ("89,00", "89.00"), ("0,125", "0.125"), (".5", "0.5"),
    ("1,234,567", "1234567"), ("'24.00", "24.00"), ("−5", "-5"), ("1.2345", "1.2345"), ("0", "0"), ("12,34,567.00", None), ("+7", "7"),
])
def test_numbers(v, want):
    got = cell(v, type="number")
    assert got.startswith("?") if want is None else got == Decimal(want) and s.show(got) == want


@pytest.mark.parametrize("v, why", [
    ("1,234", "1234 or 1.234?"), ("1.234", "1234 or 1.234?"), ("$5", "unit"), ("5 USD", "unit"), ("00123", "looks like a code"), ("2.1E+09", "shortened"), ("12 34", "space inside"), ("1,23.45", "do not fit"), ("1.2.3", "do not fit"),
    ("12345678901234567", "15 digits"), ("n/a", "Not a plain number"), ("(5.00)", "Not a plain number"), ("5-6", "Not a plain number"), ("-", "Not a plain number"),
])
def test_numbers_left_alone(v, why):
    assert cell(v, type="number").startswith("?") and why in cell(v, type="number")


def test_number_settings():
    assert cell("1,234", type="number", decimal=".") == 1234 and cell("1,234", type="number", decimal=",") == Decimal("1.234")
    assert "do not fit" in cell("89,00", type="number", decimal=".")
    money = {"type": "number", "units": ["$", "USD", "pcs"]}
    assert [cell(v, **money) for v in ("$1,150.00", "USD 24.00", "24 usd", "-$5", "3 pcs")] == [Decimal("1150.00"), 24, 24, -5, 3]
    assert "unit" in cell("€5", **money)


# ---------------------------------------------------------------- e-mail, phone, choice

@pytest.mark.parametrize("v, want", [(" Ann@Example.COM ", "ann@example.com"), ("mailto:ann@example.com", "ann@example.com"), ("ann+x@mail.example.com", "ann+x@mail.example.com"),
                                     ("ann.example.com", None), ("ann@example", None), ("ann@example,com", None), ("ann@@example.com", None), ("a@example.com; b@example.com", None), ("a..b@example.com", None)])
def test_email(v, want):
    got = cell(v, type="email")
    assert got == want if want else got.startswith("?")


@pytest.mark.parametrize("v, rule, want", [
    ("+44 (0)7700 900861", {}, "+447700900861"), ("0044 7700 900861", {}, "+447700900861"), ("(206) 555-0151", {"country_code": "1", "digits": 10}, "+12065550151"), ("07700 900861", {"country_code": "44", "trunk": "0"}, "+447700900861"),
    ("206 555 0151", {}, None), ("555-0151", {"country_code": "1", "digits": 10}, None), ("2.06556E+09", {"country_code": "1"}, None), ("+1 206 555 0151 ext. 4", {}, None), ("7700 900861", {"country_code": "44", "trunk": "0"}, None), ("+1 206", {}, None),
])
def test_phone(v, rule, want):
    got = cell(v, type="phone", **rule)
    assert got == want if want else got.startswith("?")


def test_choice():
    rule = {"type": "choice", "values": {"United States": ["us", "usa"], "Germany": ["Deutschland"]}}
    assert [cell(v, **rule) for v in ("U.S.A.", "united  states", "US", "DEUTSCHLAND")] == ["United States"] * 3 + ["Germany"]
    assert "Not in the list" in cell("Frence", **rule)
    assert cell("paid", type="choice", values=["Paid"]) == "Paid"


# ---------------------------------------------------------------- rows

TABLE = """Order No, Date ,Customer,Total
1,2025-01-06,Ann,10.00
,,,
2,03/07/2025, Bob ,20.00
Order No,Date,Customer,Total
1,2025-01-06,Ann,10.00
3,2025-01-08,Cleo,30.00
3,2025-01-08,Cleo,35.00
4,2025-01-09,Dan
5,2025-01-09,Eve,50.00,extra
"""
RULES = """
[rows]
duplicates = "remove"
key = "Order No"
[columns.Date]
type = "date"
[columns.Total]
type = "number"
"""


def test_rows(tmp_path):
    r = run(tmp_path, TABLE, RULES)
    assert r.header == ["Order No", "Date", "Customer", "Total", "Column 5"]
    assert [n for n, _ in r.rows] == [2, 4, 7, 8, 9, 10]
    assert dict(r.removed) == {"empty row": 1, "header repeated inside the table": 1, "copy of another row": 1}
    assert (6, s.WHOLE_ROW, "1 | 2025-01-06 | Ann | 10.00", "removed", "same as row 2") in r.changes
    assert (4, "Customer", " Bob ", "Bob", "extra spaces removed") in r.changes
    left = {(n, c): why for n, c, _, why in r.unsure}
    assert set(left) == {(4, "Date"), (7, "Order No"), (8, "Order No"), (9, s.WHOLE_ROW), (10, s.WHOLE_ROW)}
    assert "differ in Total" in left[7, "Order No"] and "3 cells, the header has 4" in left[9, s.WHOLE_ROW]
    assert r.rows[1][1][1] == "03/07/2025"          # still the value from the file


def test_copies_are_only_reported_by_default(tmp_path):
    r = run(tmp_path, "a,b\n1,2\n1,2\n")
    assert len(r.rows) == 2 and r.unsure[0][:2] == (3, s.WHOLE_ROW) and "Same as row 2" in r.unsure[0][3]
    assert run(tmp_path, "a,b\n1,2\n1,2\n", '[rows]\nduplicates = "ignore"').unsure == []


def test_header(tmp_path):
    r = run(tmp_path, "\n name ,name,,Name\n1,2,3,4\n")
    assert r.header == ["name", "name (2)", "Column 3", "Name (3)"] and [n for n, _ in r.rows] == [3]
    r = run(tmp_path, "Report 2025,\na,b\n1,2\n", "[file]\nheader_row = 2")
    assert r.header == ["a", "b"] and "above the header" in r.notes[0]


@pytest.mark.parametrize("text, encoding, rules", [("a;b\né;1,5\n", "utf-8-sig", ""), ("a\tb\né\t1,5\n", "utf-16", ""), ("a;b\né;1,5\n", "cp1252", ""), ("a|b\nж|1,5\n", "cp1251", '[file]\nencoding = "cp1251"\ndelimiter = "|"')])
def test_encodings_and_delimiters(tmp_path, text, encoding, rules):
    r = run(tmp_path, text, rules, encoding)
    assert r.header == ["a", "b"] and r.rows[0][1] in (["é", "1,5"], ["ж", "1,5"])
    assert bool(r.notes) == (encoding == "cp1252")


def test_every_difference_is_listed(tmp_path):
    """Original plus Changes must give exactly the clean table."""
    r = run(tmp_path, TABLE, RULES)
    rows = dict(enumerate(csv.reader(TABLE.splitlines()), 1))
    edits = {(n, c): (a, b) for n, c, a, b, _ in r.changes}
    for n, new in r.rows:
        for name, a, b in zip(r.header, rows[n] + [""] * 9, new):
            assert edits.get((n, name), (a, a)) == (a, s.show(b))


# ---------------------------------------------------------------- files

def test_xlsx_in_and_out(tmp_path):
    book = openpyxl.Workbook()
    ws = book.active
    for row in (["id", "when", "sum", "text", "f"], [1, datetime(2025, 1, 6), 10.5, " a ", "=1+1"], ["2", "03/07/2025", "20,50", "=x", None], [3, "1850-03-01", "7", "\u200bok", None]):
        ws.append(row)
    ws["D3"].data_type = "s"
    book.create_sheet("Other")
    book.save(tmp_path / "in.xlsx")
    (tmp_path / "r.toml").write_text('[columns.when]\ntype = "date"\n[columns.sum]\ntype = "number"\n[columns.id]\ntype = "number"\n')
    assert s.main([str(tmp_path / "in.xlsx"), "--rules", str(tmp_path / "r.toml"), "-o", str(tmp_path / "out.xlsx")]) == 0
    out = openpyxl.load_workbook(tmp_path / "out.xlsx")
    assert out.sheetnames == ["Clean", "Changes", "Not sure", "Summary"]
    ws = out["Clean"]
    assert [c.value for c in ws[2]] == [1, datetime(2025, 1, 6), 10.5, "a", "=1+1"] and ws["E2"].data_type == "s"
    assert [c.value for c in ws[3]][:4] == [2, "03/07/2025", 20.5, "=x"] and ws["D3"].data_type == "s"
    assert ws["B3"].fill.fgColor.rgb.endswith("FFE699") and ws["B2"].fill.fill_type is None
    assert [c.value for c in ws[4]][:4] == [3, "1850-03-01", 7, "ok"]
    assert {(r[0], r[1]) for r in out["Not sure"].iter_rows(min_row=2, values_only=True)} == {(2, "f"), (3, "when"), (3, "text")}
    assert any("Other" in str(r[1]) for r in out["Summary"].iter_rows(values_only=True))


def test_csv_out_and_no_overwriting(tmp_path, capsys):
    f = tmp_path / "in.csv"
    f.write_text("a,b\n x ,00123\n", encoding="utf-8")
    assert s.main([str(f), "-o", str(tmp_path / "out.csv")]) == 0
    assert (tmp_path / "out.csv").read_text(encoding="utf-8-sig").splitlines() == ["a,b", "x,00123"]
    assert len((tmp_path / "out.changes.csv").read_text().splitlines()) == 2 and (tmp_path / "out.not-sure.csv").exists()
    assert s.main([str(f), "-o", str(tmp_path / "out.csv")]) == 2 and "--force" in capsys.readouterr().err
    assert s.main([str(f), "-o", str(f), "--force"]) == 2 and "source file" in capsys.readouterr().err
    assert f.read_text(encoding="utf-8") == "a,b\n x ,00123\n"


def test_control_characters(tmp_path):
    (tmp_path / "in.csv").write_text("a,b\n\x01ok,1\n")
    assert s.main([str(tmp_path / "in.csv")]) == 0
    out = openpyxl.load_workbook(tmp_path / "in.clean.xlsx")
    assert out["Clean"]["A2"].value == "ok" and out["Changes"]["C2"].value == "\\x01ok"


def test_long_text_is_not_cut_in_silence(tmp_path, capsys):
    (tmp_path / "in.csv").write_text("a,b\n" + "x" * 40_000 + ",1\n")
    assert s.main([str(tmp_path / "in.csv")]) == 2 and ".csv file instead" in capsys.readouterr().err
    assert not (tmp_path / "in.clean.xlsx").exists()


@pytest.mark.parametrize("rules, text", [
    ("[columns.Dat]", "not in the file: Dat"), ('[columns.Date]\ntype = "dat"', "type must be"), ('[columns.Date]\ntype = "date"\nordr = "x"', "unknown setting ordr"), ('[columns.Date]\ntype = "date"\norder = "dmy"', "order must be"),
    ('[rows]\nkey = ["No"]', "not in the file: No"), ('[rows]\nduplicates = "yes"', "duplicates must be"), ('[columns.Date]\npattern = "("', "columns."), ('[columns.Date]\ntype = "choice"\nvalues = { A = ["x"], B = ["X"] }', "belongs to two"),
    ("[columns", "rules.toml"), ('[file]\nencoding = "latin-99"', "Unknown encoding"), ("[file]\nheader_row = 99", "header_row"), ("[colums.Date]", "unknown setting colums"),
])
def test_mistakes_in_the_rules(tmp_path, rules, text):
    with pytest.raises(s.CleanerError, match=text.replace("(", r"\(")):
        run(tmp_path, TABLE, rules)


# ---------------------------------------------------------------- proposals and the example

def test_inspect(tmp_path):
    f = tmp_path / "in.csv"
    f.write_text("when,day,price,mail,status,zip\n" + "".join(f"{d},03/07/2025,\"${i},{i}00.50\",a{i}@example.com,{st},0{i}123\n" for i, (d, st) in enumerate([("23/01/2025", "Paid"), ("05/01/2025", "paid "), ("06/01/2025", "PAID"), ("07/01/2025", "open"), ("08/01/2025", "Open")] * 3, 1) if i < 10))
    text = s.inspect(s.read(f, {}))
    assert '# order = "day-first"    # row 2: 23/01/2025' in text and "Nothing in the column shows" in text
    assert 'units = ["$"]' in text and '[columns."mail"]\ntype = "email"' in text and "zip" not in text
    (tmp_path / "r.toml").write_text(text, encoding="utf-8")
    s.load_rules(tmp_path / "r.toml")               # a proposal is always a valid rules file


def test_example_in_the_readme(tmp_path):
    here = Path(__file__).resolve().parent.parent
    assert s.main([str(here / "examples/orders.csv"), "--rules", str(here / "examples/rules.toml"), "-o", str(tmp_path / "out.csv")]) == 0
    readme = (here / "README.md").read_text(encoding="utf-8")
    for name in ("out.csv", "out.changes.csv", "out.not-sure.csv"):
        assert (tmp_path / name).read_text(encoding="utf-8-sig").strip() in readme
