"""Cleans a CSV or XLSX table by written rules and lists every change.

    sheet-cleaner --inspect orders.csv > rules.toml          propose rules; read them and correct them
    sheet-cleaner orders.csv --rules rules.toml -o clean.xlsx

Two promises:
  * every edited cell and every removed row is listed, with the value before and after;
  * a value that cannot be read with certainty is not edited. It stays as it was and is listed under "Not sure".
"""
import argparse
import csv
import io
import json
import re
import sys
import tomllib
import unicodedata
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.datetime import CALENDAR_WINDOWS_1900, from_excel

__version__ = "1.0.0"

XLSX_ROWS, XLSX_TEXT = 1_048_576, 32_767            # what one sheet and one cell can hold


class CleanerError(Exception):
    """The file or the rules do not fit. The text is shown to the user."""


class NotSure(Exception):
    """The value is left alone; the text says why."""


# ---------------------------------------------------------------- reading

@dataclass
class Source:
    header: list[Any]
    rows: list[tuple[int, list[Any]]]               # (row number as a spreadsheet shows it, cells)
    notes: list[str] = field(default_factory=list)
    is_text: bool = True                            # CSV: every cell is text
    epoch: datetime = CALENDAR_WINDOWS_1900
    formulas: set[tuple[int, int]] = field(default_factory=set)     # formulas without a saved result


def read_csv(path: Path, options: dict[str, Any]) -> Source:
    raw, notes = path.read_bytes(), []
    encoding = options.get("encoding")
    if not encoding:
        if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
            encoding = "utf-16"
        else:
            encoding = "utf-8-sig"
            try:
                raw.decode(encoding)
            except UnicodeDecodeError:
                encoding = "cp1252"
                notes.append("The file is not UTF-8. It was read as Windows-1252. If letters look wrong, set encoding in the rules, for example encoding = \"cp1251\".")
    try:
        text = raw.decode(encoding)
    except LookupError:
        raise CleanerError(f"Unknown encoding {encoding}") from None
    except UnicodeDecodeError as e:
        raise CleanerError(f"{path} cannot be read as {encoding}: {e.reason} at byte {e.start}") from e
    delimiter = options.get("delimiter") or guess_delimiter(text)
    csv.field_size_limit(2**31 - 1)
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    try:
        table = list(enumerate(reader, 1))
    except csv.Error as e:
        raise CleanerError(f"{path}, line {reader.line_num}: {e}") from e
    return split_header(table, options, Source([], [], notes))


def guess_delimiter(text: str) -> str:
    """The sign that splits the first lines into the same number of cells, more than one."""
    best, score = ",", 0.0
    for d in ",;\t|":
        sizes = [len(r) for r, _ in zip(csv.reader(io.StringIO(text[:200_000], newline=""), delimiter=d), range(50)) if r]
        if sizes:
            size, times = Counter(sizes).most_common(1)[0]
            if size > 1 and times / len(sizes) * (1 + min(size, 50) / 1000) > score:
                best, score = d, times / len(sizes) * (1 + min(size, 50) / 1000)
    return best


def has_formulas(path: Path) -> bool:
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.startswith("xl/worksheets/") and name.endswith(".xml"):
                with z.open(name) as f:
                    tail = b""
                    while block := f.read(1 << 20):
                        if re.search(rb"<(\w+:)?f[ >/]", tail + block):
                            return True
                        tail = block[-20:]
    return False


def read_xlsx(path: Path, options: dict[str, Any]) -> Source:
    try:
        book = openpyxl.load_workbook(path, data_only=True)
        formulas = openpyxl.load_workbook(path) if has_formulas(path) else None        # the second copy costs memory
    except Exception as e:                          # openpyxl raises many kinds for a damaged file
        raise CleanerError(f"Cannot read {path}: {e}") from e
    name = options.get("sheet") or book.active.title
    if name not in book.sheetnames:
        raise CleanerError(f"No sheet {name!r}. The file has: {', '.join(book.sheetnames)}")
    notes = []
    if len(book.sheetnames) > 1:
        notes.append(f"Only the sheet {name!r} was cleaned. Others: {', '.join(x for x in book.sheetnames if x != name)}")
    if not hasattr(book[name], "iter_rows"):
        raise CleanerError(f"{name!r} is a chart, not a table")
    table, lost, count = [], set(), 0
    originals = formulas[name].iter_rows() if formulas else iter(())
    for n, values in enumerate(book[name].iter_rows(values_only=True), 1):
        cells = list(values)
        for i, o in enumerate(next(originals, ())):
            if o.data_type == "f":
                count += 1
                if cells[i] is None:
                    cells[i] = str(o.value)
                    lost.add((n, i))
        table.append((n, cells))
    width = max((i + 1 for _, r in table for i, v in enumerate(r) if v not in (None, "")), default=0)
    table = [(n, r[:width]) for n, r in table]
    if count:
        notes.append(f"{count} formulas were replaced by their saved results.")
    if book[name].merged_cells.ranges:
        notes.append(f"The sheet has {len(book[name].merged_cells.ranges)} merged areas. Only their first cell holds a value.")
    return split_header(table, options, Source([], [], notes, False, book.epoch, lost))


def split_header(table: list[tuple[int, list[Any]]], options: dict[str, Any], s: Source) -> Source:
    at = options.get("header_row", 0)
    if not at:                                      # the first row that is not empty
        at = next((n for n, r in table if any(v not in (None, "") for v in r)), 0)
    if not at or at > len(table):
        raise CleanerError("The table is empty" if not at else f"header_row = {at}, but the file has {len(table)} rows")
    if at > 1 and any(v not in (None, "") for _, r in table[:at - 1] for v in r):
        s.notes.append(f"Rows 1 to {at - 1} above the header were left out.")
    s.header, s.rows = table[at - 1][1], table[at:]
    s.header_row = at
    return s


def read(path: Path, options: dict[str, Any]) -> Source:
    if not path.is_file():
        raise CleanerError(f"File not found: {path}")
    kind = path.suffix.lower()
    if kind in (".xlsx", ".xlsm"):
        return read_xlsx(path, options)
    if kind in (".csv", ".tsv", ".txt"):
        return read_csv(path, {"delimiter": "\t", **options} if kind == ".tsv" else options)
    raise CleanerError(f"{path}: only .csv, .tsv, .txt, .xlsx and .xlsm are supported")


# ---------------------------------------------------------------- rules for one cell

BROKEN = re.compile("[Â-ô][\u0080-¿ŒœŠšŸŽžƒˆ˜–—‘-„†-•…‰‹›€™]")
JUNK = re.compile("[​﻿\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")      # invisible, and never wanted in a table


def as_bytes(s: str) -> bytes:
    """Windows-1252, where the five codes without a letter stay what they are."""
    return b"".join(bytes([ord(c)]) if ord(c) in (0x81, 0x8D, 0x8F, 0x90, 0x9D) else c.encode("cp1252") for c in s)


def tidy(s: str) -> tuple[str, list[str]]:
    """Repairs that are right for every text: UTF-8 read as Windows-1252, invisible characters, extra spaces."""
    why, t = [], s
    for _ in range(2):
        if BROKEN.search(t):
            try:
                t = as_bytes(t).decode("utf-8")
            except UnicodeError:
                break
    if t != s:
        why.append("broken characters repaired")
    u = JUNK.sub("", t)
    if u != t:
        why.append("invisible characters removed")
    v = "\n".join(re.sub(r"[^\S\n]+", " ", line).strip() for line in re.sub(r"\r\n?", "\n", u).split("\n")).strip()
    if v != u:
        why.append("extra spaces removed")
    return v, why


MONTHS = {m: i for i, names in enumerate(("jan january", "feb february", "mar march", "apr april", "may", "jun june", "jul july", "aug august",
                                          "sep sept september", "oct october", "nov november", "dec december"), 1) for m in names.split()}
CLOCK = re.compile(r"[T ,]+(\d{1,2}):(\d\d)(?::(\d\d)(?:\.(\d+))?)?\s*([ap]\.?m\.?)?$", re.I)


def make_date(y: int, m: int, d: int) -> date | None:
    try:
        return date(y, m, d) if y >= 1000 else None
    except ValueError:
        return None


def parse_date(v: Any, c: dict[str, Any], epoch: datetime = CALENDAR_WINDOWS_1900) -> date:
    if isinstance(v, datetime):
        return v if v.time() != time() else v.date()
    if isinstance(v, date):
        return v
    s = str(v)
    if isinstance(v, (int, float)) or re.fullmatch(r"\d{5}(\.\d+)?", s):
        if not c.get("excel_numbers"):
            raise NotSure("A number, not a date. If it is an Excel day number, set excel_numbers = true.")
        if not 1 <= float(v) < 80_000:
            raise NotSure("Not a day number of this century or the last one.")
        d = from_excel(float(v), epoch)
        return d if isinstance(d, datetime) and d.time() != time() else d.date() if isinstance(d, datetime) else d
    clock = None
    if m := CLOCK.search(s):
        h, half = int(m[1]), (m[5] or "").lower()[:1]
        if (m[4] or "").strip("0"):
            raise NotSure("It has parts of a second, and a date cell would lose them.")
        if half and not 1 <= h <= 12 or h > 23 or int(m[2]) > 59 or int(m[3] or 0) > 59:
            raise NotSure("No such time.")
        clock, s = time(h % 12 + (12 if half == "p" else 0) if half else h, int(m[2]), int(m[3] or 0)), s[:m.start()]
    d = parse_day(s.strip(), c)
    return datetime.combine(d, clock) if clock and clock != time() else d


def parse_day(s: str, c: dict[str, Any]) -> date:
    def year(text: str) -> int:
        if len(text) == 4:
            return int(text)
        if "short_years" not in c:
            raise NotSure("The year has two digits. Set short_years = 2000 (or 1900) if you know the century.")
        return c["short_years"] + int(text)

    def need(d: date | None) -> date:
        if d is None:
            raise NotSure("There is no such day.")
        return d

    if m := re.fullmatch(r"(\d{4})([-/.])(\d{1,2})\2(\d{1,2})", s) or re.fullmatch(r"((?:19|20)\d\d)()(\d\d)(\d\d)", s):
        return need(make_date(int(m[1]), int(m[3]), int(m[4])))
    t = re.sub(r"^(mon|tue|wed|thu|fri|sat|sun)[a-z]*[,.]?\s+", "", s, flags=re.I)
    if m := re.fullmatch(r"(\d{1,2})(?:st|nd|rd|th)?[\s.-]+([a-z]{3,9})\.?,?[\s.-]+'?(\d{4}|\d\d)", t, re.I):
        day, name, y = m[1], m[2], m[3]
    elif m := re.fullmatch(r"([a-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})", t, re.I):
        day, name, y = m[2], m[1], m[3]
    elif m := re.fullmatch(r"(\d{1,2})([-/. ])(\d{1,2})\2(\d{4}|\d\d)", t):
        a, b, y, order = int(m[1]), int(m[3]), year(m[4]), c.get("order")
        day_first, month_first = make_date(y, b, a), make_date(y, a, b)
        if not day_first and not month_first:
            raise NotSure("There is no such day.")
        if order:
            chosen, other = (day_first, month_first) if order == "day-first" else (month_first, day_first)
            if not chosen:
                raise NotSure(f"Does not fit order = \"{order}\": there is no month {b if order == 'day-first' else a}. It could be {other:%-d %B %Y}." if sys.platform != "win32" else f"Does not fit order = \"{order}\".")
            return chosen
        if day_first and month_first and day_first != month_first:
            raise NotSure(f"{words(day_first)} or {words(month_first)}? Set order = \"day-first\" or \"month-first\" if you know it.")
        return day_first or month_first
    else:
        raise NotSure("Not a date that can be read with certainty.")
    if name.lower() not in MONTHS:
        raise NotSure(f"{name} is not an English month name.")
    return need(make_date(year(y), MONTHS[name.lower()], int(day)))


def words(d: date) -> str:
    return f"{d.day} {d.strftime('%B')} {d.year}"


def parse_number(v: Any, c: dict[str, Any]) -> Decimal | int | float:
    if isinstance(v, bool):
        raise NotSure("TRUE or FALSE, not a number.")
    if isinstance(v, (int, float)):
        return v
    s = re.sub(r"^'(?=[-+]?\d)", "", str(v))         # '12.50 is how a spreadsheet marks a number kept as text
    for unit in sorted(c.get("units", []), key=len, reverse=True):
        t = re.sub(rf"^([-+]?)\s*{re.escape(unit)}\s*|\s*{re.escape(unit)}$", lambda m: m[1] or "", s, count=1, flags=re.I)
        if t != s:
            s = t
            break
    s = re.sub("^[−–](?=\\d)", "-", s.strip())
    if not re.fullmatch(r"[-+]?\d[\d., '’]*|[-+]?[.,]\d+", s):
        if re.fullmatch(r"[-+]?\d+([.,]\d+)?e[-+]?\d+", s, re.I):
            raise NotSure("A shortened number. The last digits may be lost.")
        raise NotSure("Not a plain number. If the extra text is a unit, add it to units.")
    sign, digits = ("-" if s[0] == "-" else ""), s.lstrip("+-")
    point = c.get("decimal")
    groups = lambda sep: rf"\d{{1,3}}(?:{sep}\d{{3}})+"
    t = re.sub("[ '’]", " ", digits)
    if " " in t:
        if not re.fullmatch(groups(" ") + r"(?:[.,]\d+)?", t):
            raise NotSure("There is a space inside the number.")
        t = t.replace(" ", "")
        if re.search(r"[.,]", t):                   # after groups with spaces, the sign can only be the decimal one
            t = t.replace(",", ".") if not point or point in t else None
    elif "," in t and "." in t:
        mark = "," if t.rfind(",") > t.rfind(".") else "."
        other = "." if mark == "," else ","
        ok = re.fullmatch(groups(re.escape(other)) + re.escape(mark) + r"\d+", t) and point in (None, mark)
        t = t.replace(other, "").replace(mark, ".") if ok else None
    elif m := re.search(r"[.,]", t):
        mark, many = m[0], t.count(m[0]) > 1
        can_group = re.fullmatch(groups(re.escape(mark)), t) and t[0] != "0"
        if many:
            t = t.replace(mark, "") if can_group and point != mark else None
        elif point:
            t = t.replace(mark, ".") if point == mark else t.replace(mark, "") if can_group else None
        elif can_group:
            raise NotSure(f"{t.replace(mark, '')} or {t.replace(mark, '.')}? Set decimal = \".\" or \",\" if you know it.")
        else:
            t = t.replace(mark, ".")
    if t is None:
        raise NotSure("The dots and commas do not fit together" + (f" with decimal = \"{point}\"." if point else "."))
    if re.match(r"0\d", t):
        raise NotSure("Starts with 0, so it looks like a code. As a number it would lose the 0.")
    if len(t.replace(".", "").strip("0")) > 15:
        raise NotSure("More than 15 digits. Spreadsheets cannot hold such a number exactly.")
    return Decimal(sign + ("0" + t if t[0] == "." else t))


def parse_email(v: Any, c: dict[str, Any]) -> str:
    s = re.sub(r"^mailto:", "", str(v), flags=re.I).lower()
    if not re.fullmatch(r"[\w.!#$%&'*+/=?^`{|}~-]+@([\w-]+\.)+[^\W\d_][\w-]+", s) or ".." in s or s[0] == "." or ".@" in s:
        raise NotSure("Not a valid e-mail address.")
    return s


def parse_phone(v: Any, c: dict[str, Any]) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v)
    if re.search(r"\de[+-]?\d", s, re.I):
        raise NotSure("A spreadsheet shortened the number. The last digits are gone.")
    if not re.fullmatch(r"[+(]?[\d\s().\-/‐-–]+", s):
        raise NotSure("There is text in it, or more than one number.")
    d = re.sub(r"\D", "", s.replace("(0)", "") if s.lstrip("( ").startswith(("+", "00")) else s)
    if s.lstrip("( ").startswith("+"):
        pass
    elif d.startswith("00"):
        d = d[2:]
    elif code := str(c.get("country_code", "")).lstrip("+"):
        trunk, sizes = str(c.get("trunk", "")), c.get("digits")
        if trunk and d.startswith(trunk):
            d = d[len(trunk):]
        elif trunk and sizes is None:
            raise NotSure(f"Does not start with {trunk}, + or 00.")
        if sizes is not None and len(d) not in ([sizes] if isinstance(sizes, int) else sizes):
            raise NotSure(f"Has {len(d)} digits, expected {sizes}.")
        d = code + d
    else:
        raise NotSure("No country code. Set country_code if all such numbers are from one country.")
    if not 8 <= len(d) <= 15 or d[0] == "0":
        raise NotSure(f"{len(d)} digits with the country code. That is not a full phone number." if d[:1] != "0" else "No country begins with 0.")
    return "+" + d


def key_of(v: Any) -> str:
    """Spelling without case, accents' form, spaces and signs: "U.S.A." and "usa" are the same."""
    s = unicodedata.normalize("NFKC", str(v)).casefold()
    return re.sub(r"[\W_]+", "", s) or s.strip()


def parse_choice(v: Any, c: dict[str, Any]) -> str:
    if (k := key_of(v)) in c["_map"]:
        return c["_map"][k]
    raise NotSure("Not in the list of allowed values.")


def title(s: str) -> str:
    return re.sub(r"[^\W\d_]+(?:['’][^\W\d_]+)*", lambda m: m[0][:1].upper() + m[0][1:].lower(), s)


def parse_text(v: Any, c: dict[str, Any]) -> Any:
    if not isinstance(v, str):
        if not any(k in c for k in ("replace", "pattern", "case")):
            return v
        v = show(v)
    for pattern, new in c.get("replace", []):
        v = re.sub(pattern, new, v)
    if "case" in c:
        v = {"upper": str.upper, "lower": str.lower, "title": title}[c["case"]](v)
    if "pattern" in c and not re.fullmatch(c["pattern"], v):
        raise NotSure("Does not fit the pattern.")
    return v


PARSERS = {"text": parse_text, "number": parse_number, "email": parse_email, "phone": parse_phone, "choice": parse_choice}
REASON = {"date": "written as a real date", "number": "written as a plain number", "email": "e-mail format", "phone": "international format",
          "choice": "one spelling", "text": "rule for this column"}
SETTINGS = {"text": {"replace", "case", "pattern"}, "date": {"order", "short_years", "excel_numbers"}, "number": {"decimal", "units"},
            "email": set(), "phone": {"country_code", "trunk", "digits"}, "choice": {"values"}}


def show(v: Any) -> str:
    """A value as text, the way it goes into a CSV file."""
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.isoformat(sep=" ", timespec="seconds") if v.time() != time() else v.date().isoformat()
    if isinstance(v, (date, time)):
        return v.isoformat()
    if isinstance(v, bool):
        return str(v).upper()
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    return format(v, "f") if isinstance(v, Decimal) else str(v)


# ---------------------------------------------------------------- rules file

def load_rules(path: Path | None) -> dict[str, Any]:
    if path is None:
        return check_rules({}, "rules")
    try:
        return check_rules(tomllib.loads(path.read_text(encoding="utf-8-sig")), str(path))
    except FileNotFoundError:
        raise CleanerError(f"Rules not found: {path}") from None
    except (tomllib.TOMLDecodeError, UnicodeDecodeError) as e:
        raise CleanerError(f"{path}: {e}") from e


def check_rules(raw: dict[str, Any], where: str) -> dict[str, Any]:
    def stop(text: str) -> None:
        raise CleanerError(f"{where}: {text}")

    def known(given: Any, allowed: set[str], place: str) -> None:
        if not isinstance(given, dict):
            stop(f"{place} must be a section")
        if extra := set(given) - allowed:
            stop(f"{place}: unknown setting {', '.join(sorted(extra))}. Known: {', '.join(sorted(allowed))}")

    known(raw, {"file", "rows", "columns"}, "top level")
    r = {"file": raw.get("file", {}), "rows": raw.get("rows", {}), "columns": raw.get("columns", {})}
    known(r["file"], {"sheet", "header_row", "encoding", "delimiter"}, "[file]")
    known(r["rows"], {"duplicates", "key"}, "[rows]")
    if not isinstance(r["file"].get("header_row", 1), int) or r["file"].get("header_row", 1) < 1:
        stop("header_row must be 1 or more")
    if len(r["file"].get("delimiter", ",")) != 1:
        stop("delimiter must be one character")
    if r["rows"].get("duplicates", "report") not in ("report", "remove", "ignore"):
        stop('duplicates must be "report", "remove" or "ignore"')
    if isinstance(r["rows"].get("key"), str):
        r["rows"]["key"] = [r["rows"]["key"]]
    if not isinstance(r["columns"], dict):
        stop("[columns] must be a section")
    for name, c in r["columns"].items():
        place = f"[columns.{json.dumps(name, ensure_ascii=False)}]"
        kind = c.get("type", "text") if isinstance(c, dict) else None
        if kind not in SETTINGS:
            stop(f"{place}: type must be one of {', '.join(SETTINGS)}")
        known(c, SETTINGS[kind] | {"type", "required"}, place)
        c["type"] = kind
        for key, allowed in (("order", ("day-first", "month-first")), ("short_years", (1900, 2000)), ("decimal", (".", ",")), ("case", ("upper", "lower", "title")),
                             ("excel_numbers", (True, False)), ("required", (True, False))):
            if key in c and c[key] not in allowed:
                stop(f"{place}: {key} must be {' or '.join(json.dumps(x) for x in allowed)}")
        if not isinstance(c.get("units", []), list):
            stop(f'{place}: units must be a list, for example ["$", "USD"]')
        try:
            c["replace"] = [(re.compile(p), n) for p, n in c["replace"]] if "replace" in c else []
            if "pattern" in c:
                re.compile(c["pattern"])
        except (re.error, ValueError, TypeError) as e:
            stop(f"{place}: {e}")
        if not c["replace"]:
            del c["replace"]
        if kind == "choice":
            values = c.get("values")
            if isinstance(values, list):
                values = {v: [] for v in values}
            if not isinstance(values, dict) or not values:
                stop(f'{place}: give values, for example values = {{ "Paid" = ["payed"], "Open" = [] }}')
            c["_map"] = {}
            for good, others in values.items():
                for v in (good, *others):
                    if c["_map"].setdefault(key_of(v), good) != good:
                        stop(f"{place}: {v!r} belongs to two values")
    return r


# ---------------------------------------------------------------- cleaning

@dataclass
class Result:
    header: list[str]
    rows: list[tuple[int, list[Any]]]
    changes: list[tuple[int, str, str, str, str]] = field(default_factory=list)     # row, column, before, after, why
    unsure: list[tuple[int, str, str, str]] = field(default_factory=list)           # row, column, value, why
    notes: list[str] = field(default_factory=list)
    removed: Counter = field(default_factory=Counter)
    total: int = 0

    def flagged(self) -> set[tuple[int, str]]:
        return {(n, c) for n, c, _, _ in self.unsure}


WHOLE_ROW = "(whole row)"


def clean_cell(v: Any, rule: dict[str, Any], s: Source) -> tuple[Any, str]:
    """Returns the new value and the reasons. Raises NotSure."""
    why = []
    if isinstance(v, str):
        v, why = tidy(v)
        if "�" in v:
            raise NotSure("Letters were lost before this file was made. They cannot be recovered from it.")
        if v.startswith("="):
            raise NotSure("Begins with =, so a spreadsheet may run it as a formula.")
        if re.fullmatch(r"#(REF|N/A|VALUE|NAME|DIV/0|NUM|NULL)[!?]?", v):
            raise NotSure("An error of a formula, not a value.")
    if v in (None, ""):
        if rule.get("required"):
            raise NotSure("Empty.")
        return (v if v is None else ""), "; ".join(why)
    kind = rule["type"]
    new = parse_date(v, rule, s.epoch) if kind == "date" else PARSERS[kind](v, rule)
    if show(new) != show(v) or isinstance(v, str) and not isinstance(new, str) and not s.is_text:
        why.append(REASON[kind])
    return new, "; ".join(why)


def header_names(s: Source, res: Result) -> list[str]:
    names = []
    for i, h in enumerate(s.header):
        before = show(h)
        name = tidy(before)[0].replace("\n", " ") or f"Column {i + 1}"
        base, n = name, 2
        while name.casefold() in (x.casefold() for x in names):
            name, n = f"{base} ({n})", n + 1
        if name != before:
            res.changes.append((s.header_row, name, before, name, "column name"))
        names.append(name)
    return names


def clean(s: Source, rules: dict[str, Any]) -> Result:
    res = Result([], [], notes=list(s.notes), total=len(s.rows))
    names = res.header = header_names(s, res)
    at = {n.casefold(): i for i, n in enumerate(names)}
    missing = [c for c in (*rules["columns"], *rules["rows"].get("key", [])) if tidy(c)[0].casefold() not in at]
    if missing:
        raise CleanerError(f"The rules name a column that is not in the file: {', '.join(missing)}. The file has: {', '.join(names)}")
    by_column: list[dict[str, Any]] = [{"type": "text"} for _ in names]
    for c, rule in rules["columns"].items():
        by_column[at[tidy(c)[0].casefold()]] = rule

    top = [tidy(show(h))[0] for h in s.header]
    for n, cells in s.rows:
        if not any(show(v).strip() for v in cells):
            res.removed["empty row"] += 1
            res.changes.append((n, WHOLE_ROW, "", "removed", "empty row"))
            continue
        if any(top) and [tidy(show(v))[0] for v in cells] == top:
            res.removed["header repeated inside the table"] += 1
            res.changes.append((n, WHOLE_ROW, " | ".join(top), "removed", "header repeated inside the table"))
            continue
        if len(cells) != len(names):
            res.unsure.append((n, WHOLE_ROW, " | ".join(map(show, cells)), f"The row has {len(cells)} cells, the header has {len(names)}. The values may stand in wrong columns, so nothing was edited."))
            while len(cells) > len(names):
                names.append(f"Column {len(names) + 1}")
                by_column.append({"type": "text"})
            res.rows.append((n, cells + [""] * (len(names) - len(cells))))
            continue
        out = []
        for i, v in enumerate(cells):
            try:
                if (n, i) in s.formulas:
                    raise NotSure("A formula without a saved result. Open the file in a spreadsheet, save it and run again.")
                new, why = clean_cell(v, by_column[i], s)
                if why:
                    res.changes.append((n, names[i], show(v), show(new), why))
            except NotSure as e:
                new = v
                res.unsure.append((n, names[i], show(v), str(e)))
            out.append(new)
        res.rows.append((n, out))
    res.rows = [(n, r + [""] * (len(names) - len(r))) for n, r in res.rows]
    duplicates(res, rules["rows"], at, dict(s.rows))
    res.changes.sort(key=lambda x: x[0])
    res.unsure.sort(key=lambda x: x[0])
    if res.total != len(res.rows) + res.removed.total():
        raise AssertionError("a row was lost")       # never written to a file
    return res


def duplicates(res: Result, options: dict[str, Any], at: dict[str, int], original: dict[int, list[Any]]) -> None:
    what = options.get("duplicates", "report")
    first: dict[tuple[str, ...], int] = {}
    keep, gone = [], {}
    for n, r in res.rows:
        same = first.setdefault(tuple(map(show, r)), n)
        if same != n and what == "remove":
            res.removed["copy of another row"] += 1
            gone[n] = f"same as row {same}"
            continue
        if same != n and what == "report":
            res.unsure.append((n, WHOLE_ROW, " | ".join(map(show, r)), f'Same as row {same}. Set duplicates = "remove" to delete such rows.'))
        keep.append((n, r))
    res.rows = keep
    if gone:                                        # one line for the row instead of lines for its cells
        res.changes = [c for c in res.changes if c[0] not in gone] + [(n, WHOLE_ROW, " | ".join(map(show, original[n])), "removed", why) for n, why in gone.items()]
        res.unsure = [u for u in res.unsure if u[0] not in gone]
    if key := [at[tidy(k)[0].casefold()] for k in options.get("key", [])]:
        groups: dict[tuple[str, ...], list[tuple[int, list[Any]]]] = {}
        for n, r in keep:
            if any(show(r[i]).strip() for i in key):
                groups.setdefault(tuple(show(r[i]) for i in key), []).append((n, r))
        for same in groups.values():
            for n, r in same:
                others = [(m, q) for m, q in same if q is not r and list(map(show, q)) != list(map(show, r))]
                if others:
                    m, q = others[0]
                    differ = [res.header[i] for i in range(len(r)) if show(r[i]) != show(q[i])]
                    res.unsure.append((n, res.header[key[0]], show(r[key[0]]), f"The same {', '.join(res.header[i] for i in key)} stands in row {m}, but the rows differ in {', '.join(differ[:5])}."))


# ---------------------------------------------------------------- writing

def visible(s: str) -> str:
    """Control characters as \\x.., because a spreadsheet cannot hold them."""
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", lambda m: f"\\x{ord(m[0]):02x}", s)


def summary(res: Result) -> list[tuple[str, Any]]:
    edited = sum(c[1] != WHOLE_ROW for c in res.changes)
    return [("Rows in the file, without the header", res.total), *((f"Removed: {k}", v) for k, v in sorted(res.removed.items())), ("Rows in the clean table", len(res.rows)),
            ("Cells edited", edited), ("Places to look at (Not sure)", len(res.unsure)), *(("Note", n) for n in res.notes)]


CHANGES, UNSURE = ("Row", "Column", "Before", "After", "Why"), ("Row", "Column", "Value", "Why it was not changed")


def write_csv(res: Result, out: Path) -> list[Path]:
    files = [out, out.with_name(out.stem + ".changes.csv"), out.with_name(out.stem + ".not-sure.csv")]
    for path, head, rows in ((files[0], res.header, (map(show, r) for _, r in res.rows)), (files[1], CHANGES, res.changes), (files[2], UNSURE, res.unsure)):
        with path.open("w", encoding="utf-8-sig", newline="") as f:     # with a BOM, or Excel shows broken letters
            w = csv.writer(f)
            w.writerow(head)
            w.writerows(rows)
    return files


def write_xlsx(res: Result, out: Path) -> list[Path]:
    if len(res.rows) >= XLSX_ROWS or len(res.changes) >= XLSX_ROWS or len(res.unsure) >= XLSX_ROWS:
        raise CleanerError("Too many rows for one sheet of an XLSX file. Write to a .csv file instead.")
    book = openpyxl.Workbook()
    bold, head, yellow = Font(bold=True), PatternFill("solid", fgColor="E7EBEE"), PatternFill("solid", fgColor="FFE699")

    def put(ws: Any, row: int, col: int, v: Any) -> Any:
        if isinstance(v, str):
            v = visible(v)
            if len(v) > XLSX_TEXT:
                raise CleanerError(f"Row {row}: a text of {len(v)} characters does not fit into an XLSX cell. Write to a .csv file instead.")
        elif isinstance(v, Decimal):
            v = int(v) if v == v.to_integral_value() else float(v)
        elif isinstance(v, date) and v.year < 1901:
            v = show(v)                             # spreadsheets have no dates before 1900
        cell = ws.cell(row, col, v)
        if isinstance(v, str):
            cell.data_type = "s"                    # text that begins with = must stay text
        return cell

    def sheet(title: str, names: Any, widths: dict[int, int]) -> Any:
        ws = book.create_sheet(title)
        for i, n in enumerate(names, 1):
            c = put(ws, 1, i, n)
            c.font, c.fill = bold, head
            ws.column_dimensions[c.column_letter].width = widths.get(i, 18)
        ws.freeze_panes = "A2"
        return ws

    book.remove(book.active)
    flagged, whole = res.flagged(), {n for n, c, _, _ in res.unsure if c == WHOLE_ROW}
    places = [max((-v.as_tuple().exponent for _, r in res.rows if isinstance(v := r[i], Decimal)), default=0) for i in range(len(res.header))]
    ws = sheet("Clean", res.header, {i + 1: min(40, max(10, len(h) + 2, *(len(show(r[i]).split("\n")[0]) + 2 for _, r in res.rows[:200]), 0)) for i, h in enumerate(res.header)})
    for y, (n, r) in enumerate(res.rows, 2):
        for x, v in enumerate(r):
            if v in (None, "") and (n, res.header[x]) not in flagged and n not in whole:
                continue
            c = put(ws, y, x + 1, v)
            if isinstance(v, datetime) and v.time() != time():
                c.number_format = "yyyy-mm-dd hh:mm:ss"
            elif isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            elif isinstance(v, Decimal) and places[x]:
                c.number_format = "0." + "0" * places[x]
            if (n, res.header[x]) in flagged or n in whole:
                c.fill = yellow
    if res.rows:
        ws.auto_filter.ref = ws.dimensions
    for name, names, rows, widths in (("Changes", CHANGES, res.changes, {1: 8, 2: 22, 3: 40, 4: 40, 5: 45}), ("Not sure", UNSURE, res.unsure, {1: 8, 2: 22, 3: 40, 4: 80}),
                                      ("Summary", ("What", "Number"), summary(res), {1: 45, 2: 60})):
        ws = sheet(name, names, widths)
        for y, r in enumerate(rows, 2):
            for x, v in enumerate(r, 1):
                put(ws, y, x, v)
    book.save(out)
    return [out]


# ---------------------------------------------------------------- proposing rules

CODE = re.compile(r"(^|\W|_)(id|no|nr|code|zip|postal|postcode|sku|isbn|ean|account|iban)(\W|_|$)", re.I)
PHONE = re.compile(r"phone|mobile|\btel\b|\bfax\b", re.I)
MONEY = re.compile("^([-+]?)\\s*([^\\d\\s.,'+-]{1,4})\\s*(?=[\\d.,])|(?<=\\d)\\s*([^\\d\\s.,'+-]{1,4})$")


def inspect(s: Source) -> str:
    q = lambda v: json.dumps(v, ensure_ascii=False)
    res = Result([], [])
    names = header_names(s, res)
    out = ["# Proposed rules. They are guesses from the values: read every line, correct it, delete what you do not need.", ""]
    out += [f"# {n}" for n in s.notes] + ([""] if s.notes else [])
    out += ["[rows]", 'duplicates = "report"     # or "remove", or "ignore"', '# key = ["..."]            # rows with the same key and different values are listed', ""]
    for i, name in enumerate(names):
        cells = [(n, tidy(r[i])[0] if isinstance(r[i], str) else r[i]) for n, r in s.rows if len(r) == len(s.header) and r[i] not in (None, "")]
        cells = [(n, v) for n, v in cells if v != "" and show(v) != name]
        if not cells:
            continue
        lines = propose(name, cells, s, q)
        if lines:
            out += [f"[columns.{q(name)}]", *lines, ""]
    return "\n".join(out)


def share(cells: list[tuple[int, Any]], test: Any) -> float:
    """Which part of the values passes the test. 2,000 values, taken evenly, are enough to see the type."""
    def ok(v: Any) -> bool:
        try:
            return bool(test(v))
        except NotSure:
            return False
    some = cells[::len(cells) // 2000 + 1]
    return sum(ok(v) for _, v in some) / len(some)


def is_number(v: Any, rule: dict[str, Any]) -> bool:
    """A number when at least one decimal sign fits."""
    for point in (".", ","):
        try:
            parse_number(v, {**rule, "decimal": point})
            return True
        except NotSure:
            pass
    return False


def propose(name: str, cells: list[tuple[int, Any]], s: Source, q: Any) -> list[str]:
    texts = [(n, v) for n, v in cells if isinstance(v, str)]
    if share(cells, lambda v: isinstance(v, str) and parse_email(v, {})) >= 0.6:
        return ['type = "email"']
    if PHONE.search(name):
        return ['type = "phone"', '# country_code = "44"     # for numbers without a country code', '# trunk = "0"            # the digit that such numbers begin with', "# digits = 10            # how many digits follow it"]
    if not texts:
        return []                                       # an XLSX column that already holds real numbers or dates
    if share(cells, lambda v: not isinstance(v, (int, float)) and not re.fullmatch(r"\d{8}", str(v)) and parse_date(v, {"order": "day-first", "short_years": 2000})
             or parse_date(v, {"order": "month-first", "short_years": 2000})) >= 0.6 or share(cells, lambda v: parse_date(v, {"short_years": 2000})) >= 0.6:
        lines, proof = ['type = "date"'], {}
        for n, v in texts:
            if m := re.match(r"(\d{1,2})[-/. ](\d{1,2})[-/. ]\d", v):
                a, b = int(m[1]), int(m[2])
                if a != b and (a <= 12) != (b <= 12):
                    proof.setdefault("day-first" if a > 12 else "month-first", f"row {n}: {v}")
                elif a != b:
                    proof.setdefault("open", f"row {n}: {v}")
        if "open" in proof:
            orders = [k for k in ("day-first", "month-first") if k in proof]
            if len(orders) == 1:
                lines.append(f"# order = {q(orders[0])}    # {proof[orders[0]]} can only be read this way. Take away the # if the whole column is written like that.")
            else:
                lines.append(f"# order = \"day-first\"    # or \"month-first\". {'The column has both: ' + proof['day-first'] + ', ' + proof['month-first'] + '.' if orders else 'Nothing in the column shows which one.'}")
        if any(re.search(r"\D\d\d$", v) and not re.match(r"\d{4}", v) and not CLOCK.search(v) for _, v in texts):
            lines.append("# short_years = 2000      # some years have two digits")
        if any(not isinstance(v, str) or re.fullmatch(r"\d{5}(\.\d+)?", v) for _, v in cells if not isinstance(v, date)):
            lines.append("# excel_numbers = true    # some dates are Excel day numbers")
        return lines
    units = Counter(m[2] or m[3] for _, v in texts if (m := MONEY.search(v)) and not re.search(r"[^\d\s.,'+-]", MONEY.sub("", v, count=1)))
    if len(units) > 6:                                  # not units but ordinary words
        units.clear()
    rule = {"units": list(units)}
    if not CODE.search(name) and share(cells, lambda v: is_number(v, rule)) >= 0.8:
        lines = ['type = "number"']
        if units:
            lines.append(f"units = {q(list(units))}" + ("      # more than one unit: are these really the same thing?" if len(units) > 1 else ""))
        marks = {m[1]: f"row {n}: {v}" for n, v in reversed(texts) if (m := re.search(r"([.,])(\d{1,2}|\d{4,})\D*$", v))}
        if any(re.search(r"[.,]\d{3}\D*$", v) for _, v in texts):
            if len(marks) == 1:
                (mark, where), = marks.items()
                lines.append(f"decimal = {q(mark)}            # {where}")
            else:
                lines.append('# decimal = "."            # or ",". Without it, 1,234 is listed under Not sure')
        return lines
    spellings: dict[str, Counter] = {}
    for _, v in texts:
        spellings.setdefault(key_of(v), Counter())[v] += 1
    if 1 < len(spellings) <= 30 and len(texts) >= 5 * len(spellings) and any(len(c) > 1 for c in spellings.values()):
        lines = ['type = "choice"', f"[columns.{q(name)}.values]     # right spelling = [other spellings]; case, spaces and signs do not matter"]
        return lines + [f"{q(c.most_common(1)[0][0])} = []" for c in sorted(spellings.values(), key=lambda c: -c.total())]
    return []


# ---------------------------------------------------------------- command line

def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="sheet-cleaner", description="Cleans a CSV or XLSX table by written rules and lists every change.")
    p.add_argument("file", type=Path)
    p.add_argument("--rules", type=Path, help="rules file (TOML). Without it only spaces, broken letters, empty rows and repeated headers are cleaned")
    p.add_argument("-o", "--output", type=Path, help="result, .xlsx or .csv (default: <file>.clean.xlsx)")
    p.add_argument("--inspect", action="store_true", help="print proposed rules and stop")
    p.add_argument("--force", action="store_true", help="overwrite the result if it exists")
    p.add_argument("--version", action="version", version=__version__)
    a = p.parse_args(argv)
    try:
        rules = load_rules(a.rules)
        source = read(a.file, rules["file"])
        if a.inspect:
            print(inspect(source))
            return 0
        out = a.output or a.file.with_name(a.file.stem + ".clean.xlsx")
        if out.suffix.lower() not in (".xlsx", ".csv"):
            raise CleanerError("The result must be .xlsx or .csv")
        targets = [out] if out.suffix.lower() == ".xlsx" else [out, out.with_name(out.stem + ".changes.csv"), out.with_name(out.stem + ".not-sure.csv")]
        for t in targets:
            if t.exists() and (t.resolve() == a.file.resolve() or not a.force):
                raise CleanerError(f"{t} is the source file. Choose another name." if t.resolve() == a.file.resolve() else f"{t} exists. Choose another name, or use --force.")
        res = clean(source, rules)
        files = write_xlsx(res, out) if out.suffix.lower() == ".xlsx" else write_csv(res, out)
    except (CleanerError, OSError) as e:
        print(f"sheet-cleaner: {e}", file=sys.stderr)
        return 2
    for what, number in summary(res):
        print(f"{what}: {number}")
    print("Written: " + ", ".join(map(str, files)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
