# sheet-cleaner

Cleans a CSV or XLSX table by rules that you write down, and lists every change it makes.

- **Nothing changes in silence.** Each edited cell and each removed row gets a line with the value before, the value after and the reason.
- **Nothing is guessed.** `03/07/2025` can be 3 July or 7 March. If you have not said which, the cell stays as it was and goes to the list "Not sure".

## Quick start

Needs Python 3.11 or newer.

```
pip install git+https://github.com/copy-first/sheet-cleaner

sheet-cleaner --inspect orders.csv > rules.toml              # propose rules
sheet-cleaner orders.csv --rules rules.toml -o clean.xlsx    # clean
```

Read `rules.toml` between the two steps. The proposal comes from the values in the file and can be wrong.

The result has four sheets: **Clean** (unclear cells are yellow), **Changes**, **Not sure** and **Summary**. With `-o clean.csv` you get three files: `clean.csv`, `clean.changes.csv` and `clean.not-sure.csv`. The source file is never changed.

## Example

This is [examples/orders.csv](examples/orders.csv):

```
Order No,Date,Customer ,Country,Total
1001,2025-01-06,  Ann   Lee,usa,"$1,150.00"
1002,23/01/2025,Zoé Martin,U.S.A.,24.00
1003,03/07/2025,ZoÃ© Martin,Germany,"89,00"
1004,"January 9, 2025",Bob Stone,Deutschland,"1,234"
1004,"January 9, 2025",Bob Stone,Deutschland,"1,234"
,,,,
1005,31/02/2025,Cleo Park,Frence,$14.50
```

With [examples/rules.toml](examples/rules.toml) it becomes:

```
Order No,Date,Customer,Country,Total
1001,2025-01-06,Ann Lee,United States,1150.00
1002,2025-01-23,Zoé Martin,United States,24.00
1003,03/07/2025,Zoé Martin,Germany,89.00
1004,2025-01-09,Bob Stone,Germany,"1,234"
1005,31/02/2025,Cleo Park,Frence,14.50
```

Changes:

```
Row,Column,Before,After,Why
1,Customer,Customer ,Customer,column name
2,Customer,  Ann   Lee,Ann Lee,extra spaces removed
2,Country,usa,United States,one spelling
2,Total,"$1,150.00",1150.00,written as a plain number
3,Date,23/01/2025,2025-01-23,written as a real date
3,Country,U.S.A.,United States,one spelling
4,Customer,ZoÃ© Martin,Zoé Martin,broken characters repaired
4,Total,"89,00",89.00,written as a plain number
5,Date,"January 9, 2025",2025-01-09,written as a real date
5,Country,Deutschland,Germany,one spelling
6,(whole row),"1004 | January 9, 2025 | Bob Stone | Deutschland | 1,234",removed,same as row 5
7,(whole row),,removed,empty row
8,Total,$14.50,14.50,written as a plain number
```

Not sure:

```
Row,Column,Value,Why it was not changed
4,Date,03/07/2025,"3 July 2025 or 7 March 2025? Set order = ""day-first"" or ""month-first"" if you know it."
5,Total,"1,234","1234 or 1.234? Set decimal = ""."" or "","" if you know it."
8,Date,31/02/2025,There is no such day.
8,Country,Frence,Not in the list of allowed values.
```

## Without rules

`sheet-cleaner file.csv` does only what is right for every table:

- removes extra spaces and invisible characters;
- repairs letters that were broken by a wrong encoding (`cafÃ©` becomes `café`);
- removes empty rows and headers repeated inside the table;
- lists rows that are exact copies, without deleting them;
- lists rows with too many or too few cells.

It does not turn text into numbers or dates. `00123` stays `00123`.

## Rules

Settings marked "optional" are needed only when a value can be read in two ways. Without them such values go to "Not sure".

```toml
[file]                          # all optional
sheet = "Orders"                # XLSX: the sheet to clean, otherwise the active one
header_row = 3                  # otherwise the first row that is not empty
encoding = "cp1251"             # CSV, otherwise UTF-8, then Windows-1252
delimiter = ";"                 # CSV, otherwise detected

[rows]
duplicates = "report"           # or "remove", or "ignore"
key = ["Order No"]              # same key but different values: both rows are listed

[columns."Order date"]
type = "date"                   # becomes a real date, 2025-07-03 in CSV
order = "day-first"             # optional, or "month-first"
short_years = 2000              # optional: 25 means 2025
excel_numbers = true            # optional: 45661 is an Excel day number
required = true                 # every type: list empty cells

[columns.Total]
type = "number"
units = ["$", "USD"]            # may be removed; any other text is listed
decimal = "."                   # optional: 1,234 is then 1234

[columns.Email]
type = "email"                  # lower case, checked

[columns.Phone]
type = "phone"                  # becomes +12065550151
country_code = "1"              # optional: for numbers without + or 00
digits = 10                     # optional: how many digits such numbers have
trunk = "0"                     # optional: the digit they begin with, as in 07700 900861

[columns.Country]
type = "choice"                 # right spelling = other spellings
values = { "United States" = ["us", "usa"], "Germany" = ["Deutschland"] }

[columns.SKU]
type = "text"                   # the default
case = "upper"                  # or "lower", "title"
replace = [['^AB[ -]*(\d{4})$', 'AB-\1']]    # regular expressions
pattern = 'AB-\d{4}'            # values that do not fit are listed
```

A spelling mistake in a setting or a column name stops the program. It is not ignored.

## Limits

- A wrong value that looks right is not found. If a spreadsheet program already turned 3 July into 7 March, the file holds a normal date and nothing shows the mistake.
- Only exact copies count as copies. "Ann Lee" and "Anne Lee" are two people.
- Month names are read in English only.
- The result is a new table with values. Formulas become their last saved results, and colours, column formats, charts and other sheets are not copied. The Summary says how many formulas there were and which sheets were left out.
- E-mail addresses are checked by form only. No mail is sent.
- Text that begins with `=` is listed, because a spreadsheet may run it as a formula. In XLSX it is stored as text; a CSV file cannot protect you from that.
- The whole table is kept in memory. A workbook with 540,000 rows took 50 seconds and 2 GB.
- Old `.xls` files are not supported. Save them as `.xlsx` first.

## Tests

```
pip install -e ".[test]"
python -m pytest
```

131 tests, most of them about values that must be left alone.

Before the first release the tool also ran on seven public tables: Titanic passengers, DOAJ articles, Chicago food inspections, New York service requests, airport codes, a Microsoft sample workbook and the UCI Online Retail workbook, 640,000 rows in all. For the five CSV files a separate script checked that the original plus the list of changes gives exactly the clean table. It found no unlisted change. In the DOAJ file all 951 dates such as `01/11/2015` went to "Not sure", because nothing in the file shows the order.

## License

MIT
