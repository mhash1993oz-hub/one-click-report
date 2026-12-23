# One click monthly cost report

Six work sites each send a cost spreadsheet every month, and each one is set out differently. This tool reads them all, fixes what is certain, asks a person about the rest, and saves a finished Excel report. One double click, about one second.

**This is a demonstration. The company, suppliers, invoices and figures are all made up.**

**[Try the live demonstration](https://koalabots.com.au/one-click-report/)**. It reads the same Excel files and runs the same SQL in your browser. Change any cell, or press a button that makes a common mistake, and see what the tool does with it.

![Six messy site files on the left, the finished report for November 2026 on the right](docs/after.png)

![One of the six site files, with the cells the tool fixed shaded](docs/before.png)

## What it does

| Problem in the site files (November 2026) | Times fixed |
|---|---:|
| Dates typed as text or shown as Excel day numbers | 247 |
| Cost categories typed another way (Subbies, Subcon, Sub contractors) | 111 |
| Supplier names spelled another way | 101 |
| Amounts typed as text, such as "$1,234.50" | 51 |
| Amounts with GST (Goods and Services Tax) left in | 51 |
| Total, subtotal, note and repeated heading rows skipped | 18 |
| Lines typed in twice | 13 |

Adding up the totals written on the six files gives $1,943,798, which looks $161,698 over budget. The checked cost is $1,788,810, which is $6,710 over budget. Seven more rows are left out until a person answers a question about them.

![The steps between the sites' own totals and the checked cost](docs/difference.png)

## Run it

You need Windows and [Python](https://www.python.org/downloads/) 3.11 or newer.

1. Put each month's site files in `input/Site files/YYYY-MM`.
2. Double click `Make report.bat`.
3. The report opens from the `output` folder.

On any system you can also run:

```
pip install -r requirements.txt
python make_report.py
python make_report.py 2026-10
```

## How it works

1. `make_report.py` copies every filled cell from every workbook into one SQLite table. SQLite is a small database that comes with Python.
2. `sql/1_read_settings.sql` loads the lists of sites, headings, categories and suppliers, and turns the wide budget into rows.
3. `sql/2_clean_rows.sql` finds the headings in each sheet and gives every row the same columns, real dates and whole cents.
4. `sql/3_check_rows.sql` marks each row as included, duplicate or left out, and compares each file with the total the site wrote.
5. `sql/4_build_report.sql` works out actual against budget, and writes the main finding and the chart titles in words.
6. `report_workbook.py` writes the Excel report. Its totals are live formulas over the Clean data sheet, so any figure can be traced.

Names, headings and rules are kept in `input/Settings.xlsx`, so a new supplier spelling is a new row in a spreadsheet and not a change to the code.

## What it will not guess

A row with no category, no amount, an unreadable date or a date in another month is left out of the total and listed for a person. A bill charged to two sites, one more than five times its usual size, or one from a supplier that is not on the list stays in the total and is listed too.

## Tests

```
python -m unittest discover tests
```

`tests/make_sample_files.py` writes the messy files and records the right answer for every row in `tests/answer_key.json`. The tests compare all 1,504 rows and every total with that key, to the cent. They also check a missing file, an unknown file, a renamed heading, the four mistakes offered on the web page, and that the sentences agree with the figures.

## Browser demo

`python build_web.py` copies the Excel files and the SQL into `web`. The page reads the same files and runs the same four SQL files in the browser. To see it on your computer:

```
python -m http.server --directory web
```

`wrangler.jsonc` holds the hosting settings for [Cloudflare Workers](https://developers.cloudflare.com/workers/static-assets/), and `web/_headers` holds the security rules. `npx wrangler dev` runs the page the way the live server does, and `npx wrangler deploy` puts it live.

## Limits

Text dates are read day first. The files must be `.xlsx`. A site file is recognised by a word in its name, set in `Settings.xlsx`.

## Credits

[openpyxl](https://openpyxl.readthedocs.io) and [XlsxWriter](https://xlsxwriter.readthedocs.io) on the desktop. [SheetJS Community Edition](https://sheetjs.com) (Apache 2.0) and [sql.js](https://sql.js.org) (MIT) in the browser. IBM Plex Sans (SIL Open Font License). Licence texts are in `web/licences`.
