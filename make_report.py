"""One click monthly cost report.

Reads every site file in "input", cleans and checks the rows with the SQL in "sql",
and writes a finished Excel report to "output".

    python make_report.py            newest month
    python make_report.py 2026-10    a chosen month

Add the word open to show the report in Excel when it is done (Windows).
"""
import datetime as dt
import os
import sqlite3
import sys
import time
from pathlib import Path

import openpyxl

from report_workbook import write_report

ROOT = Path(__file__).resolve().parent


def read_cells(path, name):
    """Every filled cell of a workbook as (file, sheet, row, col, value)."""
    book = openpyxl.load_workbook(path, data_only=True)  # data_only: results, not formulas
    for sheet in book.worksheets:
        for cells in sheet.iter_rows():
            for cell in cells:
                value = cell.value
                if value is None:
                    continue
                if isinstance(value, dt.datetime):
                    value = value.date().isoformat()
                elif isinstance(value, bool):
                    value = str(value)
                yield name, sheet.title, cell.row, cell.column, value


def input_files(folder):
    """The two set up workbooks, then every site file, named by its month folder."""
    yield folder / "Settings.xlsx", "Settings.xlsx"
    budgets = sorted(folder.glob("Budget*.xlsx"))
    if len(budgets) != 1:
        raise SystemExit(f"Expected one budget file starting with 'Budget' in {folder}, found {len(budgets)}.")
    yield budgets[0], budgets[0].name
    for path in sorted((folder / "Site files").glob("[0-9][0-9][0-9][0-9]-[0-9][0-9]/*.xlsx")):
        if not path.name.startswith("~$"):  # Excel's lock file, present while a book is open
            yield path, f"{path.parent.name}/{path.name}"


def build(folder=ROOT / "input", month=None):
    """Reads the files and runs the four SQL steps. Returns the open database."""
    db = sqlite3.connect(":memory:")
    db.row_factory = sqlite3.Row
    db.execute("CREATE TABLE raw_cells (file, sheet, row, col, value)")
    months = set()
    for path, name in input_files(Path(folder)):
        try:
            db.executemany("INSERT INTO raw_cells VALUES (?,?,?,?,?)", read_cells(path, name))
        except Exception as error:
            raise SystemExit(f"Could not read {name}. Close it in Excel, check it opens, then try again.\n({error})")
        if "/" in name:
            months.add(name[:7])
    if not months:
        raise SystemExit("No site files found. Put them in input/Site files/YYYY-MM/ and try again.")
    if month and month not in months:
        raise SystemExit(f"There is no folder for {month}. Months found: {', '.join(sorted(months))}.")
    db.execute("CREATE TABLE run (report_month)")
    db.execute("INSERT INTO run VALUES (?)", (month or max(months),))
    for step in sorted((ROOT / "sql").glob("*.sql")):
        db.executescript(step.read_text(encoding="utf-8"))
    lost = db.execute("SELECT file FROM site_files WHERE job IS NULL").fetchall()
    if lost:
        raise SystemExit("These files match no site. Check the word in the file name:\n  " + "\n  ".join(r[0] for r in lost))
    return db


def main():
    started = time.perf_counter()
    words = [w for w in sys.argv[1:] if w != "open"]
    db = build(month=words[0] if words else None)
    h = db.execute("SELECT * FROM headline").fetchone()
    out = ROOT / "output" / f"Monthly cost report {h['report_month']}.xlsx"
    out.parent.mkdir(exist_ok=True)
    try:
        write_report(db, out)
    except PermissionError:
        raise SystemExit(f"{out.name} is open in Excel. Close it and try again.")
    seconds = time.perf_counter() - started
    files, rows = db.execute("SELECT (SELECT count(*) FROM site_files), (SELECT count(*) FROM costs)").fetchone()
    print(f"Read {files} site files and {rows:,} cost rows.")
    print(f"{h['report_month']}: cost ${h['actual']/100:,.0f}, budget ${h['budget']/100:,.0f}.")
    print(f"{h['rows_to_check']} rows need a person to look at them.")
    print(f"Report saved: {out}")
    print(f"Finished in {seconds:.1f} seconds.")
    if "open" in sys.argv[1:] and hasattr(os, "startfile"):
        os.startfile(out)


if __name__ == "__main__":
    main()
