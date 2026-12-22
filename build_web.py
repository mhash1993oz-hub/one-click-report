"""Copies the input files, the SQL and one finished result into "web" for the browser demo.

The page is static: put the web folder on any web server. It opens with the finished
report (SNAPSHOT, made here by the desktop version). When a visitor presses the button
it reads the real Excel files and runs the same four SQL files in the browser.
"""
import json
import shutil

from make_report import ROOT, build, input_files

WEB = ROOT / "web"
QUERIES = {  # what the page shows, asked in the same words by both versions
    "head": "SELECT * FROM headline",
    "sites": "SELECT * FROM by_site ORDER BY over DESC",
    "cats": "SELECT * FROM by_site_category",
    "trend": "SELECT month, sum(budget) AS budget, sum(actual) AS actual FROM month_costs "
             "WHERE job = (SELECT worst_job FROM headline) GROUP BY month",
    "todo": "SELECT c.* FROM to_check c, run WHERE month = report_month ORDER BY in_total DESC, site, row",
    "fixes": "SELECT * FROM fixes WHERE scope = 'month' ORDER BY place",
    "bridge": "SELECT * FROM bridge ORDER BY place",
    "checks": "SELECT f.* FROM file_checks f JOIN run ON month = report_month ORDER BY job",
    "count": "SELECT count(*) AS n FROM costs",
}
# Two real rows from each November file, for the "what the sites send" cards.
SAMPLE_ROWS = {"jarrah": (30, 33), "karri": (24, 28), "marri": (4, 5), "tuart": (12, 40), "wandoo": (7, 29), "banksia": (8, 39)}
STORY = ("tuart", 40)  # the row followed step by step


def main():
    data = WEB / "data"
    shutil.rmtree(data, ignore_errors=True)
    data.mkdir(parents=True)
    files = []
    for i, (path, name) in enumerate(input_files(ROOT / "input")):
        shutil.copyfile(path, data / f"{i:02d}.xlsx")
        files.append({"name": name, "path": f"data/{i:02d}.xlsx"})
    steps = [{"name": p.name, "sql": p.read_text(encoding="utf-8")} for p in sorted((ROOT / "sql").glob("*.sql"))]

    db = build()
    rows = lambda sql, *args: [dict(r) for r in db.execute(sql, args)]
    snapshot = {name: rows(sql) for name, sql in QUERIES.items()}
    month = snapshot["head"][0]["report_month"]
    one = "SELECT * FROM judged WHERE month = ? AND lower(file) LIKE ? AND row = ? ORDER BY sheet LIMIT 1"
    snapshot["samples"] = {word: [rows(one, month, f"%{word}%", n)[0] for n in picks] for word, picks in SAMPLE_ROWS.items()}
    story = rows(one, month, f"%{STORY[0]}%", STORY[1])[0]
    story["peers"] = rows("SELECT count(*) AS n FROM judged WHERE status = 'included' AND month = ? AND job = ? AND category = ?",
                          month, story["job"], story["category"])[0]["n"]
    snapshot["story"] = story

    report = sorted((ROOT / "output").glob("*.xlsx"))[-1]
    shutil.copyfile(report, WEB / "sample-report.xlsx")
    (WEB / "steps.js").write_text(
        "// Written by build_web.py. Do not edit by hand.\n"
        f"const FILES = {json.dumps(files, indent=1)};\nconst STEPS = {json.dumps(steps, indent=1)};\n"
        f"const QUERIES = {json.dumps(QUERIES, indent=1)};\nconst SNAPSHOT = {json.dumps(snapshot)};\n", encoding="utf-8")
    print(f"{len(files)} files, {len(steps)} SQL steps, one finished result and {report.name} copied to web")


if __name__ == "__main__":
    main()
