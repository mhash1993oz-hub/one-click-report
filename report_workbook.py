"""Writes the finished Excel report.

Totals on the Report sheet are live formulas that add up the "Clean data" sheet, so
anyone can click a figure and trace it back. The answer from SQL is stored with each
formula, so the figures also show in previews and in Protected View.
"""
import datetime as dt

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

INK, WHITE, LINE = "#000000", "#FFFFFF", "#BFBFBF"
BLUE, ORANGE = "#0B5786", "#C2571A"               # headings and bars: under and over budget
PALE_BLUE, PALE_ORANGE = "#8FB9D3", "#EDA679"     # the far ends of the shaded table
FIXED, LEFT_OUT = "#CFE4F1", "#FFD9BF"            # the same two tints as the browser version
MONEY = '$#,##0_)_);-$#,##0_)_);"-"_)_)'          # _) leaves a small gap at the right of the cell
CHANGE = '+$#,##0_)_);-$#,##0_)_);"-"_)_)'
PERCENT = "+0.0%_)_);-0.0%_)_);0.0%_)_)"
CENTS = "#,##0.00;-#,##0.00"


def first_of(month):
    return dt.datetime(int(month[:4]), int(month[5:7]), 1)


def month_name(month, form="%B %Y"):
    return first_of(month).strftime(form)


def write_report(db, path):
    h = db.execute("SELECT * FROM headline").fetchone()
    month = h["report_month"]
    sites = db.execute("SELECT * FROM by_site ORDER BY over DESC").fetchall()
    cats = [r[0] for r in db.execute("SELECT DISTINCT category FROM budget ORDER BY rowid")]
    cell_of = {(r["job"], r["category"]): r for r in db.execute("SELECT * FROM by_site_category")}
    data = db.execute("SELECT * FROM judged ORDER BY id").fetchall()
    plan = db.execute("SELECT * FROM month_costs ORDER BY month, job, rowid").fetchall()

    wb = xlsxwriter.Workbook(str(path))
    wb.set_calc_mode("auto")
    base = {"font_name": "Arial", "font_size": 10, "font_color": INK, "valign": "vcenter"}
    made = {}

    def f(**extra):
        key = tuple(sorted(extra.items()))
        if key not in made:
            made[key] = wb.add_format({**base, **extra})
        return made[key]

    head = dict(bold=True, font_color=WHITE, bg_color=BLUE, text_wrap=True)
    ws = wb.add_worksheet("Report")
    check, files, fixed = wb.add_worksheet("To check"), wb.add_worksheet("File checks"), wb.add_worksheet("What was fixed")
    clean, budget, work = wb.add_worksheet("Clean data"), wb.add_worksheet("Budget"), wb.add_worksheet("Chart data")

    def table(sheet, title, note, heads, rows, widths, formats, tint=None):
        """A titled list with headings in row 4, frozen, with filters. tint maps a word to a cell colour."""
        sheet.hide_gridlines(2)
        sheet.write(0, 0, title, f(bold=True, font_size=14, font_color=BLUE))
        sheet.write(1, 0, note, f())
        for c, (text, width) in enumerate(zip(heads, widths)):
            number = any(isinstance(row[c], (int, float)) for row in rows)
            sheet.write(3, c, text, f(**head, align="right" if number else "left", indent=1))
            sheet.set_column(c, c, width + 2)
        for r, row in enumerate(rows, 4):
            for c, value in enumerate(row):
                fmt = f(**formats.get(c, {}), **({"bg_color": tint[value]} if tint and value in tint else {}), indent=1)
                if value is None:
                    sheet.write_blank(r, c, None, fmt)
                elif isinstance(value, dt.datetime):
                    sheet.write_datetime(r, c, value, fmt)
                elif isinstance(value, str):
                    sheet.write_string(r, c, value, fmt)
                else:
                    sheet.write_number(r, c, value, f(**formats.get(c, {}), align="right", indent=1))
        sheet.freeze_panes(4, 0)
        if rows:
            sheet.autofilter(3, 0, 3 + len(rows), len(heads) - 1)
        sheet.set_landscape(); sheet.set_paper(9); sheet.fit_to_pages(1, 0); sheet.repeat_rows(3)

    mon, day = {"num_format": "mmm yyyy", "align": "left"}, {"num_format": "d mmm yyyy", "align": "left"}
    dollars = lambda c: None if c is None else c / 100

    table(clean, "Clean data", "Every cost row that was read, and what happened to it. The Report sheet adds up the Included rows.",
          ["Month", "Site", "Date", "Supplier", "Category", "Invoice", "Description", "Amount ex GST", "Status", "Why", "From file", "Sheet", "Row"],
          [(first_of(r["month"]), r["site"], dt.datetime.fromisoformat(r["date"]) if r["date"] else None, r["supplier"], r["category"],
            r["invoice"], r["description"], dollars(r["cents"]), {"held": "Left out"}.get(r["status"], r["status"].capitalize()),
            r["problem"] or ("Same line typed in twice" if r["status"] == "duplicate" else None), r["file"], r["sheet"], r["row"]) for r in data],
          [11, 21, 13, 26, 16, 13, 32, 15, 11, 25, 44, 12, 7], {0: mon, 2: day, 7: {"num_format": CENTS}})
    last = 4 + len(data)
    D = {k: f"'Clean data'!${c}$5:${c}${last}" for k, c in dict(month="A", site="B", cat="E", amount="H", status="I").items()}

    table(budget, "Budget", "Read from the budget workbook, one row per month, site and category.",
          ["Month", "Site", "Category", "Budget ex GST"],
          [(first_of(r["month"]), r["site"], r["category"], r["budget"] / 100) for r in plan], [12, 24, 18, 16], {0: mon, 3: {"num_format": MONEY}})
    blast = 4 + len(plan)
    B = {k: f"Budget!${c}$5:${c}${blast}" for k, c in dict(month="A", site="B", cat="C", amount="D").items()}

    todo = db.execute("SELECT * FROM to_check ORDER BY month DESC, in_total DESC, site, row").fetchall()
    table(check, "Questions for a person", "Rows marked Left out are not in the totals yet. Correct them in the site file, then make the report again.",
          ["Month", "Site", "Question", "What is known", "In the total?", "Supplier", "Invoice", "Amount ex GST", "File", "Sheet", "Row"],
          [(first_of(r["month"]), r["site"], r["question"], r["detail"], r["in_total"], r["supplier"], r["invoice"], dollars(r["cents"]),
            r["file"], r["sheet"], r["row"]) for r in todo],
          [11, 21, 29, 41, 13, 26, 13, 15, 44, 12, 7], {0: mon, 7: {"num_format": CENTS}}, {"Left out": LEFT_OUT, "Counted": FIXED})
    table(files, "File checks", "Rows read always equal included plus duplicate plus left out. The gap compares each site's own total with the rows in its file.",
          ["Month", "Site", "File", "Rows read", "Included", "Duplicates", "Left out", "Total the site wrote", "Total of its rows", "Gap", "Result"],
          [(first_of(r["month"]), r["site"], r["file"], r["rows_read"], r["rows_included"], r["rows_duplicate"], r["rows_held"],
            dollars(r["stated_cents"]), dollars(r["typed_cents"]), dollars(r["gap_cents"]), r["result"])
           for r in db.execute("SELECT * FROM file_checks ORDER BY month DESC, job")],
          [11, 21, 46, 11, 11, 12, 10, 18, 18, 13, 21], {0: mon, 7: {"num_format": CENTS}, 8: {"num_format": CENTS}, 9: {"num_format": '#,##0.00;-#,##0.00;"-"'}},
          {"Site total is wrong": LEFT_OUT, "File missing": LEFT_OUT, "No cost rows found": LEFT_OUT, "Site gave no total": LEFT_OUT})
    counts = {(r["scope"], r["place"]): r for r in db.execute("SELECT * FROM fixes")}
    table(fixed, "What was fixed", "Counted by the tool while it ran.", ["Fix", month_name(month), "All months read"],
          [(counts["all", p]["fix"], counts["month", p]["n"] if ("month", p) in counts else 0, counts["all", p]["n"]) for p in range(1, 8)],
          [62, 18, 18], {1: {"num_format": "#,##0"}, 2: {"num_format": "#,##0"}})

    fixed.write(13, 0, f"From the sites' own totals to the checked cost, {month_name(month)}", f(**head, indent=1))
    fixed.write(13, 1, "Amount", f(**head, align="right", indent=1))
    for r, step in enumerate(db.execute("SELECT * FROM bridge ORDER BY place"), 14):
        ends = step["place"] in (1, 6)
        fixed.write(r, 0, step["step"], f(bold=ends, indent=1))
        if step["place"] == 6:
            fixed.write_formula(r, 1, f"=SUM(B15:B{r})", f(bold=True, top=1, num_format=MONEY), step["cents"] / 100)
        else:
            fixed.write_number(r, 1, step["cents"] / 100, f(bold=ends, num_format=MONEY if ends else CHANGE))

    # ---- Report sheet: one A4 landscape page ----
    start = first_of(plan[0]["month"])
    last_col = 7
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 27); ws.set_column(1, last_col, 17)
    ws.set_row(0, 36); ws.set_row(1, 26); ws.set_row(2, 18); ws.set_row(3, 9)
    ws.merge_range(0, 0, 0, last_col, f"Monthly cost report, {month_name(month)}", f(bold=True, font_size=18, font_color=WHITE, bg_color=BLUE, indent=1))
    ws.merge_range(1, 0, 1, last_col, f"{h['finding']} {h['main_reason']}", f(bold=True, font_size=13, align="left", indent=1, valign="bottom"))
    ws.merge_range(2, 0, 2, last_col, h["waiting"], f(indent=1))
    ws.write_datetime(0, 9, first_of(month), f(num_format="mmm yyyy", font_color=WHITE))  # the two months the formulas use
    ws.write_datetime(1, 9, start, f(num_format="mmm yyyy", font_color=WHITE))
    M, S = "$J$1", "$J$2"
    row_line = dict(bottom=1, bottom_color=LINE)

    def put(r, c, formula, value, **fmt):
        ws.write_formula(r, c, formula, f(align="right", **fmt), value)

    top = 5
    ws.write(top - 1, 0, None, f(**head))
    ws.merge_range(top - 1, 1, top - 1, 4, month_name(month), f(**head, align="center", bottom=1, bottom_color=WHITE))
    ws.merge_range(top - 1, 5, top - 1, last_col, f"Since {start:%B}", f(**head, align="center", bottom=1, bottom_color=WHITE, left=1, left_color=WHITE))
    for c, text in enumerate(["Site", "Budget", "Actual", "Difference", "Difference %", "Budget", "Actual", "Difference"]):
        ws.write(top, c, text, f(**head, indent=1, align="right" if c else "left"))
    for r, s in enumerate(sites, top + 1):
        n = r + 1
        ws.write(r, 0, s["site"], f(**row_line, indent=1))
        put(r, 1, f"=SUMIFS({B['amount']},{B['month']},{M},{B['site']},$A{n})", s["budget"] / 100, num_format=MONEY, **row_line)
        put(r, 2, f'=SUMIFS({D["amount"]},{D["month"]},{M},{D["site"]},$A{n},{D["status"]},"Included")', s["actual"] / 100, num_format=MONEY, **row_line)
        put(r, 3, f"=C{n}-B{n}", s["over"] / 100, num_format=CHANGE, **row_line)
        put(r, 4, f"=IF(B{n}=0,0,ROUND(D{n}/B{n},3))", round(s["over"] / s["budget"], 3) if s["budget"] else 0, num_format=PERCENT, **row_line)
        put(r, 5, f'=SUMIFS({B["amount"]},{B["month"]},">="&{S},{B["month"]},"<="&{M},{B["site"]},$A{n})', s["budget_ytd"] / 100, num_format=MONEY, **row_line)
        put(r, 6, f'=SUMIFS({D["amount"]},{D["month"]},">="&{S},{D["month"]},"<="&{M},{D["site"]},$A{n},{D["status"]},"Included")', s["actual_ytd"] / 100, num_format=MONEY, **row_line)
        put(r, 7, f"=G{n}-F{n}", s["over_ytd"] / 100, num_format=CHANGE, **row_line)
    first, end = top + 2, top + 1 + len(sites)
    r = end
    strong = dict(bold=True, top=1, top_color=INK)
    ws.write(r, 0, "All sites", f(**strong, indent=1))
    for c, key in [(1, "budget"), (2, "actual"), (3, "over"), (5, "budget_ytd"), (6, "actual_ytd"), (7, "over_ytd")]:
        col = xl_col_to_name(c)
        put(r, c, f"=SUM({col}{first}:{col}{end})", h[key] / 100, num_format=CHANGE if c in (3, 7) else MONEY, **strong)
    put(r, 4, f"=IF(B{r+1}=0,0,ROUND(D{r+1}/B{r+1},3))", round(h["over"] / h["budget"], 3), num_format=PERCENT, **strong)

    # The shaded table, with its colour key in the line above
    r = end + 2
    ws.set_row(r, 20)
    ws.write(r, 0, "Difference from budget by category", f(bold=True, font_size=12, font_color=BLUE, indent=1))
    ws.merge_range(r, 2, r, 3, "Darker means further from budget", f(align="right", indent=1))
    ws.write(r, 4, "Under budget", f(bg_color=PALE_BLUE, align="center")); ws.write(r, 5, "Over budget", f(bg_color=PALE_ORANGE, align="center"))
    r += 1
    ws.write(r, 0, "Site", f(**head, indent=1))
    for c, cat in enumerate(cats, 1):
        ws.write(r, c, cat, f(**head, align="right", indent=1))
    grid = r + 1
    for i, s in enumerate(sites):
        ws.write(grid + i, 0, s["site"], f(**row_line, indent=1))
        for c, cat in enumerate(cats, 1):
            where = f"$A{grid+i+1}", f"{xl_col_to_name(c)}${r+1}"
            put(grid + i, c, f'=SUMIFS({D["amount"]},{D["month"]},{M},{D["site"]},{where[0]},{D["cat"]},{where[1]},{D["status"]},"Included")'
                f'-SUMIFS({B["amount"]},{B["month"]},{M},{B["site"]},{where[0]},{B["cat"]},{where[1]})',
                cell_of[s["job"], cat]["over"] / 100, num_format=CHANGE, **row_line)
    big = max(abs(x["over"]) for x in cell_of.values()) / 100
    ws.conditional_format(grid, 1, grid + len(sites) - 1, len(cats), {
        "type": "3_color_scale", "min_type": "num", "mid_type": "num", "max_type": "num", "min_value": -big, "mid_value": 0, "max_value": big,
        "min_color": PALE_BLUE, "mid_color": WHITE, "max_color": PALE_ORANGE})

    # What was checked, beside the shaded table
    bad = db.execute("SELECT count(*) FROM file_checks WHERE month = ? AND result <> 'Agrees'", (month,)).fetchone()[0]
    fixes = sum(c["n"] for (scope, _), c in counts.items() if scope == "month")
    ws.write(r, last_col - 1, "Checks", f(**head, indent=2)); ws.write(r, last_col, None, f(**head))
    for i, (text, n) in enumerate([("Rows read", h["rows_read"]), ("Fixes made", fixes), ("Questions", h["rows_to_check"]), ("Files to look at", bad)]):
        ws.write(grid + i, last_col - 1, text, f(**row_line, indent=2)); ws.write(grid + i, last_col, n, f(align="right", num_format="#,##0_)_)", bold=True, **row_line))

    # ---- charts, fed by the Chart data sheet ----
    # Each chart's title says what it shows. The words come from sql/4_build_report.sql.
    work.write(0, 0, "Figures behind the two charts", f(bold=True, font_size=14, font_color=BLUE))
    for c, text in enumerate(["Site", "Over budget", "Under budget"]):
        work.write(2, c, text, f(**head))
    for i, s in enumerate(sites):
        ref = f"Report!$D${first + i}"
        work.write_formula(3 + i, 0, f"=Report!$A${first+i}", f(), s["site"])
        work.write_formula(3 + i, 1, f"=MAX({ref},0)", f(num_format=MONEY), max(s["over"], 0) / 100)
        work.write_formula(3 + i, 2, f"=MIN({ref},0)", f(num_format=MONEY), min(s["over"], 0) / 100)
    worst = [p for p in plan if p["site"] == h["worst_site"]]
    months = sorted({p["month"] for p in worst})
    t = 5 + len(sites)
    for c, text in enumerate([h["worst_site"], "Budget", "Actual"]):
        work.write(t, c, text, f(**head))
    for i, m in enumerate(months, 1):
        work.write_string(t + i, 0, month_name(m, "%b"), f())
        for c, key, src, extra in [(1, "budget", B, ""), (2, "actual", D, f',{D["status"]},"Included"')]:
            y, mm = m.split("-")
            work.write_formula(t + i, c, f'=SUMIFS({src["amount"]},{src["month"]},DATE({y},{int(mm)},1),{src["site"]},$A${t+1}{extra})',
                               f(num_format=MONEY), sum(p[key] for p in worst if p["month"] == m) / 100)
    work.set_column(0, 2, 22)

    font = {"name": "Arial", "size": 10, "color": INK}
    title = lambda text: {"name": text, "overlay": False, "name_font": {"name": "Arial", "size": 12, "bold": True, "color": INK}}
    bars = wb.add_chart({"type": "bar"})
    for c, colour, only in [(1, ORANGE, "+$#,##0;;"), (2, BLUE, ";-$#,##0;")]:
        bars.add_series({"name": ["Chart data", 2, c], "categories": ["Chart data", 3, 0, 2 + len(sites), 0],
                         "values": ["Chart data", 3, c, 2 + len(sites), c], "fill": {"color": colour}, "gap": 50, "overlap": 100,
                         "data_labels": {"value": True, "position": "outside_end", "num_format": only, "font": font}})
    bars.set_title(title(h["sites_title"]))
    bars.set_y_axis({"reverse": True, "label_position": "low", "num_font": font, "line": {"color": INK, "width": 1.25}, "major_tick_mark": "none"})
    reach = max(abs(s["over"]) for s in sites) / 100 * 1.45  # room for the labels at both ends
    bars.set_x_axis({"visible": False, "major_gridlines": {"visible": False}, "min": -reach, "max": reach})
    bars.set_legend({"position": "bottom", "font": font})
    trend = wb.add_chart({"type": "line"})
    for c, colour, dash in [(1, INK, "dash"), (2, BLUE, "solid")]:
        trend.add_series({"name": ["Chart data", t, c], "categories": ["Chart data", t + 1, 0, t + len(months), 0],
                          "values": ["Chart data", t + 1, c, t + len(months), c], "line": {"color": colour, "width": 1.5 if c == 1 else 3, "dash_type": dash},
                          "data_labels": {"series_name": True, "value": False, "position": "right", "font": font,  # named at the end of the line
                                          "custom": [{"delete": True}] * (len(months) - 1)}})
    trend.set_legend({"none": True})
    trend.set_plotarea({"layout": {"x": 0.13, "y": 0.16, "width": 0.72, "height": 0.70}})
    trend.set_title(title(h["trend_title"]))
    trend.set_x_axis({"num_font": font, "major_tick_mark": "none", "line": {"color": INK, "width": 1.25}})
    low = min(min(p) for p in [(sum(q[k] for q in worst if q["month"] == m) / 100 for k in ("budget", "actual")) for m in months])
    trend.set_y_axis({"num_format": '$#,##0,"K"', "num_font": font, "major_tick_mark": "none", "major_unit": 40000, "min": int(low * 0.9 / 50000) * 50000, "major_gridlines": {"visible": False}, "line": {"color": INK, "width": 1.25}})
    at = grid + len(sites) + 1
    for chart, col, width in [(bars, 0, 552), (trend, 4, 490)]:
        chart.set_chartarea({"border": {"none": True}, "fill": {"color": WHITE}})
        chart.set_size({"width": width, "height": 270})
        ws.insert_chart(at, col, chart, {"x_offset": 2 if col == 0 else 0, "y_offset": 4})
    ws.write(at + 14, 0, "Actual adds up the rows marked Included on the Clean data sheet. All amounts exclude GST (Goods and Services Tax).", f(indent=1))
    ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1, 1); ws.set_margins(0.4, 0.4, 0.4, 0.4); ws.center_horizontally()
    ws.print_area(0, 0, at + 14, last_col)
    ws.activate()
    wb.close()
