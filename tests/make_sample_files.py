"""Writes the made up, deliberately messy input files used by the demo.

Every company, person and figure is invented. The same seed always gives the
same files. The correct answer for every row is saved to tests/answer_key.json,
so the tests can prove the report is right to the cent.
"""
import datetime as dt
import json
import random
import shutil
from pathlib import Path

import xlsxwriter

ROOT = Path(__file__).resolve().parent.parent
INPUT = ROOT / "input"
SITE_FILES = INPUT / "Site files"
rng = random.Random(2611)

MONTHS = [(2026, m) for m in (7, 8, 9, 10, 11)]
SHORT = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
LONG = ["January", "February", "March", "April", "May", "June", "July", "August",
        "September", "October", "November", "December"]
CATS = ["Labour", "Plant hire", "Fuel", "Materials", "Subcontractors"]

SITES = {  # job number: (name, word in file name, monthly budget in $ thousands by category)
    "J101": ("Jarrah Bridge", "jarrah", [96, 42, 9, 118, 74]),
    "J102": ("Karri Haul Road", "karri", [88, 135, 62, 54, 30]),
    "J103": ("Marri Rail Siding", "marri", [72, 48, 14, 96, 58]),
    "J104": ("Tuart Drainage", "tuart", [54, 38, 11, 72, 22]),
    "J105": ("Wandoo Earthworks", "wandoo", [82, 124, 58, 26, 34]),
    "J106": ("Banksia Subdivision", "banksia", [63, 44, 12, 84, 66]),
}
# Actual cost as a share of budget, July to November, where the story differs from "about on budget".
STORY = {
    ("J102", "Plant hire"): [1.00, 1.04, 1.11, 1.20, 1.32],
    ("J102", "Fuel"): [0.99, 1.03, 1.08, 1.15, 1.23],
    ("J104", "Materials"): [0.97, 0.96, 1.01, 1.05, 1.19],
    ("J105", "Plant hire"): [1.06, 1.03, 0.99, 0.95, 0.91],
}
SUPPLIERS = {
    "Labour": {"Bandicoot Labour Hire": "BLH", "Kookaburra Crew Services": "KCS"},
    "Plant hire": {"Numbat Plant Hire": "NPH", "Wombat Earthmoving Hire": "WEH", "Echidna Crane Hire": "ECH"},
    "Fuel": {"Quokka Fuels": "QF", "Emu Bulk Diesel": "EBD"},
    "Materials": {"Bilby Concrete": "BC", "Galah Quarry Supplies": "GQS",
                  "Honeyeater Steel": "HS", "Goanna Pipe and Culvert": "GPC"},
    "Subcontractors": {"Dugite Drilling": "DD", "Potoroo Traffic Control": "PTC",
                       "Wattlebird Surveying": "WS", "Magpie Electrical": "ME"},
}
VARIANTS = {
    "Bandicoot Labour Hire": ["BANDICOOT LABOUR HIRE", "Bandicoot Labor Hire", "Bandicoot"],
    "Kookaburra Crew Services": ["Kookaburra Crew", "Kookaburra Crew Services Pty Ltd"],
    "Numbat Plant Hire": ["NUMBAT PLANT HIRE", "Numbat Plant", "Numbat Plant Hire P/L", "Numbat"],
    "Wombat Earthmoving Hire": ["Wombat Earthmoving", "WOMBAT EARTHMOVING HIRE", "Wombat E/moving"],
    "Echidna Crane Hire": ["Echidna Cranes", "Echidna Crane Hire Pty Ltd"],
    "Quokka Fuels": ["Quokka Fuel", "QUOKKA FUELS", "Quokka"],
    "Emu Bulk Diesel": ["Emu Diesel", "EMU BULK DIESEL"],
    "Bilby Concrete": ["Bilby Conc.", "BILBY CONCRETE", "Bilby Concrete Pty Ltd"],
    "Galah Quarry Supplies": ["Galah Quarry", "GALAH QUARRY SUPPLIES"],
    "Honeyeater Steel": ["Honeyeater Steel P/L", "Honey eater Steel"],
    "Goanna Pipe and Culvert": ["Goanna Pipe", "Goanna Pipe & Culvert"],
    "Dugite Drilling": ["DUGITE DRILLING", "Dugite Drilling Pty Ltd"],
    "Potoroo Traffic Control": ["Potoroo Traffic", "POTOROO TRAFFIC CONTROL"],
    "Wattlebird Surveying": ["Wattlebird Survey", "Wattle Bird Surveying"],
    "Magpie Electrical": ["Magpie Elec", "MAGPIE ELECTRICAL"],
}
CAT_VARIANTS = {
    "Labour": ["Labor", "LABOUR", "Wages", "labour "],
    "Plant hire": ["Plant Hire", "Plant", "P/Hire", "Plant & Equipment"],
    "Fuel": ["FUEL", "Diesel", "Fuel & Oil"],
    "Materials": ["Material", "Mat'ls", "MATERIALS"],
    "Subcontractors": ["Subbies", "Sub contractors", "Subcontractor", "Subcon"],
}
WORK = {
    "Bandicoot Labour Hire": ["Operators week {w}", "Leading hand week {w}", "Labourers week {w}"],
    "Kookaburra Crew Services": ["Crew week {w}", "Night shift crew week {w}", "Pipe layers week {w}"],
    "Numbat Plant Hire": ["20t excavator", "Smooth drum roller", "Water cart", "Grader 14 ft"],
    "Wombat Earthmoving Hire": ["30t dump truck", "Dozer D7 class", "Wheel loader", "Articulated truck"],
    "Echidna Crane Hire": ["55t crane day hire", "Pick and carry crane", "Crane and dogger"],
    "Quokka Fuels": ["Diesel bulk drop", "Diesel site tank refill"],
    "Emu Bulk Diesel": ["Diesel delivery", "Diesel and additive"],
    "Bilby Concrete": ["40 MPa concrete", "Kerb mix", "Blinding concrete"],
    "Galah Quarry Supplies": ["20mm road base", "Crushed rock", "Bedding sand"],
    "Honeyeater Steel": ["Reo bar", "Mesh sheets", "Structural steel"],
    "Goanna Pipe and Culvert": ["RCP 450mm pipe", "Box culverts", "Pit lids"],
    "Dugite Drilling": ["Piling rig", "Bored piers", "Geotech holes"],
    "Potoroo Traffic Control": ["Traffic crew days", "Traffic management plan", "Night works traffic"],
    "Wattlebird Surveying": ["Total station hire and surveyor", "Set out survey", "As built survey"],
    "Magpie Electrical": ["Temporary power", "Lighting tower wiring", "Conduit install"],
}
ROWS = {"Labour": (10, 13), "Plant hire": (9, 13), "Fuel": (6, 9), "Materials": (9, 13), "Subcontractors": (5, 8)}
invoice_no = {}
answers = []


def next_invoice(supplier):
    prefix = next(p[supplier] for p in SUPPLIERS.values() if supplier in p)
    invoice_no[prefix] = invoice_no.get(prefix, 10000 + 700 * len(invoice_no)) + rng.randint(1, 4)
    return f"{prefix}-{invoice_no[prefix]}"


def rows_for(job, mi, budget):
    """Clean cost rows for one site and month. Amounts are whole cents, ex GST, in 10c steps."""
    year, month = MONTHS[mi]
    days = (dt.date(year + month // 12, month % 12 + 1, 1) - dt.date(year, month, 1)).days
    rows = []
    for cat in CATS:
        share = STORY.get((job, cat), [rng.uniform(0.94, 1.02) for _ in MONTHS])[mi]
        target = budget[cat] * 100 * share
        n = rng.randint(*ROWS[cat])
        weights = [rng.uniform(0.6, 1.5) for _ in range(n)]
        names = list(SUPPLIERS[cat])
        names = names[:2] if job in ("J102", "J104") and cat == "Materials" else names
        last = {}
        for i, w in enumerate(weights):
            supplier = rng.choice(names)
            day = min(days, 1 + int((i + rng.random()) * days / n))
            # About one row in eight is a second line on the supplier's previous invoice.
            invoice = last[supplier] if supplier in last and rng.random() < 0.12 else next_invoice(supplier)
            last[supplier] = invoice
            cents = round(target * w / sum(weights) / 10) * 10
            text = rng.choice(WORK[supplier]).format(w=(day - 1) // 7 + 1)
            rows.append(dict(date=dt.date(year, month, day), supplier=supplier, category=cat,
                             invoice=invoice, description=text, cents=cents, status="included"))
    if mi in (1, 3, 4) or job in ("J101", "J105"):  # a supplier credit
        base = rng.choice([r for r in rows if r["category"] == "Materials"])
        rows.append({**base, "invoice": next_invoice(base["supplier"]), "description": "Credit, returned goods",
                     "cents": -round(base["cents"] * 0.12 / 10) * 10})
    rows.sort(key=lambda r: r["date"])
    return rows


def add_problems(job, mi, rows):
    """Adds the mistakes people really make, and records what should happen to each one."""
    year, month = MONTHS[mi]
    out = list(rows)
    for _ in range(rng.randint(1, 3)):  # the same invoice line typed in twice
        i = rng.randrange(len(out))
        if out[i]["status"] == "included":
            twin = {**out[i], "status": "duplicate", "typed_again": True}
            out.insert(min(len(out), i + rng.randint(1, 6)), twin)
    singles = [r for r in out if not r.get("typed_again")
               and sum(o["invoice"] == r["invoice"] for o in out) == 1 and r["cents"] > 0]
    picks = rng.sample(singles, 4)
    if job != "J103" and (mi + int(job[-1])) % 2 == 0:
        picks[0].update(status="held", problem="no category")
    if (mi + int(job[-1])) % 3 == 1:
        first = dt.date(year, month, 1)
        picks[1].update(status="held", problem="wrong month", date=first - dt.timedelta(days=rng.randint(2, 9)))
    if (mi + int(job[-1])) % 5 == 2:
        picks[2].update(status="held", problem="no amount")
    if job == "J106" and mi in (2, 4):
        picks[3].update(status="held", problem="bad date")
    return out


# ---------- how each site types things ----------
def spell(rate, right, variants):
    return rng.choice(variants) if rng.random() < rate else right


def typed(row, rate):
    r = dict(row)
    again = row.get("typed_again")
    r["supplier"] = spell(0.9 if again else rate, row["supplier"], VARIANTS[row["supplier"]])
    r["category"] = "" if row.get("problem") == "no category" else spell(rate, row["category"], CAT_VARIANTS[row["category"]])
    if again and rng.random() < 0.6:
        r["invoice"] = row["invoice"].replace("-", " ").lower()
    if again and rng.random() < 0.5:
        r["description"] = row["description"].upper()
    return r


def book(folder, name):
    wb = xlsxwriter.Workbook(str(folder / name))
    f = {
        "title": wb.add_format({"bold": True, "font_size": 14}), "bold": wb.add_format({"bold": True}),
        "date": wb.add_format({"num_format": "d/mm/yyyy"}), "money": wb.add_format({"num_format": "#,##0.00"}),
        "head": wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1}),
        "yellow": wb.add_format({"bg_color": "#FFFF00"}), "grey": wb.add_format({"bold": True, "bg_color": "#BFBFBF"}),
        "red": wb.add_format({"font_color": "#C00000", "italic": True}),
    }
    return wb, f


def excel_day(d):
    return (d - dt.date(1899, 12, 30)).days


def put_total(ws, r, c, first, cents, fmt):
    col = xlsxwriter.utility.xl_col_to_name(c)
    ws.write_formula(r, c, f"=SUM({col}{first + 1}:{col}{r})", fmt, cents / 100)


def jarrah(folder, y, m, rows):
    wb, f = book(folder, f"Jarrah Bridge costs {SHORT[m-1]} {y % 100}.xlsx")
    ws = wb.add_worksheet("Costs")
    ws.write(0, 0, "Jarrah Bridge, monthly costs", f["title"])
    ws.write(1, 0, f"{LONG[m-1]} {y}")
    for c, h in enumerate(["Date", "Supplier", "Category", "Invoice no", "Description", "Amount (ex GST)"]):
        ws.write(3, c, h, f["head"])
    r, total = 4, 0
    for row in rows:
        t = typed(row, 0.15)
        if rng.random() < 0.15:
            ws.write_string(r, 0, f"{row['date'].day}/{row['date'].month}/{row['date'].year}")
        else:
            ws.write_datetime(r, 0, dt.datetime.combine(row["date"], dt.time()), f["date"])
        ws.write(r, 1, t["supplier"]); ws.write(r, 2, t["category"]); ws.write(r, 3, t["invoice"]); ws.write(r, 4, t["description"])
        if row.get("problem") == "no amount":
            ws.write(r, 5, "TBC", f["yellow"])
        else:
            ws.write_number(r, 5, row["cents"] / 100, f["money"]); total += row["cents"]
        r += 1
    ws.write(r, 0, "TOTAL", f["bold"]); put_total(ws, r, 5, 4, total, f["money"])
    ws.set_column(0, 0, 12); ws.set_column(1, 4, 24); ws.set_column(5, 5, 16)
    wb.close()


def karri(folder, y, m, rows):
    wb, f = book(folder, f"KARRI_HR_{y}-{m:02d} v2 FINAL.xlsx")
    ws = wb.add_worksheet("Sheet1")
    for c, h in enumerate(["Vendor", "Cost Type", "Txn Date", "Inv #", "Total inc GST", "Details", "Entered by"]):
        ws.write(0, c, h, f["bold"])
    r, total = 1, 0
    for row in rows:
        t = typed(row, 0.35)
        ws.write(r, 0, t["supplier"]); ws.write(r, 1, t["category"]); ws.write_string(r, 2, row["date"].strftime("%d/%m/%Y"))
        ws.write(r, 3, t["invoice"]); ws.write(r, 5, t["description"]); ws.write(r, 6, rng.choice(["TK", "TK", "RM"]))
        if row.get("problem") == "no amount":
            ws.write(r, 4, "waiting on invoice", f["yellow"])
        else:
            inc = row["cents"] * 11 // 10
            ws.write_number(r, 4, inc / 100, f["money"]); total += inc
        r += 1
    ws.write(r + 1, 0, "Total", f["bold"]); put_total(ws, r + 1, 4, 1, total, f["money"])
    ws.write(r + 3, 0, "NB all amounts include GST as per the invoices", f["red"])
    ws.set_column(0, 6, 20)
    wb.close()


def marri(folder, y, m, rows):
    wb, f = book(folder, f"marri rail {SHORT[m-1].lower()}.xlsx")
    tabs = {"Labour": "Labour", "Plant hire": "Plant", "Fuel": "Fuel", "Materials": "Mat'ls", "Subcontractors": "Subbies"}
    wrong = (y, m) == (2026, 11)
    for cat, tab in tabs.items():
        ws = wb.add_worksheet(tab)
        ws.write(0, 0, f"Marri siding {tab} {SHORT[m-1]}", f["title"])
        for c, h in enumerate(["Date", "Company", "Invoice", "What for", "$"]):
            ws.write(2, c, h, f["grey"])
        r, total = 3, 0
        mine = [x for x in rows if x["category"] == cat]
        for row in mine:
            t = typed(row, 0.25)
            ws.write_string(r, 0, f"{row['date'].day} {SHORT[row['date'].month-1]} {row['date'].year % 100}")
            ws.write(r, 1, t["supplier"]); ws.write(r, 2, t["invoice"]); ws.write(r, 3, t["description"])
            if row.get("problem") == "no amount":
                ws.write(r, 4, "?", f["yellow"])
            else:
                ws.write_number(r, 4, row["cents"] / 100, f["money"]); total += row["cents"]
            r += 1
        ws.write(r, 3, "Total", f["bold"])
        if wrong and cat == "Materials":  # typed by hand before the last row was added
            ws.write_number(r, 4, (total - mine[-1]["cents"]) / 100, f["money"])
        else:
            put_total(ws, r, 4, 3, total, f["money"])
        ws.set_column(0, 4, 22)
    ws = wb.add_worksheet("Notes")
    ws.write(0, 0, "Ring Numbat about the roller, still on site?"); ws.write(1, 0, "Signal cable moved to next month")
    wb.close()


def tuart(folder, y, m, rows):
    wb, f = book(folder, f"Tuart drainage - {LONG[m-1]}.xlsx")
    ws = wb.add_worksheet("Tuart")
    ws.write(0, 2, "TUART DRAINAGE", f["title"]); ws.write(1, 2, "Prepared by site office")
    for c, h in enumerate(["Inv date", "Inv No.", "Supplier name", "Item", "Type", "Cost ex GST"]):
        ws.write(5, c + 1, h, f["head"])
    r, total, week, week_total = 6, 0, None, 0

    def close_week(r):
        ws.write(r, 5, f"Week {week} total", f["bold"]); ws.write(r, 6, f"${week_total/100:,.2f}", f["bold"])
        return r + 2
    for row in rows:
        w = (row["date"].day - 1) // 7 + 1 if row["date"].month == m else 1
        if week is not None and w != week:
            r = close_week(r); week_total = 0
        week = w
        t = typed(row, 0.3)
        ws.write_string(r, 1, f"{row['date'].day}.{row['date'].month}.{row['date'].year % 100}")
        ws.write(r, 2, t["invoice"]); ws.write(r, 3, t["supplier"] + rng.choice(["", "", " ", "\u00a0"])); ws.write(r, 4, t["description"]); ws.write(r, 5, t["category"])
        if row.get("problem") == "no amount":
            ws.write(r, 6, "TBA", f["yellow"])
        else:
            c = row["cents"]
            ws.write_string(r, 6, f"${c/100:,.2f}" + rng.choice(["", " "]) if c >= 0 else f"-${-c/100:,.2f}")
            total += c; week_total += c
        r += 1
    r = close_week(r)
    ws.write(r, 5, "TOTAL FOR MONTH", f["bold"]); ws.write(r, 6, f"${total/100:,.2f}", f["bold"])
    ws.set_column(0, 0, 3); ws.set_column(1, 6, 22)
    wb.close()


def wandoo(folder, y, m, rows):
    wb, f = book(folder, f"Wandoo EW cost sheet {m:02d}-{y % 100}.xlsx")
    ws = wb.add_worksheet("Data entry")
    ws.write(0, 0, "Wandoo Earthworks"); ws.write(0, 4, "Cost sheet", f["title"])
    for c, h in enumerate(["DATE", "INVOICE", "COMPANY", "COST CODE", "NOTES", "NET $"]):
        ws.write(2, c, h, f["grey"])
    r, total = 3, 0
    for row in rows:
        t = typed(row, 0.4)
        ws.write_number(r, 0, excel_day(row["date"]))  # date shown as a bare number
        ws.write(r, 1, t["invoice"]); ws.write(r, 2, t["supplier"]); ws.write(r, 3, t["category"]); ws.write(r, 4, t["description"])
        c = row["cents"]
        if row.get("problem") == "no amount":
            ws.write(r, 5, "", f["yellow"])
        elif c < 0:
            ws.write_string(r, 5, f"({-c/100:,.2f})", f["red"]); total += c
        else:
            ws.write_number(r, 5, c / 100); total += c
        r += 1
    ws.write(r, 4, "TOTAL", f["bold"]); ws.write_number(r, 5, total / 100, f["bold"])
    ws.set_column(0, 5, 20)
    wb.close()


def banksia(folder, y, m, rows):
    wb, f = book(folder, f"Banksia Subdiv {SHORT[m-1]} (updated).xlsx")
    ws = wb.add_worksheet("Ledger")
    ws.merge_range(0, 0, 0, 6, "BANKSIA SUBDIVISION COST LEDGER", f["title"])
    heads = ["Posting date", "Reference", "Payee", "Narration", "Cost category", "Debit", "Credit"]

    def heading(r):
        for c, h in enumerate(heads):
            ws.write(r, c, h, f["head"])
    heading(2)
    r, debit, credit = 3, 0, 0
    for n, row in enumerate(rows):
        if n and n % 25 == 0:  # headings repeated for each printed page
            heading(r); r += 1
        t = typed(row, 0.3)
        if row.get("problem") == "bad date":
            ws.write_string(r, 0, f"??/{row['date'].month}", f["yellow"])
        elif rng.random() < 0.3:
            ws.write_datetime(r, 0, dt.datetime.combine(row["date"], dt.time()), f["date"])
        else:
            ws.write_string(r, 0, f"{row['date'].day:02d}-{SHORT[row['date'].month-1]}-{row['date'].year}")
        ws.write(r, 1, t["invoice"]); ws.write(r, 2, t["supplier"]); ws.write(r, 3, t["description"]); ws.write(r, 4, t["category"])
        c = row["cents"]
        if row.get("problem") == "no amount":
            ws.write(r, 5, "TBC", f["yellow"])
        elif c < 0:
            ws.write_number(r, 6, -c / 100, f["money"]); credit -= c
        else:
            ws.write_number(r, 5, c / 100, f["money"]); debit += c
        r += 1
    ws.write(r, 4, "Total", f["bold"]); ws.write_number(r, 5, debit / 100, f["money"]); ws.write_number(r, 6, credit / 100, f["money"])
    ws.set_column(0, 6, 20)
    wb.close()


WRITERS = {"J101": jarrah, "J102": karri, "J103": marri, "J104": tuart, "J105": wandoo, "J106": banksia}


def write_budget(budgets):
    wb = xlsxwriter.Workbook(str(INPUT / "Budget FY27.xlsx"))
    ws, bold, money = wb.add_worksheet("Budget"), wb.add_format({"bold": True}), wb.add_format({"num_format": "#,##0"})
    ws.write(0, 0, "Monthly cost budget, year to June 2027 (ex GST)", bold)
    order = [7, 8, 9, 10, 11, 12, 1, 2, 3, 4, 5, 6]
    for c, h in enumerate(["Job no", "Site", "Category"] + [f"{SHORT[m-1]} {26 if m > 6 else 27}" for m in order]):
        ws.write(2, c, h, bold)
    r = 3
    for job, table in budgets.items():
        for cat in CATS:
            ws.write(r, 0, job); ws.write(r, 1, SITES[job][0]); ws.write(r, 2, cat)
            for i, amount in enumerate(table[cat]):
                ws.write_number(r, 3 + i, amount, money)
            r += 1
    ws.set_column(1, 2, 20); ws.freeze_panes(3, 3)
    wb.close()


def write_settings():
    wb = xlsxwriter.Workbook(str(INPUT / "Settings.xlsx"))
    bold = wb.add_format({"bold": True, "bg_color": "#0B5786", "font_color": "#FFFFFF"})

    def sheet(name, heads, rows, widths=(30, 26, 26)):
        ws = wb.add_worksheet(name)
        for c, h in enumerate(heads):
            ws.write(0, c, h, bold); ws.set_column(c, c, widths[c])
        for r, row in enumerate(rows, 1):
            for c, v in enumerate(row):
                ws.write(r, c, v)
        ws.freeze_panes(1, 0)
    sheet("Sites", ["Job no", "Site name", "Word in file name"], [(j, s[0], s[1]) for j, s in SITES.items()], (12, 26, 22))
    sheet("Column headings", ["Heading in the file", "What it means"], [
        ("Date", "date"), ("Txn Date", "date"), ("Inv date", "date"), ("Posting date", "date"),
        ("Supplier", "supplier"), ("Vendor", "supplier"), ("Company", "supplier"), ("Supplier name", "supplier"), ("Payee", "supplier"),
        ("Category", "category"), ("Cost Type", "category"), ("Type", "category"), ("Cost code", "category"), ("Cost category", "category"),
        ("Invoice no", "invoice"), ("Inv #", "invoice"), ("Invoice", "invoice"), ("Inv No.", "invoice"), ("Reference", "invoice"),
        ("Description", "description"), ("Details", "description"), ("What for", "description"), ("Item", "description"),
        ("Notes", "description"), ("Narration", "description"),
        ("Amount (ex GST)", "amount"), ("$", "amount"), ("Cost ex GST", "amount"), ("Net $", "amount"), ("Debit", "amount"),
        ("Total inc GST", "amount with gst"), ("Credit", "credit")])
    sheet("Categories", ["As typed", "Report category"], [(c, c) for c in CATS] + [(v.strip(), c) for c in CATS for v in CAT_VARIANTS[c]])
    names = [s for g in SUPPLIERS.values() for s in g]
    sheet("Suppliers", ["As typed", "Report name"], [(n, n) for n in names] + [(v, n) for n in names for v in VARIANTS[n]])
    sheet("Rules", ["Rule", "Value"], [("GST rate", 0.1), ("Financial year starts in month", 7),
                                       ("Flag a cost this many times its usual size", 5)], (44, 12))
    wb.close()


def main():
    if SITE_FILES.exists():
        shutil.rmtree(SITE_FILES)
    budgets = {}
    for job, (_, _, base) in SITES.items():
        budgets[job] = {}
        for cat, k in zip(CATS, base):
            budgets[job][cat] = [round(k * 1000 * (1 + 0.04 * rng.uniform(-1, 1)) / 100) * 100 for _ in range(12)]
    for mi, (y, m) in enumerate(MONTHS):
        folder = SITE_FILES / f"{y}-{m:02d}"
        folder.mkdir(parents=True)
        month = {job: rows_for(job, mi, {c: budgets[job][c][mi] for c in CATS}) for job in SITES}
        if m in (9, 11):  # one traffic control invoice charged to two sites
            src = next(r for r in month["J101"] if r["supplier"] == "Potoroo Traffic Control")
            src["shared"] = True
            month["J104"].append({**src, "description": "Traffic crew days"})
            month["J104"].sort(key=lambda r: r["date"])
        if m == 11:  # an extra digit: a fuel drop typed ten times too large
            slip = next(r for r in month["J106"] if r["category"] == "Fuel" and r["cents"] > 0)
            slip["cents"] *= 10
            slip["shared"] = True
        for job, rows in month.items():
            protected = [r for r in rows if r.get("shared")]
            rows = add_problems(job, mi, rows)
            for r in protected:
                if r["status"] != "included":
                    raise SystemExit("A planted example was overwritten, change the seed")
            WRITERS[job](folder, y, m, rows)
            for r in rows:
                answers.append(dict(month=f"{y}-{m:02d}", job=job, date=r["date"].isoformat(), supplier=r["supplier"],
                                    category=r["category"], invoice=r["invoice"], cents=r["cents"],
                                    status=r["status"], problem=r.get("problem")))
    write_budget(budgets)
    write_settings()
    (ROOT / "tests" / "answer_key.json").write_text(json.dumps(
        {"rows": answers, "budget": {j: {c: b[:5] for c, b in t.items()} for j, t in budgets.items()}}, indent=0))
    print(f"{len(answers)} cost rows in {len(MONTHS) * len(SITES)} site files")


if __name__ == "__main__":
    main()
