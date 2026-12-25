"""Adds each new day's raw export from input/ as a new sheet in output/DailyReporting.xlsx.

    python daily_report.py                                  add every day in input/ that has no sheet yet
    python daily_report.py input/25_Dec_Raw_data.csv        add one file
    python daily_report.py input/25_Dec_Raw_data.csv --replace   rebuild that day, losing edits made to its sheet
    python daily_report.py --refresh                        only rebuild the Trend sheet
"""
import argparse
import csv
import math
import os
import re
import shutil
import sys
from collections import Counter
from copy import copy
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L

ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "output" / "DailyReporting.xlsx"
INPUT = ROOT / "input"
BACKUPS = ROOT / "backups"
MONTHS = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()
SUPP = {"G": "sreq", "I": "simp", "O": "secpm"}

SIMILAR = 1.5  # traffic within 1.5x counts as similar; tested on 18-23 Dec
MIN_REVENUE = 1.9  # smallest revenue kept on 18-24 Dec was $1.93
RULES_TOP = 9  # first site row on the Rules sheet
RANGES = "eCPM Ranges"
MAX_RAISE = 25  # largest "% Supp eCPM" increase used to reach a range (yours go up to 20)
MAX_CUT = 45    # largest cut (yours go down to -45)
RULE_FIELDS = ("site", "share", "fee", "ref", "base", "fixed", "suppress")

REVIEW = PatternFill("solid", fgColor="FFFCE4D6")    # carried forward
ADJUSTED = PatternFill("solid", fgColor="FFBDD7EE")  # changed because of traffic or eCPM range
NEW_UNIT = PatternFill("solid", fgColor="FFF4B084")  # first appearance, starts at 0
HEAD = PatternFill("solid", fgColor="FFD9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="FFFFFFCC")
RED = PatternFill("solid", bgColor="FFFFC7CE")

COLUMNS = {
    "id": ["suppid", "id", "supplyid", "supplierid"],
    "unit": ["adunit", "adunitname", "adunits", "unit"],
    "req": ["requests", "request", "adrequests", "totalrequests", "totaladrequests"],
    "imp": ["impression", "impressions", "totalimpressions", "adimpressions"],
    "ecpm": ["ecpm", "averageecpm", "avgecpm", "totalaverageecpm"],
    "rev": ["revenue", "totalrevenue", "grossrevenue", "earnings"],
}

DEFAULT_RULES = [  # site text, share %, fee %, ref %, ref base, fixed eCPM, use % Supp, note
    ("apexnews", 80, 10, 5, "FEE", None, "YES", "Includes apexnews-af and apexnews-latam"),
    ("abplive", 80, 10, 0, "NONE", 0.20, "YES", "No Ref. Final publisher eCPM fixed at $0.20"),
    ("oneindia", 80, 10, 3, "FEE", None, "YES", None),
    ("goodreturns", 80, 10, 5, "PUB", None, "YES", None),
    ("ntnews", 80, 10, 10, "PUB", None, "YES", None),
    ("deepika", 80, 10, 0, "NONE", None, "YES", "No Ref"),
    ("mykhel", 80, 10, 5, "PUB", None, "YES", None),
    ("asianetnews", 80, 10, 5, "PUB", None, "YES", None),
    ("filmibeat", 80, 10, 5, "PUB", None, "YES", None),
    ("telanganatoday", 70, 10, 5, "FEE", None, "YES", "70% revenue share"),
    ("newindianexpress", 80, 10, 0, "NONE", 0.30, "YES", "No Ref. Final publisher eCPM fixed at $0.30"),
    ("nakkheeran", 80, 10, 5, "PUB", None, "YES", None),
    ("DEFAULT", 80, 10, 5, "PUB", None, "YES", "Used for any site not listed above"),
]
RANGE_GROUPS = [  # text in ad unit name, raw eCPM from, raw eCPM to (blank = any), range you gave
    ("apexnews", 0.90, None, (0.90, 1.00)),
    ("apexnews", None, 0.60, None),
    ("mb_acx_apexnews", None, None, None),
    ("apexnews-af", None, None, None),
    ("apexnews-latam", None, None, None),
    ("oneindia", None, None, None),
    ("goodreturns", None, None, None),
    ("ntnews", None, None, None),
    ("deepika", None, None, (0.40, 0.60)),
    ("mykhel", None, None, None),
    ("asianetnews", None, None, None),
    ("filmibeat", None, None, None),
    ("telanganatoday", None, None, None),
    ("nakkheeran", None, None, None),
]
FILLS = "Fill Rate Ranges"
FILL_GIVEN = {"abplive": (68, 72)}  # Pub Fill Rate % given by the user; others are measured and switched off
FILL_GROUPS = [g[:3] for g in RANGE_GROUPS] + [("abplive", None, None), ("newindianexpress", None, None)]
MARGINS = [("apexnews", 28, 35)]  # lowest and highest margin % for each ad unit, given by the user
MAX_IMP_CUT = 50  # deepest "% Supp Impression" cut used to reach a margin range
FEES = "Fee and Referral"
GUIDE = "Color Guide"
FEES_TOP = 6  # first site row on that sheet
MAX_FILL_RAISE = 25  # largest "% Supp Impression" increase you have used
ID_FIXES = [
    ("ntnews.com_300x250_Adchronix_ATS_GAM_01", 126),
    ("filmibeat.com_300x250_Adchronix_ATS_GAM_2", 132),
]


class Stop(Exception):
    """A problem the user has to fix; shown without a traceback."""


def key(unit):
    return str(unit).strip().casefold()


# ---------- dates and day sheets ----------

def title_for(d):
    suffix = "th" if 11 <= d.day <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(d.day % 10, "th")
    return f"{d.day}{suffix} {MONTHS[d.month - 1]}"


def title_day_month(title):
    m = re.fullmatch(r"(\d{1,2})(?:st|nd|rd|th) ([A-Z][a-z]{2})", title.strip())
    return (int(m[1]), MONTHS.index(m[2]) + 1) if m and m[2] in MONTHS else None


def nearest(day, month, ref):
    options = []
    for y in (ref.year - 1, ref.year, ref.year + 1):
        try:
            options.append(date(y, month, day))
        except ValueError:
            pass
    if not options:
        raise Stop(f"{day}/{month} is not a valid date.")
    return min(options, key=lambda d: abs((d - ref).days))


def day_sheets(wb, ref):
    """[(date, sheet)] in workbook order. Titles have no year, so it is worked out backwards."""
    found, later = [], None
    for ws in reversed(wb.worksheets):
        dm = title_day_month(ws.title)
        if not dm:
            continue
        d = nearest(*dm, later or ref)
        if later and d >= later:
            d = d.replace(year=d.year - 1)
        found.append((d, ws))
        later = d
    return found[::-1]


def date_from_name(name, ref):
    m = re.search(r"(20\d\d)[-_. ]?(\d\d)[-_. ]?(\d\d)", name)
    try:
        if m:
            return date(int(m[1]), int(m[2]), int(m[3]))
        m = re.search(r"(?<!\d)(\d{1,2})[-_.](\d{1,2})[-_.](20\d\d)", name)
        if m:
            return date(int(m[3]), int(m[2]), int(m[1]))
    except ValueError:
        return None
    m = re.search(r"(?<!\d)(\d{1,2})(?:st|nd|rd|th)?[-_. ]*(" + "|".join(MONTHS) + ")", name, re.I)
    return nearest(int(m[1]), MONTHS.index(m[2].title()) + 1, ref) if m else None


def data_rows(ws):
    r = 2
    while ws.cell(r, 2).value not in (None, ""):
        r += 1
    return range(2, r)


# ---------- reading the export ----------

def number(v, what, line):
    if isinstance(v, (int, float)):
        return v
    text = re.sub(r"[,$\s]|USD", "", str(v or ""))
    try:
        n = float(text)
    except ValueError:
        raise Stop(f"Line {line}: {what} is '{v}', which is not a number.")
    return int(n) if n.is_integer() and "." not in text else n


def read_table(path):
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
        table = [list(r) for r in ws.iter_rows(values_only=True)]
    else:
        raw = path.read_bytes()
        if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
            text = raw.decode("utf-16")
        else:
            try:
                text = raw.decode("utf-8-sig")
            except UnicodeDecodeError:
                text = raw.decode("cp1252")
        head = "\n".join(text.splitlines()[:15])
        delim = max(",;\t", key=head.count)
        table = list(csv.reader(text.splitlines(), delimiter=delim))

    return table


def file_date(path, today):
    """The day a file is for: its Date column if it has one, otherwise the date in its name."""
    table = read_table(path)
    found = set()
    for i, row in enumerate(table[:15]):
        names = [str(c or "").strip().lower() for c in row]
        if "date" in names:
            c = names.index("date")
            for line in table[i + 1:]:
                v = line[c] if c < len(line) else None
                if isinstance(v, datetime):
                    found.add(v.date())
                elif re.match(r"20\d\d-\d\d-\d\d", str(v or "")):
                    found.add(date.fromisoformat(str(v)[:10]))
            break
    if len(found) > 1:
        raise Stop(f"{path.name} has more than one day in it ({min(found)} to {max(found)}). Export one day per file.")
    named = date_from_name(path.stem, today)
    if found and named and named not in found:
        raise Stop(f"{path.name}: the name says {named:%d %b %Y} but its Date column says {min(found):%d %b %Y}.")
    return min(found) if found else named


def read_exports(paths):
    """Several files for one day (such as a separate MB_ACX export) are joined."""
    rows, warnings, seen = [], [], {}
    for path in paths:
        more, notes = read_export(path)
        for r in more:
            if key(r["unit"]) in seen:
                raise Stop(f"'{r['unit']}' is in both {seen[key(r['unit'])]} and {path.name}. Remove one and run again.")
            seen[key(r["unit"])] = path.name
        rows += more
        warnings += notes
    return sorted(rows, key=lambda r: -r["req"]), warnings


def read_export(path):
    """Returns (rows, warnings). Raises Stop for anything that would give a wrong sheet."""
    table = read_table(path)
    cols = start = None
    for i, row in enumerate(table[:15]):
        names = [re.sub(r"[^a-z]", "", str(c or "").lower()) for c in row]
        hit = {}
        for field, aliases in COLUMNS.items():
            for a in aliases:
                if a in names:
                    hit[field] = names.index(a)
                    break
        if "unit" in hit and len(hit) >= 3:
            cols, start = hit, i
            break
    if cols is None:
        raise Stop(f"{path.name}: no header row with an 'Ad unit' column was found.")
    missing = [f for f in ("req", "imp", "rev") if f not in cols]
    if missing:
        names = {"req": "Requests", "imp": "Impression", "rev": "Revenue"}
        raise Stop(f"{path.name}: missing column(s): {', '.join(names[m] for m in missing)}. "
                   f"Found: {', '.join(str(c) for c in table[start] if c)}")

    rows, warnings, seen = [], [], {}
    for n, row in enumerate(table[start + 1:], start + 2):
        get = lambda f: row[cols[f]] if f in cols and cols[f] < len(row) else None
        unit = str(get("unit") or "").strip()
        if not unit or re.fullmatch(r"(grand )?totals?:?", unit, re.I):
            continue
        if unit[0] in "=+@":
            raise Stop(f"Line {n}: ad unit name '{unit}' looks like a formula.")
        if key(unit) in seen:
            raise Stop(f"'{unit}' appears twice (lines {seen[key(unit)]} and {n}). Remove one and run again.")
        seen[key(unit)] = n
        r = {"unit": unit, "id": None}
        for f, label in (("req", "Requests"), ("imp", "Impression"), ("rev", "Revenue")):
            r[f] = number(get(f), label, n)
            if r[f] < 0:
                raise Stop(f"Line {n}: {label} is negative for '{unit}'.")
        sid = get("id")
        if sid not in (None, ""):
            r["id"] = number(sid, "Supp_id", n)
        if "ecpm" in cols:
            r["ecpm"] = number(get("ecpm"), "eCPM", n)
        else:
            r["ecpm"] = round(r["rev"] / r["imp"] * 1000, 2) if r["imp"] else 0
        gap = r["rev"] - r["imp"] * r["ecpm"] / 1000
        # eCPM has two decimals, so allow for its rounding
        if abs(gap) > r["imp"] * 0.005 / 1000 + 0.02 and abs(gap) > 0.02 * r["rev"]:
            warnings.append(f"{unit}: revenue ${r['rev']:.2f} but impressions x eCPM gives "
                            f"${r['rev'] - gap:.2f}")
        if r["imp"] > r["req"]:
            warnings.append(f"{unit}: more impressions than requests")
        rows.append(r)
    if not rows:
        raise Stop(f"{path.name}: no ad unit rows were found.")
    if "ecpm" not in cols:
        warnings.append("No eCPM column, so it was worked out from revenue and impressions")
    rows.sort(key=lambda r: -r["req"])
    return rows, warnings


# ---------- rules ----------

def add_min_revenue(ws):
    """Setting in row 7; also added to workbooks made before it existed."""
    ws["A7"], ws["B7"] = "Leave out ad units with revenue below ($)", MIN_REVENUE
    ws["C7"] = "Small units are left out of new day sheets, as on 18-24 Dec. Use 0 to keep every unit."
    for c in ws["A7:C7"][0]:
        c.font = Font(name="Calibri", size=11)
    ws["B7"].fill = INPUT_FILL


def create_fees(wb, days):
    """Fee and referral settings on their own sheet. Rates already typed on the Rules sheet are carried over."""
    rules, used = wb["Rules"], {}
    sites, r = [], RULES_TOP
    while rules.cell(r, 1).value not in (None, ""):
        sites.append([rules.cell(r, c).value for c in (1, 3, 4, 5)])
        r += 1
    names = [{"site": x[0]} for x in sites]
    for _, day in days:
        for n in data_rows(day):
            seen = used.setdefault(rule_for(day.cell(n, 2).value, names)["site"], ([], []))
            for formula, box in zip((day.cell(n, 20).value, day.cell(n, 21).value), seen):
                m = re.search(r"\*([\d.]+)%$", str(formula or ""))
                box.append(float(m[1]) if m else 0)
    ws = wb.create_sheet(FEES, wb.index(rules) + 1)
    font = lambda **k: Font(name="Calibri", size=11, **k)
    ws["A1"] = "Fee and referral for each publisher"
    ws["A1"].font = Font(name="Calibri", bold=True, size=14)
    ws["A2"] = ("Edit the yellow cells. Changes apply to days added afterwards. The grey columns show the lowest and "
                "highest rates in your day sheets when this sheet was made.")
    ws["A3"] = "Ref based on: FEE = % of the MB/ATS/VTZ fee, PUB = % of publisher revenue, NONE = no Ref."
    ws["A2"].font = ws["A3"].font = font()
    for c, h in enumerate(("Site (text in ad unit name)", "MB/ATS/VTZ fee %", "Ref %", "Ref based on",
                           "Lowest fee % used", "Highest fee % used", "Lowest Ref % used", "Highest Ref % used"), 1):
        cell = ws.cell(FEES_TOP - 1, c, h)
        cell.font, cell.fill = font(bold=True), HEAD
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    grey = PatternFill("solid", fgColor="FFF2F2F2")
    for r, site in enumerate(sites, FEES_TOP):
        fee, ref = used.get(site[0], ([], []))
        past = [f(x) if x else None for x in (fee, ref) for f in (min, max)]
        for c, v in enumerate([*site, *past], 1):
            cell = ws.cell(r, c, v)
            cell.font, cell.fill = font(), INPUT_FILL if c < 5 else grey
        # the Rules sheet now only shows these rates
        n = r - FEES_TOP + RULES_TOP
        for c, col in ((3, "B"), (4, "C"), (5, "D")):
            cell = rules.cell(n, c)
            cell.value = f"=IFERROR(VLOOKUP($A{n},'{FEES}'!$A${FEES_TOP}:$D$200,{'ABCD'.index(col) + 1},FALSE),\"\")"
            cell.fill = grey
    rules["A3"] = f"The grey fee and Ref columns are only shown here. Edit them on the {FEES} sheet."
    rules["A3"].font = font()
    for col, w in zip("ABCDEFGH", (32, 13, 9, 13, 12, 12, 12, 12)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = f"A{FEES_TOP}"


def read_fees(wb):
    ws, out, r = wb[FEES], {}, FEES_TOP
    while ws.cell(r, 1).value not in (None, ""):
        site, fee, ref, base = (ws.cell(r, c).value for c in range(1, 5))
        base = str(base or "NONE").strip().upper()
        if base not in ("FEE", "PUB", "NONE"):
            raise Stop(f"{FEES} row {r}: 'Ref based on' must be FEE, PUB or NONE, not '{base}'.")
        if not all(isinstance(v, (int, float)) for v in (fee, ref or 0)):
            raise Stop(f"{FEES} row {r} ({site}): the rates must be numbers.")
        out[key(site)] = {"fee": fee, "ref": ref or 0, "base": base}
        r += 1
    return out


def create_guide(wb, day):
    """What every colour in the workbook means. Day-sheet samples are copied from a real day sheet."""
    ws = wb.create_sheet(GUIDE)
    font = lambda **k: Font(name="Calibri", **k)
    ws["A1"] = "What the colours mean"
    ws["A1"].font = font(bold=True, size=14)
    ink = lambda color: Font(name="Calibri", size=11, bold=True, color=color)
    parts = [
        ('"% Supp" cells on day sheets added by the script (columns G, I, O)', [
            (REVIEW, None, "Light orange", "Same value as the last time this ad unit appeared."),
            (ADJUSTED, None, "Blue", "Changed by the script: requests moved a lot, or to reach the eCPM, fill rate or margin range. "
                                     "Check these first. Hover over the cell for the reason."),
            (NEW_UNIT, None, "Dark orange", "New ad unit. Starts at 0, please review."),
        ]),
        ("Columns on every day sheet", [
            (day["A1"].fill, None, "Light blue", "Header row."),
            (None, None, "White", "Raw numbers from the export: Requests, Impression, eCPM, Revenue."),
            (day["H2"].fill, None, "Light gold", "Names, rates and calculated columns."),
            (day["I2"].fill, None, "Orange", 'The "% Supp" columns you choose, and Final Impressions.'),
            (day["P2"].fill, None, "Green", "Publisher's side: Pub Fill Rate, Final Pub eCPM, Pub Revenue."),
            (day["W2"].fill, None, "Bright yellow", "Margin."),
            (PatternFill("solid", fgColor="FFFFC7CE"), None, "Light red", "Margin below 20% (sheets from 24 Dec onwards)."),
        ]),
        ("Text colour on day sheets", [
            (None, ink("FFFF0000"), "Red text", "Apexnews and goodreturns."),
            (None, ink("FF002060"), "Dark blue text", "abplive, Oneindia, newindianexpress and Telangana Today."),
            (None, ink("FF000000"), "Black text", "asianetnews, deepika, filmibeat, mykhel, nakkheeran and ntnews."),
        ]),
        ("Trend sheet", [
            (PatternFill("solid", fgColor="FFFFC7CE"), None, "Light red",
             "Revenue moved by 20% or more since the day before, or margin is below 20%. Levels are on the Rules sheet."),
        ]),
        ("Settings sheets (Rules, Fee and Referral, eCPM Ranges, Fill Rate Ranges)", [
            (INPUT_FILL, None, "Light yellow", "You can edit these cells."),
            (PatternFill("solid", fgColor="FFF2F2F2"), None, "Grey", "For information only. Don't edit."),
            (HEAD, None, "Light blue", "Headings."),
        ]),
    ]
    n = 3
    for title, lines in parts:
        ws.cell(n, 1, title).font = font(bold=True, size=12)
        for fill, text, name, meaning in lines:
            n += 1
            sample = ws.cell(n, 1, "Sample")
            sample.font = text or font(size=11)
            if fill:
                sample.fill = copy(fill)
            sample.alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(n, 2, name).font = font(size=11)
            ws.cell(n, 3, meaning).font = font(size=11)
            ws.cell(n, 2).alignment = Alignment(vertical="center")
            ws.cell(n, 3).alignment = Alignment(wrap_text=True, vertical="center")
        n += 2
    for col, w in zip("ABC", (14, 18, 95)):
        ws.column_dimensions[col].width = w


def add_margins(ws):
    """Margin range table in columns M-O; also added to workbooks made before it existed."""
    top = RULES_TOP - 1
    for c, h in enumerate(("Margin range for each ad unit: site", "Lowest %", "Highest %"), 13):
        cell = ws.cell(top, c, h)
        cell.font, cell.fill = Font(name="Calibri", size=11, bold=True), HEAD
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for r in range(RULES_TOP, RULES_TOP + 3):  # two spare rows
        for c in (13, 14, 15):
            cell = ws.cell(r, c)
            cell.font, cell.fill = Font(name="Calibri", size=11), INPUT_FILL
    for r, row in enumerate(MARGINS, RULES_TOP):
        for c, v in enumerate(row, 13):
            ws.cell(r, c, v)
    for col, w in zip("LMNO", (3, 26, 10, 10)):
        ws.column_dimensions[col].width = w


def create_rules(wb):
    ws = wb.create_sheet("Rules")
    ws["A1"] = "Rules for new day sheets"
    ws["A1"].font = Font(name="Calibri", bold=True, size=14)
    ws["A2"] = ("Edit the yellow cells. Changes apply to days added afterwards; existing day sheets keep their "
                "own rates. Flag levels apply to the Trend sheet the next time it opens.")
    ws["A4"], ws["B4"] = "Flag when revenue moves by (%)", 20
    ws["A5"], ws["B5"] = "Flag when margin is below (%)", 20
    ws["A6"], ws["B6"] = "New ad units start from", "ZERO"
    ws["C6"] = "ZERO = all three % Supp values at 0. SIMILAR = copy the site's unit with the closest traffic."
    add_min_revenue(ws)
    add_margins(ws)
    heads = ["Site (text in ad unit name)", "Rev Sharing %", "MB/ATS/VTZ %", "Ref %",
             "Ref based on", "Fixed publisher eCPM ($)", "Use % Supp? (YES/NO)", "Notes"]
    for c, h in enumerate(heads, 1):
        ws.cell(RULES_TOP - 1, c, h)
    for r, rule in enumerate(DEFAULT_RULES, RULES_TOP):
        for c, v in enumerate(rule, 1):
            ws.cell(r, c, v)
    top = RULES_TOP - 1
    ws.cell(top, 10, "Supp_id corrections: ad unit")
    ws.cell(top, 11, "Supp_id")
    for r, fix in enumerate(ID_FIXES, RULES_TOP):
        ws.cell(r, 10, fix[0])
        ws.cell(r, 11, fix[1])
    end = RULES_TOP + len(DEFAULT_RULES)
    ws.cell(end + 1, 1, "Ref based on: FEE = % of the MB/ATS/VTZ fee, PUB = % of publisher revenue, NONE = no Ref.")
    ws.cell(end + 2, 1, "Use % Supp? NO sets all three % Supp values to 0 for that site. A fixed eCPM still applies.")
    ws.cell(end + 3, 1, "To add a site, insert a row above DEFAULT, and add its rates on the Fee and Referral sheet.")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Calibri", size=11, bold=c.row == top)
    for c in [*ws[top][:8], ws.cell(top, 10), ws.cell(top, 11)]:
        c.fill = HEAD
        c.alignment = Alignment(wrap_text=True, vertical="center")
    edit = [ws["B4"], ws["B5"], ws["B6"]] + [ws.cell(r, c) for r in range(RULES_TOP, end) for c in range(1, 8)]
    edit += [ws.cell(r, c) for r in range(RULES_TOP, RULES_TOP + len(ID_FIXES)) for c in (10, 11)]
    for c in edit:
        c.fill = INPUT_FILL
    for col, w in zip("ABCDEFGHIJK", (32, 11, 13, 8, 13, 16, 13, 46, 3, 52, 10)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = f"A{RULES_TOP}"
    return ws


def read_rules(wb):
    ws, fees = wb["Rules"], read_fees(wb)
    rules, r = [], RULES_TOP
    while ws.cell(r, 1).value not in (None, ""):
        site, share, fixed, suppress = (ws.cell(r, c).value for c in (1, 2, 6, 7))
        if key(site) not in fees:
            raise Stop(f"'{site}' is on the Rules sheet but not on the {FEES} sheet. Add it there too.")
        suppress = str(suppress or "YES").strip().upper()
        if suppress not in ("YES", "NO"):
            raise Stop(f"Rules row {r} ({site}): 'Use % Supp?' must be YES or NO, not '{suppress}'.")
        if not all(isinstance(v, (int, float)) for v in (share, fixed or 0)):
            raise Stop(f"Rules row {r} ({site}): the rates must be numbers.")
        rules.append({"site": str(site).strip(), "share": share, **fees[key(site)],
                      "fixed": fixed, "suppress": suppress})
        r += 1
    if not any(x["site"].upper() == "DEFAULT" for x in rules):
        raise Stop("The Rules sheet needs a DEFAULT row.")
    ids, r = {}, RULES_TOP
    while ws.cell(r, 10).value not in (None, ""):
        ids[key(ws.cell(r, 10).value)] = ws.cell(r, 11).value
        r += 1
    margins, r = [], RULES_TOP
    while ws.cell(r, 13).value not in (None, ""):
        site, low, high = (ws.cell(r, c).value for c in (13, 14, 15))
        if not all(isinstance(v, (int, float)) for v in (low, high)) or not 1 < low < high < 100:
            raise Stop(f"Rules row {r}: check the margin range for {site}. Type 28 for 28%.")
        margins.append((str(site).strip(), low, high))
        r += 1
    start = str(ws["B6"].value or "ZERO").strip().upper()
    if start not in ("ZERO", "SIMILAR"):
        raise Stop(f"Rules cell B6 must be ZERO or SIMILAR, not '{start}'.")
    smallest = ws["B7"].value or 0
    if not isinstance(smallest, (int, float)):
        raise Stop(f"Rules cell B7 must be a number, not '{smallest}'.")
    return {"min_rev": smallest, "margins": margins, "sites": rules, "ids": ids, "start": start, "move": ws["B4"].value, "margin": ws["B5"].value}


def rule_for(unit, sites):
    hits = [s for s in sites if s["site"].upper() != "DEFAULT" and s["site"].casefold() in key(unit)]
    if hits:
        return max(hits, key=lambda s: len(s["site"]))
    return next(s for s in sites if s["site"].upper() == "DEFAULT")


# ---------- final publisher eCPM ranges ----------

def range_for(unit, ecpm, ranges):
    hits = [g for g in ranges if g["text"].casefold() in key(unit)]
    if not hits:
        return None
    size = max(len(g["text"]) for g in hits)
    return next((g for g in hits if len(g["text"]) == size
                 and (g["from"] is None or ecpm >= g["from"]) and (g["to"] is None or ecpm < g["to"])), None)


def learn_ranges(past):
    """The final publisher eCPM range used for each group on past days (middle 80%, plus or minus 2 cents)."""
    groups = [{"text": t, "from": a, "to": b, "given": given} for t, a, b, given in RANGE_GROUPS]
    out = []
    for g in groups:
        seen = sorted(p["final"] for p in past if p["final"] and range_for(p["unit"], p["ecpm"], groups) is g)
        if g["given"]:
            low, high = g["given"]
        elif len(seen) >= 3:
            at = lambda q: seen[int(q * (len(seen) - 1))] + (q * (len(seen) - 1) % 1) * (
                seen[min(int(q * (len(seen) - 1)) + 1, len(seen) - 1)] - seen[int(q * (len(seen) - 1))])
            low, high = round(at(0.1) - 0.02, 2), round(at(0.9) + 0.02, 2)
        else:
            continue
        out.append({**g, "low": low, "high": high, "rows": len(seen)})
    return out


def create_ranges(wb, past):
    ws = wb.create_sheet(RANGES)
    font = lambda **k: Font(name="Calibri", **k)
    ws["A1"] = "Final publisher eCPM range for each publisher"
    ws["A1"].font = font(bold=True, size=14)
    ws["A2"] = ("Edit the yellow cells. For new days, if a unit's usual % Supp eCPM puts it outside its range, "
                "the script picks the nearest step of 5 that brings it back in.")
    ws["A2"].font = font(size=11)
    heads = ["Text in ad unit name", "Raw eCPM from", "Raw eCPM below", "Lowest final eCPM ($)",
             "Highest final eCPM ($)", "Where it comes from"]
    for c, h in enumerate(heads, 1):
        cell = ws.cell(4, c, h)
        cell.font, cell.fill = font(size=11, bold=True), HEAD
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for r, g in enumerate(learn_ranges(past), 5):
        source = "Given by you" if g["given"] else f"Learned from {g['rows']} rows in your day sheets"
        for c, v in enumerate((g["text"], g["from"], g["to"], g["low"], g["high"], source), 1):
            cell = ws.cell(r, c, v)
            cell.font = font(size=11)
            if c < 6:
                cell.fill = INPUT_FILL
            if 1 < c < 6:
                cell.number_format = "0.00"
    n = ws.max_row + 2
    for i, text in enumerate((
            "The longest matching text is used, so mb_acx_apexnews wins over apexnews.",
            "Leave the raw eCPM cells empty to cover every unit of that publisher.",
            f"Changes are limited to +{MAX_RAISE}% and -{MAX_CUT}%. Fixed eCPMs (abplive, newindianexpress) are on the Rules sheet.")):
        ws.cell(n + i, 1, text).font = font(size=11)
    for col, w in zip("ABCDEF", (26, 13, 13, 15, 15, 44)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"


def read_ranges(wb):
    ws, out, r = wb[RANGES], [], 5
    while ws.cell(r, 1).value not in (None, ""):
        text, a, b, low, high = (ws.cell(r, c).value for c in range(1, 6))
        if not all(isinstance(v, (int, float)) for v in (low, high, a or 0, b or 0)) or low > high:
            raise Stop(f"{RANGES} row {r} ({text}): check the numbers; the lowest must not be above the highest.")
        out.append({"text": str(text).strip(), "from": a, "to": b, "low": low, "high": high})
        r += 1
    return out


def fit_range(usual, pecpm, band):
    """Keeps the usual % if it lands in the range, otherwise the nearest step of 5 that does."""
    final = lambda s: pecpm * (1 + s / 100)
    low, high = band["low"] - 0.005, band["high"] + 0.005  # to the nearest cent: $0.898 counts as $0.90
    if not pecpm or low <= final(usual) <= high:
        return usual, True
    steps = range(-MAX_CUT, MAX_RAISE + 1, 5)
    inside = [s for s in steps if low <= final(s) <= high]
    if inside:
        return min(inside, key=lambda s: abs(s - usual)), True
    miss = lambda s: max(band["low"] - final(s), final(s) - band["high"])
    best = min(steps, key=lambda s: (miss(s), abs(s - usual)))
    return best, False


def pub_fill(req, imp, sreq, simp):
    return imp * (1 + simp / 100) / (req * (1 + sreq / 100)) * 100


def fit_fill(req, imp, sreq, simp, low, high):
    """Keeps the usual "% Supp Impression" if Pub Fill Rate is in range, otherwise the nearest step of 5 that is."""
    fill = lambda i: pub_fill(req, imp, sreq, i)
    if low <= fill(simp) <= high:
        return simp, fill(simp)
    steps = range(-50, MAX_FILL_RAISE + 1, 5)
    inside = [i for i in steps if low <= fill(i) <= high]
    miss = lambda i: max(low - fill(i), fill(i) - high)
    best = min(inside, key=lambda i: abs(i - simp)) if inside else min(steps, key=lambda i: (miss(i), abs(i - simp)))
    return best, fill(best)


def learn_fills(past):
    """Lowest and highest Pub Fill Rate used per group. Only ranges given by the user are switched on."""
    groups = [{"text": t, "from": a, "to": b} for t, a, b in FILL_GROUPS]
    out = []
    for g in groups:
        seen = [pub_fill(p["req"], p["imp"], p["vals"]["sreq"], p["vals"]["simp"]) for p in past
                if p["req"] and p["imp"] and range_for(p["unit"], p["ecpm"], groups) is g]
        given = FILL_GIVEN.get(g["text"])
        if given or seen:
            low, high = given or (math.floor(min(seen)), math.ceil(max(seen)))
            out.append({**g, "low": low, "high": high, "use": bool(given), "rows": len(seen)})
    return out


def create_fills(wb, past):
    ws = wb.create_sheet(FILLS)
    font = lambda **k: Font(name="Calibri", size=11, **k)
    ws["A1"] = "Pub Fill Rate range for each publisher"
    ws["A1"].font = Font(name="Calibri", bold=True, size=14)
    ws["A2"] = ('Edit the yellow cells. Where "Use it?" is YES, "% Supp Impression" on new days is moved to the nearest '
                "step of 5 that puts Pub Fill Rate in the range.")
    ws["A2"].font = font()
    for c, h in enumerate(("Text in ad unit name", "Raw eCPM from", "Raw eCPM below", "Lowest fill rate %",
                           "Highest fill rate %", "Use it? (YES/NO)", "Where it comes from"), 1):
        cell = ws.cell(4, c, h)
        cell.font, cell.fill = font(bold=True), HEAD
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for r, g in enumerate(sorted(learn_fills(past), key=lambda g: not g["use"]), 5):
        source = "Given by you" if g["use"] else f"Lowest and highest you used, {g['rows']} rows"
        for c, v in enumerate((g["text"], g["from"], g["to"], g["low"], g["high"],
                               "YES" if g["use"] else "NO", source), 1):
            cell = ws.cell(r, c, v)
            cell.font = font()
            if c < 7:
                cell.fill = INPUT_FILL
            if c in (2, 3):
                cell.number_format = "0.00"
    ws.cell(ws.max_row + 2, 1, "The longest matching text is used, so mb_acx_apexnews wins over apexnews.").font = font()
    for col, w in zip("ABCDEFG", (26, 13, 13, 13, 13, 13, 44)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"


def read_fills(wb):
    ws, out, r = wb[FILLS], [], 5
    while ws.cell(r, 1).value not in (None, ""):
        text, a, b, low, high, use = (ws.cell(r, c).value for c in range(1, 7))
        use = str(use or "NO").strip().upper()
        if use not in ("YES", "NO"):
            raise Stop(f"{FILLS} row {r} ({text}): 'Use it?' must be YES or NO.")
        if not all(isinstance(v, (int, float)) for v in (low, high, a or 0, b or 0)) or not 1 < low <= high:
            raise Stop(f"{FILLS} row {r} ({text}): check the numbers. Type 68 for 68%.")
        out.append({"text": str(text).strip(), "from": a, "to": b, "low": low, "high": high, "use": use == "YES"})
        r += 1
    return out


# ---------- % Supp history ----------

def supp_value(ws, r, col):
    v = ws[f"{col}{r}"].value
    if isinstance(v, str) and v.startswith("="):
        m = re.fullmatch(r"=\(([\d.]+)/N\d+-1\)\*100", v)  # the fixed-eCPM formula below
        pub = (ws[f"L{r}"].value or 0) * (ws[f"M{r}"].value or 0) / 100
        return round((float(m[1]) / pub - 1) * 100, 1) if m and pub else 0
    return v if isinstance(v, (int, float)) else 0


def records(days):
    """Every past row as {date, key, unit, id, req, vals}."""
    out = []
    for d, ws in days:
        for r in data_rows(ws):
            unit = ws.cell(r, 2).value
            ecpm, share = ws.cell(r, 12).value or 0, ws.cell(r, 13).value or 0
            out.append({"date": d, "ecpm": ecpm,
                        "final": ecpm * share / 100 * (1 + supp_value(ws, r, "O") / 100), "key": key(unit), "unit": unit, "id": ws.cell(r, 1).value,
                        "req": ws.cell(r, 3).value or 0, "imp": ws.cell(r, 4).value or 0,
                        "vals": {f: supp_value(ws, r, c) for c, f in SUPP.items()}})
    return out


def times(a, b):
    """How many times bigger one traffic figure is than the other (1 = same)."""
    return max(a, b, 1) / max(min(a, b), 1)


def suggest(unit, req, ecpm, day, past, rules, imp=0):
    """Suggests the three % Supp values from past rows.

    Returns (values, why, status, own rows nearest day first). Requests and impressions reuse values you
    already used on this unit (or, for requests, on the same site). eCPM starts from the unit's usual value
    and is moved only if the final publisher eCPM would leave the range on the eCPM Ranges sheet.
    """
    zero = dict.fromkeys(SUPP.values(), 0)
    rule = rule_for(unit, rules["sites"])
    gap = lambda p: abs((p["date"] - day).days)
    own = sorted((p for p in past if p["key"] == key(unit)), key=gap)
    if rule["suppress"] == "NO":
        return zero, "Rules sheet: % Supp is off for this site.", "same", own
    same_site = [p for p in past if rule_for(p["unit"], rules["sites"])["site"] == rule["site"]]
    if rule["site"].upper() == "DEFAULT":
        same_site = []  # unlisted sites have nothing in common
    if not own:
        if not same_site:
            return zero, "New ad unit: starts at 0. Please review.", "new", own
        near = min(same_site, key=lambda p: (times(p["req"], req), gap(p)))
        v = near["vals"]
        hint = (f"{near['unit']} ({title_for(near['date'])}, {near['req']:,} requests) had "
                f"{v['sreq']:g} / {v['simp']:g} / {v['secpm']:g}")
        if rules["start"] == "SIMILAR":
            return dict(v), f"New ad unit: copied from a similar one. {hint}.", "new", own
        return zero, f"New ad unit: starts at 0. For comparison, {hint}.", "new", own

    last = own[0]
    if times(last["req"], req) <= SIMILAR:
        vals, why = dict(last["vals"]), f"Same as {title_for(last['date'])} (similar traffic)."
    else:
        # traffic changed: use this unit's own closest-traffic day, preferring recent ones slightly
        pick = min(own, key=lambda p: math.log(times(p["req"], req)) + 0.05 * gap(p))
        vals = {"sreq": pick["vals"]["sreq"], "simp": pick["vals"]["simp"], "secpm": last["vals"]["secpm"]}
        why = (f"Traffic changed: {last['req']:,} on {title_for(last['date'])}, now {req:,}. "
               f"Based on {title_for(pick['date'])} ({pick['req']:,}).")
        if times(pick["req"], req) > SIMILAR:
            peers = [p["vals"]["sreq"] for p in same_site if times(p["req"], req) <= SIMILAR]
            if peers:
                count = Counter(peers)
                vals["sreq"] = max(count, key=lambda v: (count[v], v))
                why += f" Requests cut is the site's most common one at this size ({vals['sreq']:g})."
    fill = range_for(unit, ecpm, rules.get("fills", []))
    if fill and fill["use"] and req and imp:
        usual = vals["simp"]
        vals["simp"], got = fit_fill(req, imp, vals["sreq"], usual, fill["low"], fill["high"])
        if vals["simp"] != usual:
            why += (f" Impression: {usual:g}% would give a Pub Fill Rate of {pub_fill(req, imp, vals['sreq'], usual):.0f}%, "
                    f"outside {fill['low']:g}-{fill['high']:g}%, so {vals['simp']:g}% is used.")
        if not fill["low"] <= got <= fill["high"]:
            why += " The fill rate range could not be reached. Please review."
    band = None if rule["fixed"] else range_for(unit, ecpm, rules["ranges"])
    if band:
        usual, pecpm = vals["secpm"], ecpm * rule["share"] / 100
        vals["secpm"], reached = fit_range(usual, pecpm, band)
        if vals["secpm"] != usual or not reached:
            why += (f" eCPM: {usual:g}% would give ${pecpm * (1 + usual / 100):.2f}, outside "
                    f"${band['low']:.2f}-${band['high']:.2f}, so {vals['secpm']:g}% is used.")
        if not reached:
            why += " The range could not be reached. Please review."
    return vals, why, "same" if vals == last["vals"] else "adjusted", own


# ---------- writing a day ----------

def copy_style(src, dst):
    if src.has_style:
        dst._style = copy(src._style)


def compute(r):
    """The sheet's formulas in Python, for the printed summary."""
    fimp = r["imp"] * (1 + (r["simp"] or 0) / 100)
    pecpm = r["ecpm"] * r["share"] / 100
    fpecpm = r["rule"]["fixed"] if r["rule"]["fixed"] else pecpm * (1 + (r["secpm"] or 0) / 100)
    pub = fpecpm / 1000 * fimp
    fee = r["rev"] * r["rule"]["fee"] / 100
    ref = {"FEE": fee, "PUB": pub, "NONE": 0}[r["rule"]["base"]] * r["rule"]["ref"] / 100
    adx = r["rev"] - pub - fee - ref
    return {"pub": pub, "adx": adx, "margin": adx / r["rev"] if r["rev"] else 0}


def row_styles(wb, template):
    """Each ad unit keeps its own colours: {unit: (sheet, row)} from its latest day, plus one row per site."""
    units, sites = {}, {}
    names = [{"site": x[0]} for x in DEFAULT_RULES]
    sheets = [ws for ws in wb.worksheets if title_day_month(ws.title) and ws is not template] + [template]
    for ws in sheets:
        for r in data_rows(ws):
            unit = ws.cell(r, 2).value
            units[key(unit)] = sites[rule_for(unit, names)["site"]] = (ws, r)
    return lambda unit: units.get(key(unit)) or sites.get(rule_for(unit, names)["site"]) or (template, 3)


def write_day(wb, title, rows, template, index, review=True, margin_floor=20):
    """rows need id, unit, req, imp, ecpm, rev, share, rule, sreq, simp, secpm."""
    tpl_rows = data_rows(template)
    tpl_total = tpl_rows[-1] + 1
    style_of = row_styles(wb, template)
    ws = wb.create_sheet(title, index)
    for k, dim in template.column_dimensions.items():
        ws.column_dimensions[k] = copy(dim)
        ws.column_dimensions[k].worksheet = ws
    ws.row_dimensions[1].height = template.row_dimensions[1].height
    for c in range(1, 24):
        ws.cell(1, c, template.cell(1, c).value)
        copy_style(template.cell(1, c), ws.cell(1, c))

    for n, r in enumerate(rows, 2):
        rule = r["rule"]
        safe = r["req"] and r["imp"] and r["rev"]
        ratio = (lambda f: f"={f}") if safe else (lambda f: f"=IFERROR({f},0)")
        ref = {"FEE": f"=T{n}*{rule['ref']}%", "PUB": f"=R{n}*{rule['ref']}%", "NONE": None}[rule["base"]]
        secpm = f"=({rule['fixed']}/N{n}-1)*100" if rule["fixed"] and r["ecpm"] else r["secpm"]
        values = {
            "A": r["id"], "B": r["unit"], "C": r["req"], "D": r["imp"], "F": ratio(f"D{n}/C{n}"),
            "G": r["sreq"], "H": f"=C{n}*(1+G{n}%)", "I": r["simp"], "J": f"=D{n}*(1+I{n}%)",
            "K": ratio(f"J{n}/H{n}"), "L": r["ecpm"], "M": r["share"], "N": f"=L{n}*M{n}%",
            "O": secpm, "P": f"=N{n}*(1+O{n}%)", "Q": r["rev"], "R": f"=(P{n}/1000)*J{n}",
            "S": f"=Q{n}-R{n}", "T": f"=Q{n}*{rule['fee']}%", "U": ref,
            "V": f"=S{n}-T{n}-U{n}", "W": ratio(f"V{n}/Q{n}"),
        }
        style_ws, style_row = style_of(r["unit"])
        for c in range(1, 24):
            cell = ws.cell(n, c, values.get(L(c)))
            copy_style(style_ws.cell(style_row, c), cell)
        if review:
            for col, f in SUPP.items():
                cell = ws[f"{col}{n}"]
                cell.fill = {"new": NEW_UNIT, "adjusted": ADJUSTED}.get(r["status"], REVIEW)
                if r["status"] == "adjusted" and r[f] == r["past"][0]["vals"][f]:
                    cell.fill = REVIEW
                if col == "O" and rule["fixed"]:
                    cell.number_format = "0.0"
                    text = f"Set by formula so the final publisher eCPM is ${rule['fixed']:.2f}."
                else:
                    seen = [f"{title_for(p['date'])}: {p['vals'][f]:g}  ({p['req']:,} requests)" for p in r["past"][:6]]
                    text = r["why"] + ("\nEarlier values:\n" + "\n".join(seen) if seen else "")
                note = Comment(text, "Daily report")
                note.width, note.height = 340, 220
                cell.comment = note

    last = len(rows) + 1
    for c in range(1, 24):
        copy_style(template.cell(tpl_total, c), ws.cell(last + 1, c))
    ws[f"Q{last + 1}"] = f"=SUM(Q2:Q{last})"
    ws[f"V{last + 1}"] = f"=SUM(V2:V{last})"
    ws[f"W{last + 1}"] = f"=V{last + 1}/Q{last + 1}"
    if review:
        ws.conditional_formatting.add(f"W2:W{last}", FormulaRule(formula=[f"$W2<{margin_floor}%"], fill=RED))
    return ws


def reach_margin(r, low, high, ranges):
    """Moves one ad unit into its margin range with the smallest change: "% Supp Impression" first, and
    "% Supp eCPM" (inside its own range) only if that is not enough. Being below the lowest margin is worse
    than being above the highest. Returns (margin before, margin after)."""
    margin = lambda i, e: compute({**r, "simp": i, "secpm": e})["margin"] * 100
    usual = (r["simp"], r["secpm"])
    before = margin(*usual)
    if low <= before <= high:
        return before, before
    band = None if r["rule"]["fixed"] else range_for(r["unit"], r["ecpm"], ranges)
    pecpm = r["ecpm"] * r["share"] / 100
    ecpms = [usual[1]] + [e for e in range(-MAX_CUT, MAX_RAISE + 1, 5)
                          if band and band["low"] - 0.005 <= pecpm * (1 + e / 100) <= band["high"] + 0.005]
    tries = [(i, e) for e in ecpms for i in [usual[0], *range(-MAX_IMP_CUT, MAX_FILL_RAISE + 1, 5)]]

    def cost(t):
        m = margin(*t)
        return (max(low - m, 0), max(m - high, 0), t[1] != usual[1], abs(t[1] - usual[1]), abs(t[0] - usual[0]))

    r["simp"], r["secpm"] = min(tries, key=cost)
    after = margin(r["simp"], r["secpm"])
    r["why"] += (f" Margin would be {before:.1f}%, outside {low:g}-{high:g}%: impression {usual[0]:g} to {r['simp']:g}"
                 + (f", eCPM {usual[1]:g} to {r['secpm']:g}" if r["secpm"] != usual[1] else "") + f", now {after:.1f}%.")
    if r["status"] == "same":
        r["status"] = "adjusted"
    return before, after


def prepare(rows, rules, past, day):
    """Adds rates, IDs and carried-forward % Supp values. Returns warnings."""
    warnings = []
    for r in rows:
        r["rule"] = rule_for(r["unit"], rules["sites"])
        r["share"] = r["rule"]["share"]
        vals, r["why"], r["status"], r["past"] = suggest(r["unit"], r["req"], r["ecpm"], day, past, rules, r["imp"])
        r["new"] = not r["past"]
        if "The range could not be reached" in r["why"]:
            warnings.append(f"{r['unit']}: final publisher eCPM is outside its range (raw eCPM ${r['ecpm']:.2f})")
        if "fill rate range could not" in r["why"]:
            warnings.append(f"{r['unit']}: Pub Fill Rate is outside its range")
        r.update(vals)
        r["id"] = rules["ids"].get(key(r["unit"]), r["id"])
        if r["id"] is None and r["past"]:
            r["id"] = r["past"][0]["id"]
        if r["rule"]["site"].upper() == "DEFAULT":
            warnings.append(f"{r['unit']}: site is not on the Rules sheet, so DEFAULT rates were used")
        if r["id"] is None:
            warnings.append(f"{r['unit']}: no Supp_id")
    for r in rows:
        band = next((m for m in rules.get("margins", ()) if m[0].casefold() in key(r["unit"])), None)
        if band and r["rev"] and r["rule"]["suppress"] != "NO":
            after = reach_margin(r, *band[1:], rules["ranges"])[1]
            if not band[1] <= after <= band[2]:
                warnings.append(f"{r['unit']}: margin is {after:.1f}%, outside {band[1]:g}-{band[2]:g}%")
    by_id = {}
    for r in rows:
        if r["id"] is not None:
            by_id.setdefault(r["id"], []).append(r["unit"])
    warnings += [f"Supp_id {i} is used by: {', '.join(u)}" for i, u in by_id.items() if len(u) > 1]
    return warnings


# ---------- trend ----------

def write_trend(wb, days, rules):
    if "Trend" in wb.sheetnames:
        del wb["Trend"]
    ws = wb.create_sheet("Trend", max(wb.index(d) for _, d in days) + 1)
    font, bold = Font(name="Calibri", size=11), Font(name="Calibri", size=11, bold=True)
    usd, pct, whole = '#,##0.00;-#,##0.00;"-"', "0.0%", '#,##0;-#,##0;"-"'

    def put(r, c, v, fmt=None, b=False, fill=None):
        cell = ws.cell(r, c, v)
        cell.font = bold if b else font
        if fmt:
            cell.number_format = fmt
        if fill:
            cell.fill = fill
        return cell

    def header(r, names):
        for c, h in enumerate(names, 1):
            put(r, c, h, b=True, fill=HEAD).alignment = Alignment(
                wrap_text=True, vertical="center", horizontal="left" if h in ("Day", "Site", "Flag") else "right")

    ws["A1"] = "Daily trend (USD)"
    ws["A1"].font = Font(name="Calibri", bold=True, size=14)
    put(2, 1, "Rebuilt by daily_report.py on every run, so don't edit it here. "
              "Change the flag levels on the Rules sheet.")
    put(3, 1, "The MB/ATS/VTZ fee is 10% for all sites from 24 Dec 2026 (before: 8%, Mykhel 10%), "
              "so margins from that day are about 2 points lower.")
    put(4, 1, "Flag: revenue move"), put(4, 2, "=Rules!$B$4/100", "0%")
    put(5, 1, "Flag: margin below"), put(5, 2, "=Rules!$B$5/100", "0%")

    header(7, ["Day", "Revenue", "Revenue change", "Publisher payout", "Adchronix", "Margin",
               "Requests", "Impressions", "eCPM", "Flag"])
    refs = []
    for r, (d, day) in enumerate(days, 8):
        last = data_rows(day)[-1]
        rng = lambda col, day=day, last=last: f"'{day.title}'!${col}$2:${col}${last}"
        refs.append((day.title, rng))
        put(r, 1, day.title)
        put(r, 2, f"=SUM({rng('Q')})", usd)
        put(r, 3, f"=IF(B{r - 1}=0,0,B{r}/B{r - 1}-1)" if r > 8 else None, "+0.0%;-0.0%;0.0%")
        put(r, 4, f"=SUM({rng('R')})", usd)
        put(r, 5, f"=SUM({rng('V')})", usd)
        put(r, 6, f"=IF(B{r}=0,0,E{r}/B{r})", pct)
        put(r, 7, f"=SUM({rng('C')})", whole)
        put(r, 8, f"=SUM({rng('D')})", whole)
        put(r, 9, f"=IF(H{r}=0,0,B{r}/H{r}*1000)", "0.00")
        move = f'IF(ABS(C{r})>=$B$4,"Revenue move ","")&' if r > 8 else ""
        put(r, 10, f'={move}IF(F{r}<$B$5,"Low margin","")')
    end = 7 + len(days)
    t = end + 1
    put(t, 1, "All days", b=True)
    for c, fmt in ((2, usd), (4, usd), (5, usd), (7, whole), (8, whole)):
        put(t, c, f"=SUM({L(c)}8:{L(c)}{end})", fmt, True)
    put(t, 6, f"=IF(B{t}=0,0,E{t}/B{t})", pct, True)
    put(t, 9, f"=IF(H{t}=0,0,B{t}/H{t}*1000)", "0.00", True)
    if end > 8:
        ws.conditional_formatting.add(f"C9:C{end}", FormulaRule(formula=["ABS($C9)>=$B$4"], fill=RED))
    ws.conditional_formatting.add(f"F8:F{end}", FormulaRule(formula=["$F8<$B$5"], fill=RED))

    sites = [s["site"] for s in rules["sites"] if s["site"].upper() != "DEFAULT"]
    n, lastcol = len(sites), L(len(days) + 1)
    top = {}
    row = t + 3
    for name, src, daycol in (("Revenue", "Q", "B"), ("Publisher payout", "R", "D"), ("Adchronix", "V", "E")):
        note = " (red: moved past the flag level since the previous day)" if name == "Revenue" else ""
        put(row, 1, f"{name} by site{note}", b=True)
        header(row + 1, ["Site"] + [title for title, _ in refs])
        top[name] = row + 2
        for i, site in enumerate(sites):
            r = row + 2 + i
            put(r, 1, site)
            for c, (_, rng) in enumerate(refs, 2):
                put(r, c, f'=SUMIF({rng("B")},"*"&$A{r}&"*",{rng(src)})', usd)
        r = row + 2 + n
        put(r, 1, "Other sites")
        for c in range(2, len(refs) + 2):
            put(r, c, f"=ROUND({daycol}{c + 6}-SUM({L(c)}{row + 2}:{L(c)}{r - 1}),6)", usd)
        row = r + 3
    put(row, 1, "Margin by site (red: below the flag level)", b=True)
    header(row + 1, ["Site"] + [title for title, _ in refs])
    for i, site in enumerate(sites + ["Other sites"]):
        r = row + 2 + i
        put(r, 1, site)
        for c in range(2, len(refs) + 2):
            rev, adx = f"{L(c)}{top['Revenue'] + i}", f"{L(c)}{top['Adchronix'] + i}"
            put(r, c, f'=IF({rev}=0,"",{adx}/{rev})', pct)
    a, b = top["Revenue"], top["Revenue"] + n
    if len(refs) > 1:
        ws.conditional_formatting.add(f"C{a}:{lastcol}{b}", FormulaRule(
            formula=[f"AND(B{a}>0,ABS(C{a}/B{a}-1)>=$B$4)"], fill=RED))
    m = row + 2
    ws.conditional_formatting.add(f"B{m}:{lastcol}{m + n}", FormulaRule(
        formula=[f"AND(ISNUMBER(B{m}),B{m}<$B$5)"], fill=RED))
    ws.column_dimensions["A"].width = 20
    for c in range(2, max(10, len(refs) + 1) + 1):
        ws.column_dimensions[L(c)].width = 13
    ws.column_dimensions["J"].width = 24
    ws.freeze_panes = "B1"


# ---------- running ----------

def save(wb, path):
    wb.calculation.fullCalcOnLoad = True
    tmp = path.with_name(path.stem + "_saving.xlsx")
    wb.save(tmp)
    try:
        os.replace(tmp, path)
    except PermissionError:
        tmp.unlink()
        raise Stop(f"{path.name} is open. Close it in Excel and run again. Nothing was changed.")


def open_settings(wb, today):
    """Reads the settings sheets, first adding any that are missing."""
    if "Rules" not in wb.sheetnames:
        create_rules(wb)
    days = day_sheets(wb, today)
    if wb["Rules"]["A7"].value in (None, ""):
        add_min_revenue(wb["Rules"])
    if wb["Rules"].cell(RULES_TOP - 1, 13).value in (None, ""):
        add_margins(wb["Rules"])
    if FEES not in wb.sheetnames:
        create_fees(wb, days)
    if RANGES not in wb.sheetnames:
        create_ranges(wb, records(days))
    if FILLS not in wb.sheetnames:
        create_fills(wb, records(days))
    if GUIDE not in wb.sheetnames:
        create_guide(wb, days[0][1])
    return {**read_rules(wb), "ranges": read_ranges(wb), "fills": read_fills(wb)}


def find_input(args, today):
    """{date: [files]} to look at, oldest first."""
    if args.export:
        files = [Path(args.export)]
        if not files[0].exists():
            raise Stop(f"{files[0]} was not found.")
    else:
        files = sorted(p for p in INPUT.glob("*") if p.suffix.lower() in (".csv", ".xlsx") and p.name[0] != "~")
        if not files:
            raise Stop(f"The input folder is empty. Put the day's CSV in {INPUT} and run again.")
    found = {}
    for path in files:
        try:
            day = date.fromisoformat(args.date) if args.date and args.export else file_date(path, today)
        except ValueError:
            raise Stop(f"--date must look like 2026-12-25, not '{args.date}'.")
        if day is None:
            raise Stop(f"{path.name} has no Date column and no date in its name. Name it like 25_Dec_Raw_data.csv.")
        found.setdefault(day, []).append(path)
    return dict(sorted(found.items()))


def add_day(wb, day, paths, rules):
    """Adds one day sheet and returns the text to print about it."""
    rows, warnings = read_exports(paths)
    small = [r for r in rows if r["rev"] < rules["min_rev"]]
    rows = [r for r in rows if r["rev"] >= rules["min_rev"]]
    if not rows:
        raise Stop(f"{paths[0].name}: no ad unit has revenue of ${rules['min_rev']} or more (Rules cell B7).")
    title, days = title_for(day), day_sheets(wb, day)
    existing = next((ws for _, ws in days if ws.title == title), None)
    warnings += prepare(rows, rules, records([x for x in days if x[0] < day]), day)
    others = [(d, ws) for d, ws in days if ws is not existing]
    template = max(others, key=lambda x: x[0])[1] if others else existing
    if existing:
        existing.title = "old_day_sheet"
    earlier = [ws for d, ws in others if d < day]
    ws = write_day(wb, title, rows, template, wb.index(earlier[-1]) + 1 if earlier else 0, margin_floor=rules["margin"])
    if existing:
        del wb["old_day_sheet"]
    wb.active = wb.index(ws)
    for s in wb.worksheets:
        s.sheet_view.tabSelected = s is ws

    out = [(r, compute(r)) for r in rows]
    rev, pub, adx = sum(r["rev"] for r in rows), sum(c["pub"] for _, c in out), sum(c["adx"] for _, c in out)
    text = [f"\n=== {title} added from {', '.join(p.name for p in paths)} ===",
            f"{len(rows)} ad units, revenue ${rev:,.2f}, publisher payout ${pub:,.2f}, Adchronix ${adx:,.2f}, "
            f"margin {adx / rev:.1%}"]
    if small:
        text.append(f"Left out {len(small)} small ad units with ${sum(r['rev'] for r in small):,.2f} revenue in total "
                    f"(below ${rules['min_rev']:g} each; Rules cell B7).")
    for head, items in (
            ("Please check", warnings),
            ("New ad units (dark orange cells)", [r["unit"] for r in rows if r["new"]]),
            ("% Supp changed by the script (blue cells)", [f"{r['unit']}: {r['why']}" for r in rows if r["status"] == "adjusted"]),
            (f"Margin below {rules['margin']}%",
             [f"{r['unit']} ({c['margin']:.1%})" for r, c in out if r["rev"] and c["margin"] < rules["margin"] / 100])):
        if items:
            text += [f"\n{head}:"] + [f"  - {i}" for i in items]
    return "\n".join(text)


def run(args):
    book = Path(args.workbook)
    if not book.exists():
        raise Stop(f"{book} was not found.")
    if (book.parent / f"~${book.name}").exists():
        raise Stop(f"{book.name} is open. Close it in Excel and run again. Nothing was changed.")
    today = date.today()
    wb = openpyxl.load_workbook(book)
    if not day_sheets(wb, today):
        raise Stop("The workbook has no day sheets to copy the format from.")
    rules = open_settings(wb, today)
    reports, last = [], today
    if not args.refresh:
        for day, paths in find_input(args, today).items():
            if title_for(day) in wb.sheetnames and not (args.replace and args.export):
                print(f"{title_for(day)}: already in the workbook, left as it is.")
                continue
            reports.append(add_day(wb, day, paths, rules))
            last = max(last, day)
        if not reports:
            print("\nNo new day to add. Nothing was changed.")
            return
    write_trend(wb, day_sheets(wb, last), rules)

    BACKUPS.mkdir(exist_ok=True)
    backup = BACKUPS / f"{book.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    shutil.copy2(book, backup)
    save(wb, book)
    print("\n".join(reports) or "Trend refreshed.")
    print(f"\nSaved {book.name}. The version before this run is backups/{backup.name}")
    if reports:
        print("Please review the blue and dark orange % Supp cells.")


def main():
    p = argparse.ArgumentParser(description="Add a day to DailyReporting.xlsx")
    p.add_argument("export", nargs="?", help="CSV or Excel export (default: every new day in input/)")
    p.add_argument("--date", help="YYYY-MM-DD, only with a file and only if it has no date")
    p.add_argument("--replace", action="store_true", help="overwrite the day if it already exists")
    p.add_argument("--refresh", action="store_true", help="only rebuild the Trend sheet")
    p.add_argument("--workbook", default=WORKBOOK, help=argparse.SUPPRESS)
    try:
        run(p.parse_args())
    except Stop as e:
        sys.exit(f"STOPPED: {e}")


if __name__ == "__main__":
    main()
