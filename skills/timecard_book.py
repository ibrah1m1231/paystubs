#!/usr/bin/env python3
"""Add one week's time cards to a running time-cards workbook.

Takes the per-employee time-card workbook that generate_timecards.py makes
(one sheet per employee) and adds it to a running workbook as ONE tab named
after the week (e.g. "11.02-11.08"), laid out as a timecard report: for each
employee a Pay Period / Employee header, one row per day (Date, IN, OUT, Work
Time, Daily Total, Note) and a Total Hours row, stacked top to bottom.

The running workbook is never replaced: pass the existing one with --book and
the new week is added as another tab. Tabs are kept newest week first. Running
the same week again replaces that week's tab instead of adding a duplicate.

Usage:
    python3 timecard_book.py --cards week-timecards.xlsx --out "W2 Time Cards.xlsx" \
        [--book "W2 Time Cards.xlsx"]

Prints one JSON line at the end: {"tab": ..., "replaced": ..., "tabs": [...]}.
"""
import argparse
import datetime
import json
import re
import sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font, Side

GAP_ROWS = 2  # blank rows between two employees' blocks
WEEK_RE = re.compile(r"Week of:\s*(\d{1,2})/(\d{1,2})/(\d{4})")
PERIOD_RE = re.compile(r"^\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*-\s*\d{1,2}/\d{1,2}/\d{4}\s*$")
DAY_ABBR = ["MON", "TUE", "WED", "THU", "FRI", "SAT", "SUN"]
WIDTHS = {"A": 13, "B": 12, "C": 11, "D": 22, "E": 11, "F": 12, "G": 14}


def week_of(ws, max_row=None):
    """Week start of a tab -> date (or None). Understands both the report
    layout ('Pay Period' row) and the older styled cards ('Week of: ...')."""
    for row in ws.iter_rows(max_row=max_row or ws.max_row, max_col=8):
        for c in row:
            if not isinstance(c.value, str):
                continue
            m = WEEK_RE.search(c.value) or PERIOD_RE.match(c.value)
            if m:
                mo, d, y = map(int, m.groups())
                try:
                    return datetime.date(y, mo, d)
                except ValueError:
                    return None
    return None


def tab_name(start):
    end = start + datetime.timedelta(days=6)
    return f"{start.month:02d}.{start.day:02d}-{end.month:02d}.{end.day:02d}"


def mdy(d):
    return f"{d.month:02d}/{d.day:02d}/{d.year}"


def clock12(hm):
    """'17:57' -> '05:57 PM' (wraps past midnight: '24:06' -> '12:06 AM')."""
    h, m = map(int, hm.split(":"))
    h %= 24
    return f"{(h % 12) or 12:02d}:{m:02d} {'AM' if h < 12 else 'PM'}"


def dur(hm):
    """'5:50' -> '05:50'; totals keep all their hours ('55:18')."""
    h, m = hm.split(":")
    return f"{int(h):02d}:{int(m):02d}"


def read_card(ws, start):
    """One employee sheet made by generate_timecards.py -> dict."""
    name = None
    for row in ws.iter_rows(max_row=3, max_col=6):
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("Employee:"):
                name = c.value.split(":", 1)[1].strip()
    days, total = [], None
    for row in ws.iter_rows(min_row=1, max_col=6, values_only=True):
        label = row[0]
        if isinstance(label, str) and label.strip().upper() == "TOTAL HOURS":
            total = row[4]
        elif isinstance(label, str) and label[:3].upper() in DAY_ABBR and len(days) < 7:
            cin, cout, hrs = row[2], row[3], row[4]
            work = cin not in (None, "", "OFF") and isinstance(hrs, str) and ":" in hrs
            days.append((cin, cout, hrs) if work else None)
    return {"name": name or ws.title, "days": days, "total": total}


def write_block(ws, r, card, start):
    """Write one employee in the report layout starting at row r; return the
    next free row."""
    end = start + datetime.timedelta(days=6) if start else None
    bold = Font(bold=True)
    ws.cell(row=r, column=1, value="Pay Period").font = bold
    ws.cell(row=r, column=4, value=f"{mdy(start)}-{mdy(end)}" if start else "")
    r += 1
    ws.cell(row=r, column=1, value="Employee").font = bold
    ws.cell(row=r, column=4, value=card["name"]).font = bold
    r += 1
    for col, h in ((1, "Date"), (3, "IN"), (4, "OUT"), (5, "Work Time"),
                   (6, "Daily Total"), (7, "Note")):
        c = ws.cell(row=r, column=col, value=h)
        c.font = bold
        c.border = Border(bottom=Side(style="thin"))
    for col in (2,):
        ws.cell(row=r, column=col).border = Border(bottom=Side(style="thin"))
    r += 1
    for i in range(7):
        ws.cell(row=r, column=1, value=DAY_ABBR[i])
        if start:
            ws.cell(row=r, column=2, value=mdy(start + datetime.timedelta(days=i)))
        day = card["days"][i] if i < len(card["days"]) else None
        if day:
            cin, cout, hrs = day
            ws.cell(row=r, column=3, value=clock12(cin))
            ws.cell(row=r, column=4, value=clock12(cout))
            ws.cell(row=r, column=5, value=dur(hrs))
            ws.cell(row=r, column=6, value=dur(hrs))
        r += 1
    ws.cell(row=r, column=1, value="Total Hours").font = bold
    if card["total"]:
        ws.cell(row=r, column=6, value=dur(str(card["total"]))).font = bold
    for col in range(1, 8):
        c = ws.cell(row=r, column=col)
        c.border = Border(top=Side(style="thin"))
    return r + 1 + GAP_ROWS


def build_week_tab(cards_path, book):
    cards = load_workbook(cards_path)
    sheets = [ws for ws in cards.worksheets if ws.title != "Staff Schedule"]
    if not sheets:
        raise SystemExit("The time cards workbook has no employee sheets.")
    start = week_of(sheets[0], 3)
    name = tab_name(start) if start else datetime.date.today().strftime("%m.%d.%Y")

    # Same week already in the book -> replace it in place. Same name but a
    # different year -> keep both, add the year to the new tab's name.
    index, replaced = None, False
    if name in book.sheetnames:
        old = book[name]
        if start is None or week_of(old) in (None, start):
            index = book.sheetnames.index(name)
            book.remove(old)
            replaced = True
        else:
            name = f"{name} {start.year}"
            if name in book.sheetnames:
                index = book.sheetnames.index(name)
                book.remove(book[name])
                replaced = True
    if index is None:
        # newest week first: put it before the first tab with an older week
        index = len(book.sheetnames)
        if start:
            for i, ws in enumerate(book.worksheets):
                d = week_of(ws)
                if d and d < start:
                    index = i
                    break

    ws = book.create_sheet(title=name[:31], index=index)
    for col, w in WIDTHS.items():
        ws.column_dimensions[col].width = w
    ws.cell(row=1, column=5, value="Timecard Report").font = Font(bold=True, size=13)
    r = 2
    names = []
    for src in sheets:
        card = read_card(src, start)
        names.append(card["name"])
        r = write_block(ws, r, card, start)

    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:G{max(1, r - 1 - GAP_ROWS)}"

    for other in book.worksheets:
        other.sheet_view.tabSelected = False
    ws.sheet_view.tabSelected = True
    book.active = book.sheetnames.index(ws.title)
    return ws.title, replaced, names


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--cards", required=True, help="this week's per-employee time cards .xlsx")
    ap.add_argument("--book", help="the running time cards workbook to add to (optional)")
    ap.add_argument("--out", required=True, help="where to save the updated workbook")
    a = ap.parse_args()

    if a.book:
        try:
            book = load_workbook(a.book)
        except Exception as e:
            print(f"Couldn't open the time cards workbook you gave: {e}", file=sys.stderr)
            sys.exit(1)
    else:
        book = Workbook()
        book.remove(book.active)

    tab, replaced, emps = build_week_tab(a.cards, book)
    book.save(a.out)
    print(f"{'Replaced' if replaced else 'Added'} tab {tab} with {len(emps)} time cards: "
          + ", ".join(emps))
    print(json.dumps({"tab": tab, "replaced": replaced, "employees": emps,
                      "tabs": book.sheetnames}))


if __name__ == "__main__":
    main()
