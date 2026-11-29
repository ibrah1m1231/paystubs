#!/usr/bin/env python3
"""Add one week's time cards to a running time-cards workbook.

Takes the per-employee time-card workbook that generate_timecards.py makes
(one sheet per employee) and adds it to a running workbook as ONE tab named
after the week (e.g. "11.02-11.08"), with every employee's card stacked top
to bottom and a page break between cards so each prints on its own page.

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
from copy import copy

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.pagebreak import Break

GAP_ROWS = 2  # blank rows between two employees' cards
WEEK_RE = re.compile(r"Week of:\s*(\d{1,2})/(\d{1,2})/(\d{4})")


def week_of(ws, max_row=None):
    """Find the first 'Week of: MM/DD/YYYY' in a sheet -> date (or None)."""
    for row in ws.iter_rows(max_row=max_row or ws.max_row, max_col=8):
        for c in row:
            if isinstance(c.value, str):
                m = WEEK_RE.search(c.value)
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


def card_height(ws):
    last = 0
    for row in ws.iter_rows():
        for c in row:
            if c.value not in (None, ""):
                last = max(last, c.row)
    return last


def copy_card(src, dst, row_off):
    """Copy every value, style, merge and row height from src into dst,
    shifted down by row_off rows. Returns the last row written in dst."""
    last = 0
    for row in src.iter_rows():
        for c in row:
            if c.value is None and not c.has_style:
                continue
            if type(c).__name__ == "MergedCell":
                continue
            d = dst.cell(row=c.row + row_off, column=c.column)
            d.value = c.value
            if c.has_style:
                d.font = copy(c.font)
                d.fill = copy(c.fill)
                d.border = copy(c.border)
                d.alignment = copy(c.alignment)
                d.number_format = c.number_format
                d.protection = copy(c.protection)
            if c.value not in (None, ""):
                last = max(last, c.row + row_off)
    for mr in src.merged_cells.ranges:
        # keep the borders/fills of the cells inside the merge
        for r in range(mr.min_row, mr.max_row + 1):
            for col in range(mr.min_col, mr.max_col + 1):
                s = src.cell(row=r, column=col)
                if s.has_style and (r, col) != (mr.min_row, mr.min_col):
                    d = dst.cell(row=r + row_off, column=col)
                    d.border = copy(s.border)
                    d.fill = copy(s.fill)
        dst.merge_cells(start_row=mr.min_row + row_off, start_column=mr.min_col,
                        end_row=mr.max_row + row_off, end_column=mr.max_col)
    for r, dim in src.row_dimensions.items():
        if dim.height:
            dst.row_dimensions[r + row_off].height = dim.height
    return last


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
        if start is None or week_of(old, 3) in (None, start):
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
                d = week_of(ws, 3)
                if d and d < start:
                    index = i
                    break

    ws = book.create_sheet(title=name[:31], index=index)
    for col, dim in sheets[0].column_dimensions.items():
        if dim.width:
            ws.column_dimensions[col].width = dim.width

    row_off, last = 0, 0
    for n, src in enumerate(sheets):
        last = copy_card(src, ws, row_off)
        if n < len(sheets) - 1:
            ws.row_breaks.append(Break(id=last))
        row_off = last + GAP_ROWS

    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:F{last}"

    for other in book.worksheets:
        other.sheet_view.tabSelected = False
    ws.sheet_view.tabSelected = True
    book.active = book.sheetnames.index(ws.title)
    return ws.title, replaced, [s.title for s in sheets]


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
