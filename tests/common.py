#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Helpers shared by the tests.

The important thing here is `book()`: it builds, in memory, a monthly sheet
with the same shape as the real workbook (letter row, day-number row, quota
column, name column) and paints on it whatever is asked for.  Almost every test
starts by calling it.
"""
import contextlib
import copy
import datetime
import io
import os
import shutil
import sys
import tempfile

import openpyxl
from openpyxl.styles import Font, PatternFill

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# Workbooks frozen for the tests.  The sample Provisional.xlsx at the root is
# the user's to edit, so no test may depend on what it happens to contain.
FIXTURES = os.path.join(ROOT, "tests", "fixtures")
TOUCHUP_BOOK = os.path.join(FIXTURES, "touchup_agosto.xlsx")
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import rota as R            # noqa: E402
import verify as V          # noqa: E402

# --- colours exactly as Excel writes them ------------------------------------
RED = "FFFF0000"
GREEN = "FF00B050"
YELLOW = "FFFFFF00"
BLUE = "FF4472C4"

# --- geometry of the test sheet ----------------------------------------------
LETTER_ROW = 2
DAY_ROW = 3
FIRST_DOCTOR_ROW = 4
COL_DAY_1 = 3                 # col 1 = quota, col 2 = name, col 3 = day 1
WEEK_LETTERS = "LMXJVSD"      # Spanish, like the real workbook


def row(i):
    """Row of doctor number i (0-based)."""
    return FIRST_DOCTOR_ROW + i


def col(d, col1=COL_DAY_1):
    """Column of day d."""
    return col1 + d - 1


def book(sheet="Junio 26", n_days=30, doctors=12, quota=6, col1=COL_DAY_1,
         letters=True, holidays=(), greens=(), blocked=(), ones=(),
         agreed=(), vetoes=(), names=None, wb=None):
    """A synthetic month ready for `Sheet` to read.

    `greens`, `blocked`, `ones`, `agreed` and `vetoes` are lists of pairs
    (doctor index, day).  By default you get June 2026: a 30-day month starting
    on a Monday, with 12 doctors on 6 shifts each: 72 in total, which fit easily
    inside the 2-3 doctors a day coverage.

    The letters follow the real calendar of the month in the sheet name, as
    `Sheet` demands; with no month and year in the name, day 1 is a Monday.
    """
    if wb is None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = sheet
    else:
        ws = wb.create_sheet(sheet)

    when = R.sheet_date(sheet)
    first = datetime.date(when[0], when[1], 1).weekday() if when else 0
    for d in range(1, n_days + 1):
        if letters:
            ws.cell(row=LETTER_ROW, column=col(d, col1)).value = \
                WEEK_LETTERS[(first + d - 1) % 7]
        ws.cell(row=DAY_ROW, column=col(d, col1)).value = d

    for d in holidays:
        ws.cell(row=LETTER_ROW, column=col(d, col1)).fill = \
            PatternFill("solid", fgColor=RED)

    names = names or ["Doctor %02d" % (i + 1) for i in range(doctors)]
    for i, name in enumerate(names):
        if col1 - 2 >= 1:
            ws.cell(row=row(i), column=col1 - 2).value = quota
        if col1 - 1 >= 1:
            ws.cell(row=row(i), column=col1 - 1).value = name

    for i, d in greens:
        ws.cell(row=row(i), column=col(d, col1)).fill = \
            PatternFill("solid", fgColor=GREEN)
    for i, d in blocked:
        ws.cell(row=row(i), column=col(d, col1)).fill = \
            PatternFill("solid", fgColor=YELLOW)
    for i, d in ones:
        ws.cell(row=row(i), column=col(d, col1)).value = 1
    for i, d in agreed:
        c = ws.cell(row=row(i), column=col(d, col1))
        c.value, c.font = 1, Font(color=GREEN)
    for i, d in vetoes:
        c = ws.cell(row=row(i), column=col(d, col1))
        c.value, c.font = 1, Font(color=RED)
    return wb


HEADERS = ("L-M-X", "J", "V", "S-D", "PREFESTIVOS", "FESTIVOS", "TOTAL")


def tables(wb, sheet="Junio 26", so_far=None, this_month=None, n_days=30,
           headers=HEADERS, titles=("ESTE MES", "HASTA AHORA")):
    """Adds the THIS MONTH and SO FAR tables to the right of the days, laid out
    like the sample 'Agosto': headers in the day-number row, titles above them.

    `so_far` and `this_month` are {doctor index: [numbers in the order of
    `headers`]}.  A title of None leaves that table untitled, and False leaves
    the table out.  Returns the first column of each table."""
    ws = wb[sheet]
    first_month = col(n_days) + 2
    first_so_far = first_month + len(headers) + 1
    for first, title, values in ((first_month, titles[0], this_month),
                                 (first_so_far, titles[1], so_far)):
        if title is False:
            continue
        if title:
            ws.cell(row=LETTER_ROW, column=first + 1).value = title
        for k, h in enumerate(headers):
            ws.cell(row=DAY_ROW, column=first + k).value = h
        for i, numbers in (values or {}).items():
            for k, x in enumerate(numbers):
                ws.cell(row=row(i), column=first + k).value = x
    return first_month, first_so_far


def problem(wb, sheet="Junio 26", earlier=(), **kw):
    """(Sheet, Problem) already built, with the history of the sheets given.
    Like main(): with no earlier month, the sheet's own SO FAR table counts."""
    hist, histT, prev, _ = R.build_history(wb, list(earlier))
    h = R.Sheet(wb, sheet)
    start = R.starting_totals(h) if prev is None else None
    if start:
        R.add_history(hist, histT, start)
    return h, R.Problem(h, prev, hist, histT, **kw)


def solve(pr, seed=1, restarts=2, iterations=60000):
    """The rota, or AssertionError if it does not come out.  Checks the hard
    rules on the way through."""
    days, _, _ = R.solve(pr, seed, restarts, iterations, verbose=False)
    assert days is not None, "no rota came out"
    bad = R.verify(pr, days)
    assert not bad, bad
    return days


@contextlib.contextmanager
def saved(wb, name="month.xlsx"):
    """Saves the workbook in a temporary directory and yields the path."""
    tmp = tempfile.mkdtemp()
    try:
        path = os.path.join(tmp, name)
        wb.save(path)
        yield path
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


@contextlib.contextmanager
def quiet():
    """Swallows whatever is printed and gives it back as text."""
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        yield buf


# `rota.py` keeps its settings in module-level variables and `main()` changes
# them while reading Options.txt.  A test that calls `main()` has to put them
# back or it contaminates the ones that follow.
_SETTINGS = ("SEED", "MIN_PER_DAY", "MAX_PER_DAY",
             "IDEAL_GAP", "RELAX_GAP", "GREEN_BONUS",
             "COVERAGE_BY_BLOCK", "MANUAL_HOLIDAYS", "LAST_DAY_IS_PRE_HOLIDAY",
             "DEFAULT_YEAR", "ITERATIONS", "RESTARTS")


@contextlib.contextmanager
def settings_restored():
    before = dict((k, copy.deepcopy(getattr(R, k))) for k in _SETTINGS)
    try:
        yield
    finally:
        for k, v in before.items():
            setattr(R, k, v)


def audit(path, sheet="Junio 26", gap=3, minimum=2, maximum=3):
    """Runs verify.py on a file.  Returns (exit code, text)."""
    with quiet() as buf:
        code = V.main(path, sheet, minimum=minimum, maximum=maximum, gap=gap)
    return code, buf.getvalue()
