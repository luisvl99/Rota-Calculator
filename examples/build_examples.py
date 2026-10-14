#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Rebuilds every example from nothing:

    python examples/build_examples.py

For each folder it writes the input workbook and Options.txt, runs rota.py on
them exactly as a user would (from inside the folder), audits the result with
verify.py, and draws before.png and after.png with tools/render_sheet.py.  It
also draws examples/legend.png, for 04-history the October sheet
(history.png) and the two pictures of tools/draw_history.py (fairness.png,
boundary.png), and docs/social-preview.png from example 01
(tools/social_preview.py).  The README.md of each folder is written by
hand and is not touched -- but every line quoted in one of its ```text blocks
is checked against that example's report, so the prose cannot drift away from
what the program really prints.

The output is byte-for-byte reproducible: the solver is seeded, and the
timestamps inside the .xlsx files are frozen.  A rebuild that changes nothing
leaves `git status` clean.  The output workbook is kept as
'Rota - <MONTH> (expected).xlsx', a name rota.py never writes, so that running
an example by hand does not rewrite it.

Needs matplotlib for the pictures (development only; rota.py does not).  The
versions are pinned in examples/requirements.txt: with others the pictures can
come out a few bytes different, and the CI check that the committed examples
are up to date would fail.
All the names are made up.
"""
import calendar
import datetime
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

# openpyxl writes slightly different XML when lxml happens to be installed.
# Turned off here, and in the rota.py and verify.py it runs (they inherit the
# environment), so the bytes do not depend on what else is on the machine.
os.environ["OPENPYXL_LXML"] = "False"

import openpyxl                         # noqa: E402
from openpyxl.styles import Font, PatternFill  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(ROOT, "tools"))

import draw_history                     # noqa: E402
import render_sheet                     # noqa: E402
import social_preview                   # noqa: E402

# --- colours (the same ones tools/render_sheet.py uses for the legend) -------
RED = "FFFF0000"           # holiday (fill, weekday row) / veto (font of a 1)
GREEN = "FF00B050"         # preference (fill) / agreed shift (font of a 1)
VACATION = "FFFFFF00"      # any colour except green = cannot work
COURSE = "FFB4A7D6"
DAY_OFF = "FFF4B183"

# --- geometry: the same shape as book() in tests/common.py -------------------
TITLE_ROW = 1
LETTER_ROW = 2
DAY_ROW = 3
FIRST_ROW = 4
QUOTA_COL = 1
NAME_COL = 2
COL_DAY_1 = 3
LETTERS = ["Mo", "Tu", "We", "Th", "Fr", "Sa", "Su"]

PEOPLE = ["Alba Moreno", "Bruno Silva", "Carla Nieto", "Dario Vidal",
          "Elena Ortiz", "Fabio Rossi", "Gala Ibarra", "Hugo Lenz",
          "Irene Paz", "Jon Arana"]

FROZEN = (2026, 1, 1, 0, 0, 0)          # every timestamp inside the .xlsx


def month(path, sheet, year, mon, quotas, holidays=(), cannot=(), greens=(),
          agreed=()):
    """A one-sheet workbook laid out like the real one.

    quotas   : {name: shifts owed}, in row order
    holidays : days whose weekday cell is filled red
    cannot   : (name, first day, last day, colour) -- painted, cannot work
    greens   : (name, day) -- painted green, would like to work
    agreed   : (name, day) -- a 1 in green font, arranged by hand
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    fill_month(ws, year, mon, quotas, holidays, cannot, greens, agreed)
    wb.save(path)
    freeze(path)


def fill_month(ws, year, mon, quotas, holidays=(), cannot=(), greens=(),
               agreed=()):
    """Lays one month out on an empty sheet.  Same arguments as month()."""
    n_days = calendar.monthrange(year, mon)[1]
    col = dict((d, COL_DAY_1 + d - 1) for d in range(1, n_days + 1))
    row = dict((n, FIRST_ROW + i) for i, n in enumerate(quotas))

    ws.cell(row=TITLE_ROW, column=NAME_COL).value = \
        "On-call rota, %s %d" % (calendar.month_name[mon], year)
    ws.cell(row=DAY_ROW, column=QUOTA_COL).value = "Shifts"
    ws.cell(row=DAY_ROW, column=NAME_COL).value = "Name"
    for d in col:
        ws.cell(row=LETTER_ROW, column=col[d]).value = \
            LETTERS[datetime.date(year, mon, d).weekday()]
        ws.cell(row=DAY_ROW, column=col[d]).value = d
    for d in holidays:
        ws.cell(row=LETTER_ROW, column=col[d]).fill = \
            PatternFill("solid", fgColor=RED)
    for n, q in quotas.items():
        ws.cell(row=row[n], column=QUOTA_COL).value = q
        ws.cell(row=row[n], column=NAME_COL).value = n
    for n, d0, d1, colour in cannot:
        for d in range(d0, d1 + 1):
            ws.cell(row=row[n], column=col[d]).fill = \
                PatternFill("solid", fgColor=colour)
    for n, d in greens:
        ws.cell(row=row[n], column=col[d]).fill = \
            PatternFill("solid", fgColor=GREEN)
    for n, d in agreed:
        c = ws.cell(row=row[n], column=col[d])
        c.value, c.font = 1, Font(color=GREEN)


def freeze(path):
    """Pins every timestamp inside an .xlsx (zip entry dates and the
    created/modified properties), and the zip fields that record the
    operating system and file permissions, so the same workbook gives the same
    bytes whatever the operating system."""
    with zipfile.ZipFile(path) as z:
        parts = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in parts:
            if info.filename == "docProps/core.xml":
                data = re.sub(rb"(<dcterms:(?:created|modified)[^>]*>)[^<]*",
                              rb"\g<1>2026-01-01T00:00:00Z", data)
            zi = zipfile.ZipInfo(info.filename, FROZEN)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.create_system = 0                # "made on MS-DOS", on any OS
            zi.external_attr = 0o600 << 16      # openpyxl's usual value
            z.writestr(zi, data)


def options(folder, sheet):
    """A short Options.txt.  The full one, with every value explained, is the
    Options.txt at the top of the repository.  BOM and CRLF, like that one,
    because it is Notepad that opens it."""
    with open(os.path.join(folder, "Options.txt"), "w", encoding="utf-8-sig",
              newline="\r\n") as f:
        f.write("# Options for this example.  Every value is explained in the "
                "Options.txt at the\n# top of the repository.\n\n")
        f.write("MONTH = %s\n" % sheet)
        f.write("EXCEL FILE = Rota.xlsx\n")
        f.write("VARIANT = 1\n")
        f.write("DOCTORS ON WEEKENDS AND HOLIDAYS = 3\n")
        f.write("DOCTORS ON WEEKDAYS = AUTOMATIC\n")
        f.write("PREFERENCE WEIGHT = NORMAL\n")
        f.write("KEEP EXISTING ONES = YES\n")
        f.write("MINIMUM GAP BETWEEN SHIFTS = AUTOMATIC\n")
        f.write("QUALITY = NORMAL\n")


def output_of(sheet):
    return "Rota - %s.xlsx" % sheet.upper()


def expected_of(sheet):
    """The name the output is committed under.  rota.py never writes it, so
    running an example by hand adds output_of(sheet), which .gitignore
    ignores, and leaves the committed copy alone.  Under rota.py's own name it
    was rewritten with new timestamps inside the zip, and a fresh clone showed
    it as modified after the quick start."""
    return "Rota - %s (expected).xlsx" % sheet.upper()


def keep_output(folder, sheet):
    """Freezes what rota.py wrote and moves it to expected_of(sheet)."""
    out = os.path.join(folder, output_of(sheet))
    freeze(out)
    kept = os.path.join(folder, expected_of(sheet))
    os.replace(out, kept)
    return kept


def report_of(sheet):
    return "Report %s.txt" % sheet


def clean(folder):
    """Removes whatever a previous build left, so that rota.py does not set an
    old report aside as '(previous ...)' when touching up."""
    os.makedirs(folder, exist_ok=True)
    for f in os.listdir(folder):
        if f != "README.md":
            os.remove(os.path.join(folder, f))


def run(args, cwd):
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    p = subprocess.run([sys.executable] + args, cwd=cwd, env=env,
                       stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    out = p.stdout.decode("utf-8", "replace")
    if p.returncode:
        print(out)
        sys.exit("*** '%s' failed in %s" % (" ".join(args), cwd))
    return out


def solve_and_draw(folder, sheet, title_before, title_after,
                   outline_changes=False):
    """rota.py, then verify.py, then the two pictures.  `outline_changes`
    draws a box round every cell whose 1 came or went."""
    run([os.path.join(ROOT, "rota.py")], folder)
    before = os.path.join(folder, "Rota.xlsx")
    after = keep_output(folder, sheet)
    print("  %s: %s" % (os.path.basename(folder),
                        run([os.path.join(ROOT, "verify.py"), after, sheet],
                            folder).strip().splitlines()[-1].strip()))
    changed = sorted(ones(before, sheet) ^ ones(after, sheet)) \
        if outline_changes else ()
    render_sheet.render(before, sheet, os.path.join(folder, "before.png"),
                        title=title_before, highlight=changed)
    render_sheet.render(after, sheet, os.path.join(folder, "after.png"),
                        title=title_after, highlight=changed)


def check_quotes(folder, sheet):
    """Every line inside a ```text block of the README must appear, verbatim,
    in the report.  Keeps the hand-written README honest after a rebuild."""
    readme = os.path.join(folder, "README.md")
    if not os.path.exists(readme):
        return
    with open(readme, encoding="utf-8") as f:
        blocks = re.findall(r"```text\n(.*?)```", f.read(), re.S)
    with open(os.path.join(folder, report_of(sheet)), encoding="utf-8-sig") as f:
        report = f.read()
    stale = [l for b in blocks for l in b.splitlines()
             if l.strip() and l.rstrip() not in report]
    if stale:
        sys.exit("*** %s quotes lines that are no longer in its report:\n%s"
                 % (readme, "\n".join(stale)))


def ones(path, sheet):
    """{(row, column)} of every 1 in the sheet."""
    ws = openpyxl.load_workbook(path)[sheet]
    return {(c.row, c.column) for r in ws.iter_rows() for c in r
            if c.value == 1}


# =============================================================================
# THE EXAMPLES
# =============================================================================

def example_01():
    """A plain month: quotas, names and a few weeks of absences."""
    folder = os.path.join(HERE, "01-basic")
    sheet = "November 26"
    clean(folder)
    month(os.path.join(folder, "Rota.xlsx"), sheet, 2026, 11,
          quotas=dict(zip(PEOPLE, [7, 8, 7, 6, 8, 8, 7, 8, 6, 7])),
          cannot=[("Alba Moreno", 9, 15, VACATION),
                  ("Dario Vidal", 23, 30, VACATION),
                  ("Elena Ortiz", 4, 5, COURSE),
                  ("Gala Ibarra", 20, 20, DAY_OFF),
                  ("Irene Paz", 1, 8, VACATION),
                  ("Jon Arana", 17, 18, COURSE)])
    options(folder, sheet)
    solve_and_draw(folder, sheet,
                   "Before: what you fill in (Rota.xlsx)",
                   "After: what rota.py writes (%s)" % output_of(sheet))
    check_quotes(folder, sheet)
    return folder, sheet


def example_02():
    """A public holiday, green preferences and one agreed shift."""
    folder = os.path.join(HERE, "02-holidays-and-preferences")
    sheet = "December 26"
    clean(folder)
    month(os.path.join(folder, "Rota.xlsx"), sheet, 2026, 12,
          quotas=dict(zip(PEOPLE, [6, 8, 8, 7, 8, 8, 8, 8, 7, 7])),
          holidays=[25],
          cannot=[("Alba Moreno", 21, 31, VACATION),
                  ("Dario Vidal", 1, 6, VACATION),
                  ("Irene Paz", 14, 16, COURSE),
                  ("Jon Arana", 26, 31, VACATION)],
          greens=[("Bruno Silva", 24), ("Carla Nieto", 5), ("Carla Nieto", 6),
                  ("Elena Ortiz", 1), ("Elena Ortiz", 2), ("Fabio Rossi", 31),
                  ("Hugo Lenz", 12), ("Hugo Lenz", 19)],
          agreed=[("Gala Ibarra", 25)])
    options(folder, sheet)
    solve_and_draw(folder, sheet,
                   "Before: a red holiday, green wishes, one agreed shift",
                   "After: %s" % output_of(sheet))
    check_quotes(folder, sheet)


# The shift that, in example 03, somebody can no longer do.  It has to be a 1
# in the rota of example 01; the build stops and says so if it is not.
VETO = ("Carla Nieto", 18)


def example_03(solved_folder, sheet):
    """The month of example 01, already solved, with one 1 turned red."""
    folder = os.path.join(HERE, "03-touch-up")
    clean(folder)
    src = os.path.join(solved_folder, expected_of(sheet))
    dst = os.path.join(folder, "Rota.xlsx")
    wb = openpyxl.load_workbook(src)
    ws = wb[sheet]
    r = FIRST_ROW + PEOPLE.index(VETO[0])
    c = ws.cell(row=r, column=COL_DAY_1 + VETO[1] - 1)
    if c.value != 1:
        sys.exit("*** %s has no shift on day %d in example 01 any more.  Pick "
                 "another day for VETO and update 03-touch-up/README.md."
                 % VETO)
    c.font = Font(color=RED)
    wb.save(dst)
    freeze(dst)
    options(folder, sheet)
    solve_and_draw(folder, sheet,
                   "Before: %s can no longer do day %d (the red 1)" % VETO,
                   "After: the fewest changes, marked in blue",
                   outline_changes=True)
    check_quotes(folder, sheet)


# Example 04: the three people who, in October, could not work any weekend.
WEEKEND_COURSE = ("Hugo Lenz", "Irene Paz", "Jon Arana")


def weekend_shifts(path, sheet):
    """{name: weekend shifts} in one sheet of a workbook."""
    ones, s = draw_history.shifts(path, sheet)
    return {n: draw_history.weekend_count(d, s) for n, d in ones.items()}


def example_04():
    """Two months in one workbook.  In October three people could not work a
    single weekend; November, made with October as history, makes it up to
    them.  The same November made on its own is drawn next to it."""
    folder = os.path.join(HERE, "04-history")
    clean(folder)
    earlier, sheet = "October 26", "November 26"
    october = dict(quotas=dict(zip(PEOPLE, [8, 8, 7, 8, 7, 8, 8, 7, 8, 7])),
                   cannot=[(n, d, d, COURSE) for n in WEEKEND_COURSE
                           for d in range(1, 32)
                           if datetime.date(2026, 10, d).weekday() >= 5]
                   + [("Bruno Silva", 12, 16, VACATION)])
    november = dict(quotas=dict(zip(PEOPLE, [7, 8, 7, 6, 8, 8, 7, 8, 6, 7])),
                    cannot=[("Carla Nieto", 9, 13, VACATION),
                            ("Fabio Rossi", 23, 27, DAY_OFF)])

    tmp = tempfile.mkdtemp()
    try:
        # October, solved by rota.py like any other month: the history.
        month(os.path.join(tmp, "Rota.xlsx"), earlier, 2026, 10, **october)
        options(tmp, earlier)
        run([os.path.join(ROOT, "rota.py")], tmp)
        wb = openpyxl.load_workbook(os.path.join(tmp, output_of(earlier)))
        fill_month(wb.create_sheet(sheet), 2026, 11, **november)
        wb.save(os.path.join(folder, "Rota.xlsx"))
        freeze(os.path.join(folder, "Rota.xlsx"))

        # The same November on its own, with no October before it.  Only for
        # the comparison in fairness.png; it is not kept.
        alone_dir = os.path.join(tmp, "alone")
        os.makedirs(alone_dir)
        month(os.path.join(alone_dir, "Rota.xlsx"), sheet, 2026, 11,
              **november)
        options(alone_dir, sheet)
        run([os.path.join(ROOT, "rota.py")], alone_dir)
        alone = weekend_shifts(os.path.join(alone_dir, output_of(sheet)),
                               sheet)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    options(folder, sheet)
    run([os.path.join(ROOT, "rota.py")], folder)
    after = keep_output(folder, sheet)
    print("  %s: %s" % (os.path.basename(folder),
                        run([os.path.join(ROOT, "verify.py"), after, sheet],
                            folder).strip().splitlines()[-1].strip()))

    # fairness.png: the fair share is worked out the way rota.py does it --
    # each person's total shifts times the fraction of all shifts that fall
    # on a weekend.
    before = weekend_shifts(after, earlier)
    remembered = weekend_shifts(after, sheet)
    t_ones, _ = draw_history.shifts(after, earlier)
    n_ones, _ = draw_history.shifts(after, sheet)
    total = dict((n, len(t_ones[n]) + len(n_ones[n])) for n in PEOPLE)
    p = float(sum(before.values()) + sum(remembered.values())) / \
        sum(total.values())
    share = dict((n, total[n] * p) for n in PEOPLE)
    draw_history.fairness_chart(PEOPLE, before, alone, remembered, share,
                                os.path.join(folder, "fairness.png"),
                                "October", "November")
    draw_history.boundary(after, earlier, sheet,
                          os.path.join(folder, "boundary.png"))
    render_sheet.render(after, earlier, os.path.join(folder, "history.png"),
                        title="The history: October, already worked (sheet "
                              "'%s')" % earlier)
    render_sheet.render(after, sheet, os.path.join(folder, "after.png"),
                        title="November, made by rota.py with October as "
                              "history")
    check_quotes(folder, sheet)


def main():
    folder, sheet = example_01()
    example_02()
    example_03(folder, sheet)
    example_04()
    render_sheet.draw_legend(os.path.join(HERE, "legend.png"))
    social_preview.draw()
    print("All examples rebuilt.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
