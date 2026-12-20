#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
verify.py -- INDEPENDENT auditor of a finished rota.

Reads the workbook again from scratch, using NOTHING from the generator, and
checks the constraints one by one.  It is there to audit the result even if the
generator had a bug, and to review a rota that has been touched up by hand.

    python verify.py "Provisional - AGOSTO.xlsx" Agosto
    python verify.py "Provisional - AGOSTO.xlsx" Agosto 2     # relaxed month
    python verify.py "Provisional - AGOSTO.xlsx" Agosto 3 --min 2 --max 3

The third argument is the gap that is demanded (3 by default).  If the
generator had to relax it, pass the same number it printed on screen here; if
you do not, the shifts it deliberately squeezed will come out as failures.

WHY THIS FILE SHARES NO CODE WITH rota.py
-----------------------------------------
All of its value lies in having been written separately: if it imported the
generator's functions it would inherit the same assumptions and stop being a
second opinion.  That is why it resolves the colours, locates the grid and
counts the shifts with its own implementation, however similar it looks.  If
both ever have to be changed, change them separately and on purpose.
"""
import sys
import colorsys

try:
    import openpyxl
except ImportError:
    sys.exit("openpyxl is missing.  Install it with:  pip install openpyxl")

try:
    if sys.platform == "win32":
        import ctypes
        ctypes.windll.kernel32.SetConsoleOutputCP(65001)
except Exception:
    pass
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

THEME = {0: "FFFFFF", 1: "000000", 2: "E7E6E6", 3: "44546A", 4: "4472C4",
         5: "ED7D31", 6: "A5A5A5", 7: "FFC000", 8: "5B9BD5", 9: "70AD47",
         10: "0563C1", 11: "954F72"}

# Labels that close the list of doctors (the totals rows at the foot).  The
# Spanish ones are what the real workbook says.  Only the first word of the
# label counts, and it has to be the WHOLE word: "TOTAL GUARDIAS MES" closes the
# list, a doctor called "Sumner, John" does not.
CLOSERS = {"TOTAL", "TOTALES", "DEBERÍA", "DEBERIA", "SUMA", "SUGERENCIA",
           "SUGERENCIAS", "SHOULD", "SUM", "SUGGESTION", "SUGGESTIONS"}
SHOULD_LABELS = {"DEBERÍA", "DEBERIA", "SHOULD"}
# Words that title the column with each doctor's number of shifts, such as
# "Nº preferencia".  A whole word has to be one of them: PREFESTIVOS is not.
QUOTA_WORDS = {"TURNOS", "NUMERO", "NÚMERO", "PREFERENCIA", "PREFERENCIAS",
               "SHIFTS"}

NORMAL_GAP = 3


# ---------------------------------------------------------------------------
# Colours
# ---------------------------------------------------------------------------

def _tint(components, t):
    if not t:
        return tuple(components)
    out = []
    for x in components:
        x /= 255.0
        x = x * (1 + t) if t < 0 else x * (1 - t) + t
        out.append(max(0, min(255, int(round(x * 255)))))
    return tuple(out)


def rgb(cell):
    """RGB of the cell's FILL, or None if it has none.

    Excel stores the colour in three ways and all three have to be resolved.
    The 'indexed' case was missing, so a cell painted with the old palette read
    as having no colour: the auditor took it as free and missed exactly the kind
    of violation it is there to catch.
    """
    f = cell.fill
    if f is None or f.patternType is None:
        return None
    fg = f.fgColor
    if fg is None:
        return None
    if fg.type == "rgb":
        v = fg.rgb
        if not isinstance(v, str) or v == "00000000":
            return None
        v = v[-6:]
        return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4))
    if fg.type == "theme":
        v = THEME.get(fg.theme, "FFFFFF")
        base = [int(v[i:i + 2], 16) for i in (0, 2, 4)]
        return _tint(base, float(fg.tint or 0))
    if fg.type == "indexed":
        from openpyxl.styles.colors import COLOR_INDEX
        try:
            v = COLOR_INDEX[fg.indexed][-6:]
        except Exception:
            return None
        return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4))
    return None


def is_green(c):
    if c is None:
        return False
    h, s, v = colorsys.rgb_to_hsv(*[x / 255 for x in c])
    h *= 360
    return 80 <= h <= 175 and s >= .15 and v >= .15


def is_blocked(c):
    if c is None:
        return False
    h, s, v = colorsys.rgb_to_hsv(*[x / 255 for x in c])
    if s < .12 and v > .75:         # white / light grey: not a colour
        return False
    return not is_green(c)


# ---------------------------------------------------------------------------
# Reading the sheet
# ---------------------------------------------------------------------------

def locate(ws):
    """(row, col_day1, n_days) of the grid, or None if the sheet is no month."""
    best = None
    max_r = min(12, ws.max_row or 0)
    max_c = min(8, ws.max_column or 0)
    for r in range(1, max_r + 1):
        for c0 in range(1, max_c + 1):
            k = 0
            while (c0 + k <= ws.max_column
                   and ws.cell(row=r, column=c0 + k).value == k + 1):
                k += 1
            if k >= 28 and (best is None or k > best[2]):
                best = (r, c0, k)
    # Without at least one column to the left there is nowhere to read the names.
    if best is None or best[1] < 2:
        return None
    return best


def first_word(text):
    """'TOTAL GUARDIAS MES' -> 'TOTAL';  'Sumner, John' -> 'SUMNER'."""
    word = ""
    for ch in str(text).strip().upper():
        if not ch.isalpha():
            break
        word += ch
    return word


def read_rows(ws, row, col1):
    """[(row, name)] of the doctors, stopping at the first totals row."""
    rows = []
    r = row + 1
    empty = 0
    while r <= (ws.max_row or 0) and empty < 3:
        v = ws.cell(row=r, column=col1 - 1).value
        if v is None or not str(v).strip():
            empty += 1
            r += 1
            continue
        t = str(v).strip()
        if first_word(t) in CLOSERS:
            break
        empty = 0
        rows.append((r, t))
        r += 1
    return rows


def quota_column(ws, row, col1, n):
    """Column of the number of shifts: the nearest one whose title (in the day
    row or the row above) has a word of QUOTA_WORDS, looking first left of the
    names and then right of the last day.  With none, the column left of the
    names, which is 0 when there is no such column."""
    left = list(range(col1 - 2, 0, -1))
    right = list(range(col1 + n, (ws.max_column or 0) + 1))
    for c in left + right:
        for r in (row - 1, row):
            if r < 1:
                continue
            v = ws.cell(row=r, column=c).value
            if not isinstance(v, str):
                continue
            words = "".join(ch if ch.isalnum() else " "
                            for ch in v.upper()).split()
            if QUOTA_WORDS & set(words):
                return c
    return col1 - 2


def read_should(ws, row, col1, n):
    """({day: n_doctors}, [(day, cell, value)]) from the 'Should' row.

    The second list holds the cells that are neither empty nor a whole number
    ("3 o 4", a formula, 2.5): there is no telling what they ask for.  Both are
    empty if the sheet has no such row."""
    for r in range(row + 1, (ws.max_row or 0) + 1):
        v = ws.cell(row=r, column=col1 - 1).value
        if isinstance(v, str) and first_word(v) in SHOULD_LABELS:
            out, odd = {}, []
            for d in range(1, n + 1):
                c = ws.cell(row=r, column=col1 + d - 1)
                x = c.value
                if isinstance(x, str) and x.strip().isdecimal():
                    x = int(x.strip())
                if x is None or (isinstance(x, str) and not x.strip()):
                    continue
                if isinstance(x, bool) or not isinstance(x, (int, float)) \
                        or (isinstance(x, float) and not x.is_integer()) \
                        or x < 0:
                    odd.append((d, c.coordinate, x))
                else:
                    out[d] = int(x)
            return out, odd
    return {}, []


def shifts_of(ws, row, col1, n):
    """{name: {days}} of any sheet.  Used for the previous month."""
    out = {}
    for r, name in read_rows(ws, row, col1):
        out[name] = {d for d in range(1, n + 1)
                     if ws.cell(row=r, column=col1 + d - 1).value == 1}
    return out


def previous_sheet(wb, index):
    """The last sheet BEFORE `index` that is a real month.

    It walks backwards instead of taking the immediately preceding one: a real
    workbook usually has cover pages, templates or summaries in between, and
    with those the link between months was silently lost.
    """
    for i in range(index - 1, -1, -1):
        ws = wb[wb.sheetnames[i]]
        pos = locate(ws)
        if pos:
            return wb.sheetnames[i], ws, pos
    return None, None, None


MONTH_WORDS = {"enero": 1, "january": 1, "febrero": 2, "february": 2,
               "marzo": 3, "march": 3, "abril": 4, "april": 4, "mayo": 5,
               "may": 5, "junio": 6, "june": 6, "julio": 7, "july": 7,
               "agosto": 8, "august": 8, "septiembre": 9, "setiembre": 9,
               "september": 9, "octubre": 10, "october": 10, "noviembre": 11,
               "november": 11, "diciembre": 12, "december": 12}


def month_of(name):
    """(year or None, month or None) read from a sheet name.

    'Junio 26' -> (2026, 6);  'August 2026' -> (2026, 8);  'Agosto' -> (None, 8).
    The month has to be a whole word; a 4-digit number is taken as the year
    before a 2-digit one."""
    words, numbers, w, n = [], [], "", ""
    for ch in str(name).lower() + " ":
        if ch.isalpha():
            w += ch
        elif w:
            words.append(w)
            w = ""
        if ch.isdigit():
            n += ch
        elif n:
            numbers.append(n)
            n = ""
    month = next((MONTH_WORDS[x] for x in words if x in MONTH_WORDS), None)
    year = next((int(x) for x in numbers if len(x) == 4), None)
    if year is None:
        year = next((2000 + int(x) for x in numbers if len(x) == 2), None)
    return year, month


def is_month_before(earlier, later):
    """False only when both names say which month they are and `earlier` is
    not the one just before `later`.  If a year is missing on either side,
    the months alone are compared (December -> January counts)."""
    y1, m1 = month_of(earlier)
    y2, m2 = month_of(later)
    if m1 is None or m2 is None:
        return True
    if y1 is None or y2 is None:
        return m2 == m1 % 12 + 1
    return y2 * 12 + m2 == y1 * 12 + m1 + 1


# ---------------------------------------------------------------------------
# Checking
# ---------------------------------------------------------------------------

def main(path, target_sheet, minimum=2, maximum=3, gap=NORMAL_GAP):
    try:
        wb = openpyxl.load_workbook(path)
    except FileNotFoundError:
        print("I cannot find the file '%s'." % path)
        return 2
    except Exception as e:
        print("I could not open '%s': %s" % (path, e))
        return 2

    if target_sheet not in wb.sheetnames:
        print("There is no sheet called '%s'." % target_sheet)
        print("The sheets in this workbook are: %s"
              % ", ".join("'%s'" % h for h in wb.sheetnames))
        return 2

    ws = wb[target_sheet]
    pos = locate(ws)
    if pos is None:
        print("Sheet '%s' does not look like a month: I cannot find a row with "
              "the day numbers 1, 2, 3... in a row, with at least one column to "
              "its left for the names." % target_sheet)
        return 2
    row, col1, n = pos

    rows = read_rows(ws, row, col1)
    if not rows:
        print("I cannot find any doctors in sheet '%s'." % target_sheet)
        return 2

    failures = []
    notes = []

    # The name is what links to the previous month, so two identical rows would
    # overwrite each other and the link would be lost unnoticed.
    seen = {}
    for r, name in rows:
        if name in seen:
            failures.append("DUPLICATE NAME: '%s' appears in rows %d and %d; "
                            "there is no way to tell whose shifts are whose"
                            % (name, seen[name], r))
        seen[name] = r

    assigned, quota, free, green = {}, {}, {}, {}
    qcol = quota_column(ws, row, col1, n)
    for r, name in rows:
        ds, fr, gr = set(), set(), set()
        for d in range(1, n + 1):
            c = ws.cell(row=r, column=col1 + d - 1)
            col = rgb(c)
            if c.value == 1:
                ds.add(d)
            if not is_blocked(col):
                fr.add(d)
            if is_green(col):
                gr.add(d)
        assigned[name], free[name], green[name] = ds, fr, gr
        q = ws.cell(row=r, column=qcol).value if qcol >= 1 else None
        quota[name] = (int(q) if isinstance(q, (int, float))
                       and not isinstance(q, bool) else None)

    # ---- 1. colours --------------------------------------------------------
    for _, name in rows:
        for d in sorted(assigned[name] - free[name]):
            failures.append("COLOUR: %s has a shift on the %d and that cell is "
                            "coloured" % (name, d))

    # ---- 2. coverage -------------------------------------------------------
    # If the sheet has a "Should" row it overrides the coverage from
    # Options.txt, so the days it fills in are demanded exactly that number,
    # and only that number: it may well ask for 4 when the usual maximum is 3.
    # It used to be clamped to [min, max] here, which passed a day that asked
    # for 4 and got 3.
    should, odd_should = read_should(ws, row, col1, n)
    load = {}
    for d in range(1, n + 1):
        load[d] = sum(1 for _, name in rows if d in assigned[name])
        if d not in should and not (minimum <= load[d] <= maximum):
            failures.append("COVERAGE: day %d has %d doctors (there have to be "
                            "between %d and %d)" % (d, load[d], minimum, maximum))

    # ---- 2b. the "Should" row ----------------------------------------------
    if should:
        notes.append("the sheet has a 'Should' row: on the %d days it fills in "
                     "I am checking exactly what it asks for instead"
                     % len(should))
        for d in sorted(should):
            if load[d] != should[d]:
                failures.append("SHOULD: day %d has %d doctors and the 'Should' "
                                "row asks for %d" % (d, load[d], should[d]))
    for d, cell, x in odd_should:
        failures.append("SHOULD: cell %s of the 'Should' row (day %d) holds "
                        "'%s', which is not a whole number of doctors"
                        % (cell, d, x))

    # ---- 3. quota ----------------------------------------------------------
    for _, name in rows:
        if quota[name] is None:
            notes.append("%s has no number of shifts: I cannot check their "
                         "quota" % name)
        elif len(assigned[name]) != quota[name]:
            failures.append("QUOTA: %s does %d shifts and is due %d"
                            % (name, len(assigned[name]), quota[name]))

    # ---- 4. gap within the month -------------------------------------------
    smallest = None

    def smaller(x):
        return x if smallest is None else min(smallest, x)

    for _, name in rows:
        ds = sorted(assigned[name])
        for a, b in zip(ds, ds[1:]):
            smallest = smaller(b - a)
            if b - a < gap:
                failures.append("GAP: %s has shifts on days %d and %d (only %d "
                                "apart)" % (name, a, b, b - a))

    # ---- 5. gap with the previous month ------------------------------------
    idx = wb.sheetnames.index(target_sheet)
    prev_name, ws_prev, pos_prev = previous_sheet(wb, idx)
    prev_clashes = 0
    # With July missing, June's last shifts say nothing about August 1-2:
    # checking them anyway reported failures that were not there.
    if ws_prev is not None and not is_month_before(prev_name, target_sheet):
        notes.append("the last month before '%s' is '%s', which is not the "
                     "month just before it: I am not checking the gap with "
                     "last month" % (target_sheet, prev_name))
        prev_name, ws_prev = "none ('%s' is not the month before)" \
            % prev_name, None
    elif ws_prev is None:
        if idx > 0:
            notes.append("no sheet before '%s' is a month: I cannot check the "
                         "link with last month" % target_sheet)
    else:
        if prev_name != wb.sheetnames[idx - 1]:
            notes.append("for the previous month I am using '%s' (the sheets in "
                         "between are not months)" % prev_name)
        pr_, pc, pn = pos_prev
        previous = shifts_of(ws_prev, pr_, pc, pn)
        for _, name in rows:
            for p in sorted(previous.get(name, ())):
                for d in sorted(assigned[name]):
                    smallest = smaller((pn - p) + d)
                    if (pn - p) + d < gap:
                        prev_clashes += 1
                        failures.append(
                            "GAP WITH LAST MONTH: %s worked the %d of '%s' and "
                            "the %d of this one (only %d apart)"
                            % (name, p, prev_name, d, (pn - p) + d))

    # ---- 6. pairs below the normal gap (informative) -----------------------
    if gap < NORMAL_GAP:
        for _, name in rows:
            ds = sorted(assigned[name])
            for x, a in enumerate(ds):
                for b in ds[x + 1:]:
                    if b - a >= NORMAL_GAP:
                        break
                    notes.append("TIGHT: %s days %d and %d (only %d apart; the "
                                 "normal is %d)" % (name, a, b, b - a, NORMAL_GAP))

    # ---- output ------------------------------------------------------------
    total = sum(len(assigned[name]) for _, name in rows)
    print("Independent check of '%s'  (%d doctors, %d days)"
          % (target_sheet, len(rows), n))
    print("  gap demanded    : %d day(s)%s"
          % (gap, "   <-- RELAXED, the normal is %d" % NORMAL_GAP
             if gap < NORMAL_GAP else ""))
    if smallest is not None:
        print("  smallest gap    : %d day(s) between two shifts of the same "
              "person" % smallest)
    print("  shifts assigned : %d" % total)
    sizes = sorted(set(load.values()) | {minimum, maximum}, reverse=True)
    print("  doctors per day : " + ", ".join(
        "%d days with %d" % (sum(1 for d in load if load[d] == k), k)
        for k in sizes))
    print("  on a green cell : %d of %d green cells"
          % (sum(len(assigned[nm] & green[nm]) for _, nm in rows),
             sum(len(green[nm]) for _, nm in rows)))
    print("  previous month  : %s" % (prev_name or "none"))

    for a in notes:
        print("  note: " + a)

    if failures:
        print("\n  *** %d FAILURES ***" % len(failures))
        for f in failures:
            print("   - " + f)
        if prev_clashes and gap >= NORMAL_GAP:
            print("")
            print("  A note on the link with last month: if you wrote that 1 by")
            print("  hand, the generator respects it on purpose and reports it")
            print("  as \"OK* 5\" instead of OK.  Here it comes out as a failure")
            print("  all the same, because that is what an auditor is for: you")
            print("  decide whether those back-to-back shifts are acceptable.")
        if gap >= NORMAL_GAP and any(f.startswith("GAP") for f in failures):
            print("")
            print("  If the generator warned that it was lowering the gap, run")
            print("  this again with that number:  python verify.py \"%s\" %s 2"
                  % (path, target_sheet))
        return 1

    coverage = "%d-%d doctors/day" % (minimum, maximum)
    if should:
        coverage = "the 'Should' row" + (", %s on the other days" % coverage
                                         if len(should) < n else "")
    print("\n  ALL CORRECT: colours, %s, quotas and a gap of %d day(s)."
          % (coverage, gap))
    return 0


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(
        description="Audits a finished rota by reading the workbook again from "
                    "scratch, with code independent of the generator.",
        epilog='example:  python verify.py "Provisional - AGOSTO.xlsx" Agosto 2')
    ap.add_argument("excel", help="the workbook to audit")
    ap.add_argument("sheet", help="name of the month's tab")
    ap.add_argument("gap", nargs="?", type=int, default=NORMAL_GAP,
                    choices=(1, 2, 3),
                    help="gap demanded between shifts (3 by default); if the "
                         "generator relaxed it, put that number here")
    ap.add_argument("--min", dest="minimum", type=int, default=2,
                    help="minimum doctors per day (2); the days in the "
                         "sheet's 'Should' row get exactly what it says")
    ap.add_argument("--max", dest="maximum", type=int, default=3,
                    help="maximum doctors per day (3); same exception")
    a = ap.parse_args()
    try:
        sys.exit(main(a.excel, a.sheet, minimum=a.minimum, maximum=a.maximum,
                      gap=a.gap))
    except KeyboardInterrupt:
        print("\nCancelled.")
        sys.exit(2)
