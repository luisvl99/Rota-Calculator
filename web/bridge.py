# -*- coding: utf-8 -*-
"""
Between the web page (index.html) and the solver (rota.py).

The page holds plain data and knows nothing about workbooks.  rota.py only
reads workbooks.  So `_write` puts each month in one in memory, laid out like
the real ones, and from there on everything is rota.py's: what it checks, how
it counts earlier months, how it searches and what it verifies.

The same layout is the page's file format, so opening a file saved by the page
and opening a department's own workbook are the same code too: rota.py's reader.

Runs inside the browser (Pyodide, see worker.js) and also in plain Python,
which is how tests/test_web.py checks it.

A month, as the page sends it and as `open_file` gives it back:

    {"year": 2026, "month": 11,
     "holidays": [9],              days of the month
     "eves": true,                 does the day before a holiday count as one?
     "next_holiday": false,        is the 1st of next month a holiday?
     "weekday": [2, 3],            fewest and most people on a normal day
     "special": [3, 3],            same for weekends and holidays (and eves)
     "gap": 3,                     days from one shift to the next, at least
     "relax": true,                allow less if there is no other way
     "wishes": "NORMAL",           how much they count (rota.GREEN_LEVELS)
     "quality": "NORMAL",          how long to search (rota.QUALITY_LEVELS)
     "made": true,                 is there a rota?
     "people": [{"name": "Ana", "shifts": 7,
                 "off": [1], "like": [2], "must": [5],
                 "days": [5, 9],   their shifts in the rota
                 "before": {"MTW": 3, "OTHER": 1}}]}

`before` is what each person had done before the FIRST month there is, by kind
of day (rota.BLOCKS), or null; OTHER is whatever is known only as a total.  To
check or make a month, the page adds "earlier": the months before it, in order.
To make it, also "update": true to change the rota there is as little as
possible, or "seed": a number, to get a different one.
"""
import base64
import calendar
import contextlib
import datetime
import functools
import io
import json
import os
import re
from types import SimpleNamespace

import openpyxl
from openpyxl.styles import Font, PatternFill

import rota

LETTERS = ("MO", "TU", "WE", "TH", "FR", "SA", "SU")
GREEN, RED, YELLOW = "FF00B050", "FFFF0000", "FFFFFF00"
BEFORE = tuple(rota.BLOCKS) + ("OTHER",)
DEFAULTS = {"weekday": [2, 3], "special": [3, 3], "gap": 3, "relax": True,
            "eves": True, "next_holiday": False, "wishes": "NORMAL",
            "quality": "NORMAL"}


def _rest(match):
    """rota.py counts the days from one shift to the next; the page asks for
    the days off in between, which is one fewer."""
    off = int(match.group(1)) - 1
    return "%s day%s off between shifts" % (off or "no", "" if off == 1 else "s")


# rota.py talks to somebody with a workbook in front of them.  Here there is
# none, and the people are not necessarily doctors.
WORDS = (
    (r"IMPOSSIBLE: ", ""),
    (r"\bdoctors\b", "people"),
    (r"\bhand-written ones\b", "'Must work' days"),
    (r"\bthose ones\b", "those 'Must work' days"),
    (r"there have to be (\d+) days between two shifts",
     lambda m: "there have to be at least " + _rest(m)),
    (r"the (\d+)-day gap", _rest),
    (r"\(only (\d+) days? apart\)", lambda m: "(%s)" % _rest(m)),
    (r"(Day|day) (\d+): (\d+) people left and", r"\1 \2: \3 people, and"),
    (r"two agreed shifts \(in green\)", "'Must work'"),
    (r"a hand-written 1\b", "a 'Must work' there"),
    (r"the 1 on day", "the 'Must work' on day"),
    (r"I am respecting it anyway", "it is kept anyway"),
    (r"I cannot find any history for", "There are no earlier shifts for"),
    (r"in some earlier sheet", "in an earlier month"),
    # rota.verify
    (r"\[colour\] (.+) has a shift on the (\d+) and .*",
     r"\1 has a shift on day \2, which is ruled out for them"),
    (r"\[fixed\] (.+) has lost the hand-written 1 of day (\d+)",
     r"\1 has no shift on day \2, a 'Must work' day"),
    (r"\[gap with last month\] (.+): (day \d+) is .*",
     r"\1: \2 is too close to their last shift of the month before"),
    (r"\[gap\] (.+)", r"\1 are too close together"),
    (r"\[quota\] ", ""),
    (r"\b1 people\b", "1 person"),
    (r"\b1 (shift|day)s\b", r"1 \1"),
    (r" {2,}", " "),
)


def _say(text):
    for pattern, new in WORDS:
        text = re.sub(pattern, new, text)
    return text[:1].upper() + text[1:]


def _whole(x, low, high):
    return isinstance(x, int) and not isinstance(x, bool) and low <= x <= high


def _title(m):
    return "%s %d" % (next(k for k, v in rota.MONTHS_EN.items()
                           if v == m["month"]).capitalize(), m["year"])


def _clean(name):
    return " ".join(name.split())


def _name_mistakes(people):
    """Names rota.py would mix up, or drop without a word."""
    out, seen = [], set()
    for i, p in enumerate(people):
        name = _clean(p["name"])
        if not name:
            out.append("Person %d has no name." % (i + 1))
        elif name.casefold() in seen:
            out.append("Two people are called %s. Add an initial to tell them "
                       "apart." % name)
        # rota.py would take this name for the row that closes the list, and
        # leave out everybody below it
        elif rota._starts_with_label(name, rota.STOP_LABELS):
            out.append("The name %s starts with a word kept for totals. Write "
                       "it another way." % name)
        seen.add(name.casefold())
    return out


def _counted(m, first):
    """Who matters in a month already past: those with shifts, or with totals
    from before it if it is the first month."""
    return [p for p in m["people"] if p["days"] or (first and p["before"])]


def _mistakes(m):
    """What is missing or mistyped, before bothering the solver with it."""
    if not m["people"]:
        return ["Add the people who share the shifts."]
    n = calendar.monthrange(m["year"], m["month"])[1]
    out = []
    for what, (low, high) in (("weekdays", m["weekday"]),
                              ("weekends and holidays", m["special"])):
        if not (_whole(low, 0, 999) and _whole(high, 0, 999) and low <= high):
            out.append("People a day on %s: write two whole numbers, the "
                       "smaller one first." % what)
    out += _name_mistakes(m["people"])
    for p in m["people"]:
        if _clean(p["name"]) and not _whole(p["shifts"], 0, n):
            out.append("%s needs a number of shifts, from 0 to %d."
                       % (_clean(p["name"]), n))
    for k, e in enumerate(m["earlier"]):
        out += ["%s: %s" % (_title(e), x)
                for x in _name_mistakes(_counted(e, k == 0))]
    for p in (m["earlier"] or [m])[0]["people"]:
        if not all(_whole(x, 0, 9999) for x in (p["before"] or {}).values()
                   if x is not None):
            out.append("%s: the shifts done before have to be whole numbers."
                       % _clean(p["name"]))
    return out


def _write(wb, m, solved, first):
    """Adds the month to the workbook as a sheet rota.py can read.

    `solved`: with its rota (a month already past, or a file to save).  If not,
    only the 'Must work' days go in: to rota.py every 1 it finds is fixed.
    `first`: it is the first month there is, the one that carries `before`."""
    n = calendar.monthrange(m["year"], m["month"])[1]
    ws = wb.create_sheet(_title(m))

    def paint(cell, colour):
        cell.fill = PatternFill("solid", fgColor=colour)

    for d in range(1, n + 1):
        c = ws.cell(1, d + 2, LETTERS[datetime.date(m["year"], m["month"],
                                                    d).weekday()])
        if d in m["holidays"]:
            paint(c, RED)
        ws.cell(2, d + 2, d)
    for r, p in enumerate(m["people"], 3):
        ws.cell(r, 1, p["shifts"])
        c = ws.cell(r, 2, _clean(p["name"]))
        c.data_type = "s"                  # "=1+1" is a name here, not a formula
        ones = set(p["must"]) | set(p["days"] if solved else ())
        for d in range(1, n + 1):
            c = ws.cell(r, d + 2)
            if d in p["off"] or d in p["like"]:
                paint(c, YELLOW if d in p["off"] else GREEN)
            if d in ones:
                c.value = 1
                # the workbook's own code: green is agreed, red cannot any more
                if d in p["must"] or d in p["off"]:
                    c.font = Font(color=GREEN if d in p["must"] else RED)
    if first and any(p["before"] for p in m["people"]):
        ws.cell(1, n + 4, "SO FAR")
        for k, title in enumerate(("M-T-W", "THURSDAY", "FRIDAY", "SAT-SUN",
                                   "PRE-HOLIDAY", "HOLIDAYS", "TOTAL")):
            ws.cell(2, n + 4 + k, title)
        for r, p in enumerate(m["people"], 3):
            done = [(p["before"] or {}).get(b) or 0 for b in BEFORE]
            if any(done):
                for k, x in enumerate(done[:-1] + [sum(done)]):
                    ws.cell(r, n + 4 + k, x)
    return ws


def _holidays(m):
    """Tells rota.py which days before a holiday count, for this month."""
    name = _title(m)
    if not m["eves"]:
        rota.MANUAL_HOLIDAYS[name] = {"holidays": m["holidays"],
                                      "pre_holidays": []}
    elif m["next_holiday"]:
        rota.LAST_DAY_IS_PRE_HOLIDAY[name] = True


def _empty_book():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    return wb


@functools.lru_cache(maxsize=1)
def _history(text):
    """(hist, histT, last month) of the earlier months, given as JSON.  Kept
    from one question to the next: only the month on screen changes while
    somebody types."""
    rota.MANUAL_HOLIDAYS, rota.LAST_DAY_IS_PRE_HOLIDAY = {}, {}
    wb = _empty_book()
    for k, m in enumerate(json.loads(text)):
        people = _counted(m, k == 0)
        if people:
            _holidays(m)
            _write(wb, dict(m, people=people), True, k == 0)
    return rota.build_history(wb, list(wb.sheetnames))[:3]


def _read(m, solved=False):
    """Sets rota.py's rules from the month and reads it, with its rota or
    without.  Returns what Problem takes: (sheet, last month or None, hist,
    histT)."""
    hist, histT, last = _history(json.dumps(m["earlier"]))
    week, special = tuple(m["weekday"]), tuple(m["special"])
    rota.MIN_PER_DAY = min(week[0], special[0])
    rota.MAX_PER_DAY = max(week[1], special[1])
    rota.COVERAGE_BY_BLOCK = {"MTW": week, "THU": week, "FRI": week,
                              "SS": special, "PRE": special, "HOL": special}
    rota.IDEAL_GAP = m["gap"]
    rota.RELAX_GAP = m["relax"]
    rota.MANUAL_HOLIDAYS, rota.LAST_DAY_IS_PRE_HOLIDAY = {}, {}
    _holidays(m)
    wb = _empty_book()
    sheet = rota.Sheet(wb, _write(wb, m, solved, not m["earlier"]).title)
    start = rota.starting_totals(sheet)
    if start:
        hist, histT = start[:2]
    return sheet, rota.gap_link(last, sheet.name)[0], hist, histT


def _share(pr, days):
    """What each person has done of each kind of day, before and in this month,
    and their fair share of it.  The same sums as rota.report."""
    have = [[h + sum(pr.bd[d] == k for d in days[i])
             for k, h in enumerate(pr.hist[i])] for i in range(pr.M)]
    total = [pr.T[i] - pr.req[i] + len(days[i]) for i in range(pr.M)]
    part = [sum(k) / (sum(total) or 1) for k in zip(*have)]
    return {"total": total,
            "kinds": {b: [[have[i][k], total[i] * part[k]] for i in range(pr.M)]
                      for k, b in enumerate(rota.BLOCKS) if part[k]}}


def _check(m):
    problems = _mistakes(m)
    if problems:
        return {"problems": problems, "notes": []}
    month = _read(m)
    # the same levels search() goes through, without searching
    for gap in range(m["gap"], 0 if m["relax"] else m["gap"] - 1, -1):
        pr = rota.Problem(*month, gap=gap)
        errors = pr.check()
        if not errors or not all(e.about_gap for e in errors):
            break
    notes = [_say(w) for w in pr.warnings]
    if not errors and gap < m["gap"]:
        notes.append("There is no rota with that much rest between shifts, so "
                     "some will be closer together.")
    out = {"problems": [_say(e.text) for e in errors], "notes": notes,
           "total": sum(pr.req), "low": sum(pr.dmin[1:]),
           "high": sum(pr.dmax[1:])}
    if m["made"]:
        # Judged here every time and never remembered: a rota opened from a
        # file may have been written by hand.
        pr = rota.Problem(*month, gap=1 if m["relax"] else m["gap"])
        days = [set(p["days"]) for p in m["people"]]
        bad = rota.verify(pr, days)
        crowd = [re.search(r"\d+", t).group() for t in bad if "coverage]" in t]
        out["broken"] = [_say(t) for t in bad if "coverage]" not in t]
        if crowd:                          # one line, not one for each day
            out["broken"].append("The rules ask for another number of people "
                                 "on these days: " + ", ".join(crowd))
        out["close"] = [_say(t) for t in rota.tight_pairs(pr, days)]
        out["share"] = _share(pr, days)
    return out


class _Screen(io.StringIO):
    """What rota.py prints: kept, with each finished attempt passed on."""
    def __init__(self, progress):
        super().__init__()
        self.progress = progress

    def write(self, text):
        k = re.search(r"attempt (\d+)/(\d+)", text)
        if k and self.progress:
            self.progress(int(k.group(1)), int(k.group(2)))
        return super().write(text)


def _make(m, progress):
    out = _check(dict(m, made=False))
    if out["problems"]:
        return out
    update = m.get("update", False)
    month = _read(m, update)
    # As main() does: a rota that already had less rest is updated with that
    # same rest, or shifts nobody asked to move would have to.
    gap = rota.rota_gap(*month[:2]) if update and m["relax"] else None
    pr = rota.Problem(*month, gap=gap, touchup=update)
    rota.GREEN_BONUS = rota.GREEN_LEVELS[m["wishes"]]
    # NORMAL is rota.py's own setting
    moves, attempts = (rota.QUALITY_LEVELS[m["quality"]]
                       if m["quality"] != "NORMAL"
                       else (rota.ITERATIONS, rota.RESTARTS))
    how = SimpleNamespace(keep_ones=True, seed=m.get("seed", rota.SEED),
                          restarts=attempts, iter=moves)
    with contextlib.redirect_stdout(_Screen(progress)) as screen:
        pr, days, _ = rota.search(pr, *month, how)
    if days is None:
        out["problems"] = ["I couldn't find a rota that meets every rule. These "
                           "days don't add up in the closest one:"] + [
            _say(line.strip(" -")) for line in screen.getvalue().splitlines()
            if line.startswith("   - day ")]
        return out
    bad = rota.verify(pr, days)
    if bad:
        out["problems"] = ["The rota that came out breaks a rule, so it isn't "
                           "shown:"] + bad
        return out
    days = [sorted(s) for s in days]
    done = [dict(p, days=s) for p, s in zip(m["people"], days)]
    return dict(_check(dict(m, made=True, people=done)), days=days)


# --- files ------------------------------------------------------------------

RULES = "Rules"                            # a sheet after the months; rota.py never reads it
RULES_HEAD = ("Month", "Weekdays: fewest", "Weekdays: most",
              "Weekends and holidays: fewest", "Weekends and holidays: most",
              "Days off between shifts", "Less rest if there is no other way",
              "The day before a holiday counts too",
              "The 1st of next month is a holiday", "Rota",
              "Wishes count", "Search")


def _save(months):
    months = [m for m in months if m["people"]]
    problems = ["%s: %s" % (_title(m), x)
                for m in months for x in _name_mistakes(m["people"])]
    if problems or not months:
        return {"problems": problems or ["There is nobody to save yet."]}
    wb = _empty_book()
    for k, m in enumerate(months):
        ws = _write(wb, m, m["made"], k == 0)
        ws.cell(2, 1, "Shifts")
        ws.cell(2, 2, "Person")
        ws.freeze_panes = "C3"
        ws.column_dimensions["B"].width = 24
        n = calendar.monthrange(m["year"], m["month"])[1]
        for d in range(1, n + 1):
            ws.column_dimensions[ws.cell(2, d + 2).column_letter].width = 4
        if m["made"]:
            r = len(m["people"]) + 3
            ws.cell(r, 2, "TOTAL SHIFTS")
            for d in range(1, n + 1):
                ws.cell(r, d + 2, sum(d in p["days"] for p in m["people"]))
    ws = wb.create_sheet(RULES)
    ws.append(RULES_HEAD)
    for m in months:
        ws.append([_title(m)] + m["weekday"] + m["special"] + [m["gap"] - 1]
                  + ["YES" if m[k] else "NO"
                     for k in ("relax", "eves", "next_holiday")]
                  + ["MADE" if m["made"] else "NOT MADE", m["wishes"],
                     m["quality"]])
    for c in ws[1]:
        ws.column_dimensions[c.column_letter].width = len(c.value) + 2
    out = io.BytesIO()
    wb.save(out)
    return {"file": base64.b64encode(out.getvalue()).decode("ascii")}


def _saved_rules(wb):
    """{month title: its rules}, from a file saved by the page."""
    out = {}
    if RULES in wb.sheetnames:
        for row in wb[RULES].iter_rows(min_row=2, max_col=len(RULES_HEAD),
                                       values_only=True):
            off, flags = row[5], [str(x).upper() == "YES" for x in row[6:9]]
            out[str(row[0])] = {
                "weekday": list(row[1:3]), "special": list(row[3:5]),
                "gap": off + 1 if _whole(off, 0, 2) else DEFAULTS["gap"],
                "relax": flags[0], "eves": flags[1], "next_holiday": flags[2],
                "made": row[9] != "NOT MADE",
                # a file can say anything, and one from before these has none
                "wishes": row[10] if row[10] in rota.GREEN_LEVELS else "NORMAL",
                "quality": row[11] if row[11] in rota.QUALITY_LEVELS
                else "NORMAL"}
    return out


def _dated(wb, name, filename, last, today):
    """(sheet, (year, month), was it guessed?).

    The tab usually says both.  'Agosto' leaves out the year and 'Hoja1' says
    nothing: then the month is the nearest one whose weekdays fall like the
    sheet's, counting from the month before it in the workbook or from today."""
    when = rota.sheet_date(name)
    if when:
        return rota.Sheet(wb, name), when, False
    year, month = last or (today.year, today.month)
    if last:
        year, month = (year, month + 1) if month < 12 else (year + 1, 1)
    rota.DEFAULT_YEAR = year               # only to see whether a name says the month
    said = rota.sheet_date(name) or (
        None if last else rota.sheet_date(os.path.splitext(filename)[0]))
    rota.DEFAULT_YEAR = None
    try:
        sheet = rota.Sheet(wb, name)
    except ValueError as e:
        if "has no letter row" not in str(e):
            raise
        if not said:
            raise ValueError("it has no weekday letters and no month in its "
                             "name. Rename it, for example 'August 2026'")
        rota.MANUAL_SHEET_DATE = {name: said}
        try:
            return rota.Sheet(wb, name), said, True
        finally:
            rota.MANUAL_SHEET_DATE = {}
    fits = [(y, k) for y in range(year - 3, year + 4) for k in range(1, 13)
            if calendar.monthrange(y, k)[0] == sheet.dow[1]
            and (k == said[1] if said
                 else calendar.monthrange(y, k)[1] == sheet.n_days)]
    if not fits:
        raise ValueError("its weekdays don't match any month near %d" % year)
    return sheet, min(fits, key=lambda f: abs((f[0] - year) * 12
                                              + f[1] - month)), True


def _month_from(sheet, when, rules, is_last):
    """The sheet as the page's own data."""
    quota = [sheet.quota[r] for r in sheet.rows]
    ones = [sheet.fixed[r] for r in sheet.rows]
    loose = any(sheet.fixed[r] - sheet.agreed[r] for r in sheet.rows)
    full = any(ones) and all(len(x) == q for x, q in zip(ones, quota))
    m = dict(DEFAULTS, year=when[0], month=when[1],
             holidays=sorted(sheet.holidays))
    # Is it a finished rota, or a month to do with some shifts written in?
    # Past months count as finished: what they did is what counts.
    m["made"] = full or (loose and not is_last)
    m.update(rules or {})
    m["people"] = []
    for r, q, x in zip(sheet.rows, quota, ones):
        veto = sheet.vetoes[r]
        must = (sheet.agreed[r] if m["made"] else x) - veto
        days = x if m["made"] else set()
        off = {d for d, k in sheet.state[r].items()
               if k == rota.BLOCKED and d not in must} | veto
        like = {d for d, k in sheet.state[r].items() if k == rota.GREEN}
        m["people"].append({
            "name": sheet.names[r],
            "shifts": len(days) if q is None and m["made"] else q,
            "off": sorted(off), "like": sorted(like - off - must),
            "must": sorted(must), "days": sorted(days), "before": None})
    return m


def _open(data, filename, today):
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data))
    except Exception:          # openpyxl raises a different one for each kind of bad file
        return {"problems": ["%s couldn't be opened. It has to be an Excel "
                             "workbook (.xlsx)." % filename]}
    rota.MANUAL_HOLIDAYS, rota.LAST_DAY_IS_PRE_HOLIDAY = {}, {}
    rota.DEFAULT_YEAR, rota.MANUAL_SHEET_DATE = None, {}
    found, notes, last = {}, [], None
    for name in wb.sheetnames:
        try:
            sheet, when, guessed = _dated(wb, name, filename, last, today)
        except rota.NotAMonth:
            continue                       # a cover page, a summary, the rules
        except ValueError as e:
            notes.append("'%s' was left out: %s." % (name, str(e).rstrip(".")))
            continue
        title = _title({"year": when[0], "month": when[1]})
        if when in found:
            notes.append("'%s' was left out: there was already a sheet for %s."
                         % (name, title))
            continue
        if guessed:
            notes.append("'%s' was read as %s. If that's wrong, change the "
                         "month." % (name, title))
        found[when], last = sheet, when
    if not found:
        return {"problems": ["There is no month to open in %s. A month has a "
                             "row with the day numbers 1, 2, 3… and the names "
                             "below, to their left." % filename] + notes}
    rules = _saved_rules(wb)
    months = []
    for when in sorted(found):
        sheet, is_last = found[when], when == max(found)
        own = rules.get(sheet.name)
        m = _month_from(sheet, when, own, is_last)
        months.append(m)
        written = sum(len(p["must"]) for p in m["people"])
        if own is None and is_last and not m["made"] and written:
            notes.append("%d shifts already written in %s are now 'Must work' "
                         "days." % (written, _title(m)))
        if is_last and (sheet._find_row("deberia") or sheet._find_row("should")):
            notes.append("%s has a 'Should' row with the people for each day. "
                         "This page doesn't use it: set the people a day above."
                         % _title(m))
    try:
        start = rota.starting_totals(found[min(found)])
    except ValueError as e:
        start = None
        notes.append("The totals from before %s were left out: %s"
                     % (_title(months[0]), e))
    for p in months[0]["people"]:
        if start and start[1].get(p["name"]):
            blocks = start[0][p["name"]]
            p["before"] = dict(blocks, OTHER=start[1][p["name"]]
                               - sum(blocks.values()))
    return {"problems": [], "notes": notes, "months": months}


# --- what worker.js calls ---------------------------------------------------
# JSON text both ways (files as base64): nothing to convert or to leak.

def check(text):
    return json.dumps(_check(json.loads(text)))


def make(text, progress=None):
    return json.dumps(_make(json.loads(text), progress))


def save_file(text):
    return json.dumps(_save(json.loads(text)))


def open_file(text, today=None):
    q = json.loads(text)
    return json.dumps(_open(base64.b64decode(q["data"]), q["name"],
                            today or datetime.date.today()))
