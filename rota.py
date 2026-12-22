#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
===============================================================================
 ON-CALL ROTA GENERATOR  --  Hospital
===============================================================================

Fills in the "1"s of a monthly sheet of the on-call rota workbook, satisfying
the hard constraints and optimising the soft ones.

HARD CONSTRAINTS
  1. Colours: any filled cell (except the greens) = CANNOT work.
  2. Every day of the month must have between MIN_PER_DAY and MAX_PER_DAY
     doctors, or exactly the number the sheet's "Should" row gives that day.
  3. Every doctor does exactly the number of shifts in the quota column.
  4. "1"s already written by hand are respected and never moved.
  5. A minimum gap of 3 days between shifts of the same doctor (a 1 on the 7th
     rules out the 8th and the 9th).  The previous month is taken into account.

SOFT OBJECTIVES
  1. Greens are days the person WOULD RATHER work -> bonus.
  2. Balance the accumulated blocks proportionally (M-T-W, THU, FRI, S-S,
     PRE-HOLIDAY, HOLIDAY) using the "SO FAR" running totals.

USAGE
    python rota.py                              # sheet from Options.txt
    python rota.py --sheet "September"
    python rota.py --seed 7 --iter 400000
    python rota.py --dry-run                    # compute but write nothing

Only requirement:  pip install openpyxl

NOTE ON LANGUAGE
    The code, the messages and the documentation are in English, but the
    spreadsheet this reads belongs to a Spanish hospital.  So everything that
    comes OUT of the workbook or out of Options.txt is understood in both
    languages: Spanish month names, the "L M X J V S D" weekday letters, row
    labels like "Debería", and the old Spanish option keys all still work.
    See MONTHS_ES / MONTHS_EN, LETTER_TO_DOW and OPTION_ALIASES.
===============================================================================
"""

import argparse
import calendar
import colorsys
import datetime as _dt
import functools
import math
import os
import random
import re
import shutil
import sys
import textwrap
import xml.etree.ElementTree as ElementTree
from collections import defaultdict, namedtuple

try:
    import openpyxl
except ImportError:
    sys.exit("openpyxl is missing.  Install it with:  pip install openpyxl")

# Doctors' names carry accents, and so do the sheet names.  The Windows console
# starts in an old code page that does not understand them, so we switch it to
# UTF-8 before writing anything.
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


# =============================================================================
# 1. CONFIGURATION
# =============================================================================

# Command-line defaults.  Normally you leave these alone: the file and the
# month go in Options.txt (EXCEL FILE and MONTH).
EXCEL_PATH = "Provisional.xlsx"
TARGET_SHEET = None

MIN_PER_DAY = 2
MAX_PER_DAY = 3

# How many doctors per day, by block.  None = free between MIN and MAX, decided
# by the optimiser.  A number forces that day to have exactly that many, and a
# pair (2, 4) leaves it free between those two (web/bridge.py uses it; it has to
# fall inside MIN..MAX, which verify() checks for every day).
# CAREFUL: fair sharing on its own tends to leave the weekends at the minimum
# (the fewer weekend shifts there are, the easier they are to share out), so it
# is worth pinning here whatever you actually want.
COVERAGE_BY_BLOCK = {
    "MTW": None,
    "THU": None,
    "FRI": None,
    "SS":  3,
    "PRE": 3,
    "HOL": 3,
}

# If the sheet has a "Should" row, each number in it is exactly how many doctors
# work that day: it overrides the above and MIN/MAX_PER_DAY too.  The days it
# leaves empty follow the above.
USE_SHOULD_ROW = True

# --- Soft objective weights -------------------------------------------------
# Relative weight of each block in the fair share.  Raising a weight makes the
# sharing of that block stricter.
BLOCK_WEIGHT = {
    "MTW": 1.0,
    "THU": 1.0,
    "FRI": 1.0,
    "SS":  1.0,
    "PRE": 1.0,
    "HOL": 1.0,
}

# What it is worth to place a shift on a green day (a preference).
# 0 = ignore the greens.  ~0.35 = "balanced".  >1 = the greens rule.
GREEN_BONUS = 0.35

# Normalisation of the fairness term:
#   "none"       -> minimise  sum_i sum_b (real_ib - T_i * p_b)^2      [chosen]
#   "per_doctor" -> divide each term by T_i (favours whoever does few)
FAIRNESS_NORMALISATION = "none"

# --- Holidays ---------------------------------------------------------------
# HOLIDAYS are marked by filling the day's cell RED in the weekday-letter row
# (S D L M X J V).  The PRE-HOLIDAY is derived on its own (the day before a
# holiday).
#
# For sheets that do not follow that convention -- usually months already
# closed and filled in by hand -- holidays are declared in Options.txt:
#
#     HOLIDAYS THIS MONTH      = 15, 25       (the sheet being computed)
#     HOLIDAYS IN OTHER MONTHS = Julio 26: 31 (earlier sheets, for the block
#                                              history)
#
# This dictionary is filled from there and starts empty on purpose: it is data
# about one particular hospital, not about the program.
MANUAL_HOLIDAYS = {}

# If day 1 of the NEXT month is a holiday, the last day of this one is a
# pre-holiday.  {"Diciembre 26": True}, filled from Options.txt:
#
#     MONTHS ENDING ON A PRE-HOLIDAY = Diciembre 26; Abril 27
LAST_DAY_IS_PRE_HOLIDAY = {}

# Month of each sheet.  Only needed for sheets that do NOT have the weekday
# letter row.  The rest is worked out from the sheet name, in either language.
MONTHS_ES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}
MONTHS_EN = {
    "january": 1, "february": 2, "march": 3, "april": 4, "may": 5, "june": 6,
    "july": 7, "august": 8, "september": 9, "october": 10, "november": 11,
    "december": 12,
}
# Escape hatch: {"sheet name": (year, month)}.  Almost never needed -- the name
# "Julio 26" already gives both.  For a sheet called just "Agosto", with no
# year and no letter row, putting YEAR = 2026 in Options.txt is enough.
MANUAL_SHEET_DATE = {}
DEFAULT_YEAR = None

# --- Minimum gap between shifts of the same doctor ---------------------------
# IDEAL_GAP = 3 means "a 1 on the 7th rules out the 8th and the 9th".
# In general, a level k forbids the next k-1 days; k = 1 forbids nothing.
#
# If the month has NO solution at the normal gap and RELAX_GAP is on, it is
# retried with 2 and then with 1, warning on screen each time.  When relaxing,
# every pair of shifts below IDEAL_GAP costs TIGHT_PENALTY, so the search uses
# as FEW as possible: it only relaxes where it genuinely has to, not everywhere.
IDEAL_GAP = 3
ABSOLUTE_MIN_GAP = 1
RELAX_GAP = True
TIGHT_PENALTY = 200.0

# --- Touch-up mode -----------------------------------------------------------
# What each cell that departs from the rota already there costs.  It sits below
# TIGHT_PENALTY (squeezing someone is never worth saving a change) and well
# above fairness, which moves between 25 and 60: that way no improvement in
# sharing can justify moving one extra shift.
CHANGE_PENALTY = 150.0

# --- Search engine -----------------------------------------------------------
ITERATIONS = 400_000
RESTARTS = 4               # how many different starting solutions are tried
# Base that VARIANT adds 7919 x n to.  The number itself does not matter: all
# that matters is that the result is reproducible.
SEED = 20260801

BLOCKS = ["MTW", "THU", "FRI", "SS", "PRE", "HOL"]
BLOCK_NAME = {
    "MTW": "M-T-W", "THU": "Thursday", "FRI": "Friday",
    "SS": "S-S", "PRE": "Pre-holiday", "HOL": "Holiday",
}


# =============================================================================
# 1b. READING "Options.txt"
# =============================================================================
#
# The options file exists so that whoever uses this never has to touch the code
# or the command line.  Format:  KEY = value,  and anything starting with # is
# a comment.

OPTIONS_FILE = "Options.txt"
OPTIONS_FILE_OLD = "Opciones.txt"          # what the file used to be called

# Every option is looked up through this table, so the Spanish keys the
# department already has in its Options.txt keep working.  First name wins when
# both are present.
OPTION_ALIASES = {
    "MONTH": ("MONTH", "MES", "SHEET", "HOJA"),
    "EXCEL FILE": ("EXCEL FILE", "FICHERO EXCEL", "EXCEL"),
    "VARIANT": ("VARIANT", "VARIANTE"),
    "DOCTORS ON WEEKENDS AND HOLIDAYS": ("DOCTORS ON WEEKENDS AND HOLIDAYS",
                                         "MEDICOS EN FINDES Y FESTIVOS"),
    "DOCTORS ON WEEKDAYS": ("DOCTORS ON WEEKDAYS", "MEDICOS ENTRE SEMANA"),
    "PREFERENCE WEIGHT": ("PREFERENCE WEIGHT", "PREFERENCES",
                          "IMPORTANCIA DE LAS PREFERENCIAS", "PREFERENCIAS"),
    "HOLIDAYS THIS MONTH": ("HOLIDAYS THIS MONTH", "HOLIDAYS",
                            "FESTIVOS DE ESTE MES", "FESTIVOS"),
    "HOLIDAYS IN OTHER MONTHS": ("HOLIDAYS IN OTHER MONTHS",
                                 "FESTIVOS DE OTROS MESES",
                                 "FESTIVOS DE MESES ANTERIORES"),
    "MONTHS ENDING ON A PRE-HOLIDAY": ("MONTHS ENDING ON A PRE-HOLIDAY",
                                       "MONTHS ENDING ON A PRE HOLIDAY",
                                       "LAST DAY IS PRE-HOLIDAY",
                                       "MESES QUE TERMINAN EN PREFESTIVO"),
    "YEAR": ("YEAR", "AÑO", "ANO", "ANIO"),
    "KEEP EXISTING ONES": ("KEEP EXISTING ONES", "KEEP THE ONES",
                           "RESPETAR LOS UNOS YA ESCRITOS", "RESPETAR LOS UNOS"),
    "MINIMUM GAP BETWEEN SHIFTS": ("MINIMUM GAP BETWEEN SHIFTS", "MINIMUM GAP",
                                   "SEPARACION MINIMA ENTRE GUARDIAS",
                                   "SEPARACION MINIMA"),
    "QUALITY": ("QUALITY", "CALIDAD"),
    "DRY RUN": ("DRY RUN", "PROBAR SIN GUARDAR"),
}

GREEN_LEVELS = {
    "NONE": 0.0, "NINGUNA": 0.0, "NADA": 0.0,
    "LOW": 0.15, "BAJA": 0.15,
    "NORMAL": 0.35, "MEDIUM": 0.35, "MEDIA": 0.35,
    "HIGH": 0.80, "ALTA": 0.80,
    "MAXIMUM": 1.50, "MAXIMA": 1.50, "VERY HIGH": 1.50, "MUY ALTA": 1.50,
}
QUALITY_LEVELS = {
    "FAST":    (150_000, 2), "RAPIDA": (150_000, 2),
    "NORMAL":  (400_000, 4),
    "HIGH":    (1_200_000, 6), "ALTA": (1_200_000, 6),
    "MAXIMUM": (3_000_000, 8), "MAXIMA": (3_000_000, 8),
}
YES_NO = {"YES": True, "Y": True, "SI": True, "S": True, "TRUE": True, "1": True,
          "NO": False, "N": False, "FALSE": False, "0": False}

AUTOMATIC = ("", "AUTOMATIC", "AUTO", "FREE", "AUTOMATICO", "LIBRE")


def _key(t):
    t = _norm(t).upper()
    t = t.replace(":", " ").replace("_", " ")
    return " ".join(t.split())


def read_options(path):
    """{normalised key: value}, or {} if the file does not exist."""
    if not os.path.exists(path):
        return {}
    text = None
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            with open(path, "r", encoding=encoding) as f:
                text = f.read()
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        with open(path, "r", encoding="utf-8", errors="replace") as f:
            text = f.read()
    op = {}
    for line in text.splitlines():
        if line.lstrip().startswith("#"):
            continue
        # A "#" mid-line only starts a comment if it stands ALONE (" # note").
        # That way a file name like "Rota #2.xlsx" is not cut in half and the
        # program does not end up looking for a file called "Rota".
        line = re.split(r"\s#(?:\s|$)", line, maxsplit=1)[0].strip()
        if not line:
            continue
        for sep in ("=", ":"):
            if sep in line:
                k, v = line.split(sep, 1)
                op[_key(k)] = v.strip()
                break
    return op


def opt(op, name):
    """The value of an option, looked up under any of its accepted names."""
    for alias in OPTION_ALIASES.get(name, (name,)):
        v = op.get(_key(alias))
        if v is not None:
            return v
    return None


def opt_present(op, name):
    return any(_key(a) in op for a in OPTION_ALIASES.get(name, (name,)))


class OptionError(Exception):
    pass


def _option_coverage(value, where):
    v = _key(value)
    if v in AUTOMATIC:
        return None
    if v in ("2", "3"):
        return int(v)
    raise OptionError("In Options.txt, '%s' can only be 2, 3 or AUTOMATIC "
                      "(you put '%s')." % (where, value))


def _option_other_holidays(value, sheetnames):
    """'Julio 26: 31; Septiembre: 1, 15'  ->  {'Julio 26 ': [31], ...}

    The sheet name is matched ignoring case and extra spaces: the real workbook
    has a tab called 'Julio 26 ', with a trailing space nobody can see and
    nobody is going to type in here.
    """
    out = {}
    for piece in value.split(";"):
        piece = piece.strip()
        if not piece:
            continue
        if ":" not in piece:
            raise OptionError(
                "In Options.txt, HOLIDAYS IN OTHER MONTHS is written "
                "'Sheet: days', and several sheets are separated with ';'.  For "
                "example:  Julio 26: 31; Septiembre: 1, 15   (you put '%s')."
                % piece)
        sheet, days = piece.split(":", 1)
        real = _real_sheet(sheet, sheetnames, "HOLIDAYS IN OTHER MONTHS")
        chosen = []
        for x in days.replace(",", " ").split():
            if not x.isdigit() or not (1 <= int(x) <= 31):
                raise OptionError(
                    "In Options.txt, under HOLIDAYS IN OTHER MONTHS, '%s' is "
                    "not a day of the month." % x)
            chosen.append(int(x))
        out[real] = sorted(set(chosen))
    return out


def _real_sheet(name, sheetnames, where):
    """The tab as it is really called, matching ignoring case and extra
    spaces."""
    key = " ".join(name.split()).lower()
    real = next((h for h in sheetnames
                 if " ".join(h.split()).lower() == key), None)
    if real is None:
        raise OptionError(
            "In Options.txt, %s mentions a sheet '%s' that does not exist in "
            "this workbook.  The sheets are: %s."
            % (where, name.strip(), ", ".join("'%s'" % h for h in sheetnames)))
    return real


def _option_sheet_list(value, sheetnames, where):
    """'Diciembre 26; abril 27'  ->  ['Diciembre 26', 'Abril 27']"""
    return [_real_sheet(piece, sheetnames, where)
            for piece in re.split(r"[;,]", value) if piece.strip()]


def _option_day_list(value, n_days, where):
    v = value.replace(";", ",").replace(" ", ",")
    days = []
    for piece in v.split(","):
        piece = piece.strip()
        if not piece:
            continue
        if not piece.isdigit() or not (1 <= int(piece) <= n_days):
            raise OptionError("In Options.txt, '%s' must be a list of days from "
                              "1 to %d separated by commas (you put '%s')."
                              % (where, n_days, value))
        days.append(int(piece))
    return sorted(set(days))


# =============================================================================
# 2. COLOURS
# =============================================================================
#
# Excel stores fills in three ways: direct RGB, theme colour (+tint) or indexed
# colour.  All three have to be resolved to a real RGB before they can be
# classified by hue.

OFFICE_THEME = {
    0: "FFFFFF", 1: "000000", 2: "E7E6E6", 3: "44546A", 4: "4472C4",
    5: "ED7D31", 6: "A5A5A5", 7: "FFC000", 8: "5B9BD5", 9: "70AD47",
    10: "0563C1", 11: "954F72",
}

FREE, GREEN, BLOCKED = "FREE", "GREEN", "BLOCKED"


@functools.lru_cache(maxsize=4)
def _theme_colours(xml):
    """{index: 'RRGGBB'} of a workbook's own theme, over Office's: the orange
    of Excel 2007-2010 has the index of today's green."""
    out = dict(OFFICE_THEME)
    try:
        scheme = next(e for e in ElementTree.fromstring(xml).iter()
                      if e.tag.endswith("}clrScheme"))
        # the file has dark before light, and the indexes light before dark
        for k, e in zip((1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11), scheme):
            v = e[0].get("lastClr") or e[0].get("val")
            if re.fullmatch("[0-9A-Fa-f]{6}", v or ""):
                out[k] = v
    except (ElementTree.ParseError, StopIteration, IndexError):
        pass                               # no theme to read: Office's
    return out


def _theme_of(cell):
    return _theme_colours(cell.parent.parent.loaded_theme or b"")


def _apply_tint(rgb, tint):
    """Excel lightens/darkens a theme colour with a 'tint' between -1 and 1."""
    if not tint:
        return rgb
    out = []
    for c in rgb:
        c /= 255.0
        c = c * (1 + tint) if tint < 0 else c * (1 - tint) + tint
        out.append(max(0, min(255, int(round(c * 255)))))
    return tuple(out)


def _rgb(hexa):
    return tuple(int(hexa[i:i + 2], 16) for i in (0, 2, 4))


def _resolve_colour(col, none_label, theme_default, theme):
    """(rgb|None, label).  `none_label` is the label for "there is no colour"."""
    if col is None:
        return None, none_label
    if col.type == "rgb":
        v = col.rgb
        if not isinstance(v, str) or v == "00000000":   # transparent
            return None, none_label
        v = v[-6:]
        return _rgb(v), "#" + v
    if col.type == "theme":
        t = float(col.tint or 0.0)
        rgb = _apply_tint(_rgb(theme.get(col.theme, theme_default)), t)
        return rgb, "theme%d" % col.theme + ("" if abs(t) < 0.005
                                             else " tint%+.2f" % t)
    if col.type == "indexed":
        from openpyxl.styles.colors import COLOR_INDEX
        try:
            return _rgb(COLOR_INDEX[col.indexed][-6:]), "idx%d" % col.indexed
        except Exception:
            return None, none_label
    return None, "unknown"


def cell_colour(cell):
    """Returns (rgb|None, readable label).  None = no fill."""
    f = cell.fill
    if f is None or f.patternType is None:
        return None, "no fill"
    return _resolve_colour(f.fgColor, "no fill", "FFFFFF", _theme_of(cell))


def font_colour(cell):
    """RGB of the FONT colour, or None if it cannot be resolved.

    Used for the VETOES: a 1 written in RED means "this person cannot do that
    day after all".  The normal font in these sheets is not FF000000 but theme
    1, which is why themes have to be resolved here too.
    """
    f = cell.font
    return _resolve_colour(f.color, None, "000000", _theme_of(cell))[0] \
        if f else None


def _hsv(rgb):
    """(hue in degrees, saturation, value)."""
    h, s, v = colorsys.rgb_to_hsv(*[x / 255.0 for x in rgb])
    return h * 360, s, v


def classify(rgb):
    """FREE (no colour / white / light grey), GREEN (preference) or BLOCKED.

    Excel's palest colours ("Lighter 80%") have a saturation of 5 to 15%, and
    a grey has under 2%.  From 75 degrees on, so that Excel's olive green, at
    79, is a green."""
    if rgb is None:
        return FREE
    h, s, v = _hsv(rgb)
    if s < 0.02 and v > 0.75:           # white or light grey -> not a colour
        return FREE
    if 75 <= h <= 175 and s >= 0.02 and v >= 0.15:
        return GREEN
    return BLOCKED


def is_red(rgb):
    """Pure/dark red.  Two uses: as a fill = HOLIDAY in the letter row; as the
    font of a 1 = VETO (that person cannot do that day after all)."""
    if rgb is None:
        return False
    h, s, v = _hsv(rgb)
    return (h <= 12 or h >= 350) and s >= 0.55 and v >= 0.35


def is_green(rgb):
    """Green.  As the FONT of a 1 it means an AGREED shift, arranged by hand:
    untouchable, whatever happens.  (As a fill, green is a different thing: a
    preference; classify() deals with that.)"""
    if rgb is None:
        return False
    h, s, v = _hsv(rgb)
    return 80 <= h <= 175 and s >= 0.25 and v >= 0.25


# =============================================================================
# 3. READING ONE MONTHLY SHEET
# =============================================================================

# Row labels that close the list of doctors.  Spanish ones included: they are
# what the real workbook says.
STOP_LABELS = {"total guardia", "total guardias", "deberia", "debería", "total",
               "totales", "suma", "sugerencia", "sugerencias", "should", "sum",
               "suggestion", "suggestions", "total shift", "total shifts"}
# Titles of the column with each person's number of shifts ("Nº preferencia",
# "Número de turnos").  Whole words, so PREFESTIVOS is not one of them.
QUOTA_TITLES = ("turnos", "numero", "preferencia", "preferencias", "shifts")
# The labels of the row with the per-day totals, which the program fills in.
TOTAL_LABELS = ("total guardia", "total guardias", "total shift", "total shifts")


def _norm(s):
    s = str(s).strip().lower()
    for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u")):
        s = s.replace(a, b)
    return s


def _starts_with_label(text, labels):
    """True if `text` begins with one of `labels`, compared as WHOLE words.

    Whole words, not startswith: "TOTAL GUARDIAS MES" begins with "total", but
    "Sumner, John" does not begin with "sum", nor "Shoulders" with "should".
    With startswith, a doctor with one of those surnames ended the list of
    doctors there and then, without a word.
    """
    words = re.findall(r"[^\W_]+", _norm(text))
    for label in labels:
        want = _norm(label).split()
        if words[:len(want)] == want:
            return True
    return False


def _count_in(c, where, what):
    """The whole number >= 0 in cell `c`, or None if it is empty.  A number
    typed as text ("3") counts.  Anything else -- "3 o 4", a formula, 2.5, -1,
    TRUE -- raises ValueError starting with `where`; `what` is what the number
    counts ("doctors for that day").  The workbook is opened without Excel's
    calculated values, so a formula cannot be read."""
    x = c.value
    if isinstance(x, str):
        x = x.strip()
        if re.fullmatch(r"\d+", x):
            x = int(x)
    if x is None or x == "":
        return None
    if isinstance(x, str) and x.startswith("="):
        raise ValueError(
            "%s holds a formula, %s.  I cannot work formulas out: type the "
            "number of %s instead, or leave the cell empty." % (where, x, what))
    if (not isinstance(x, (int, float)) or isinstance(x, bool)
            or not float(x).is_integer() or x < 0):
        raise ValueError(
            "%s holds '%s'.  Write the number of %s as a whole number, or "
            "leave the cell empty." % (where, x, what))
    return int(x)


def sheet_date(name):
    """Works out (year, month) from the sheet name: 'Julio 26 ' -> (2026, 7)."""
    if name in MANUAL_SHEET_DATE:
        return MANUAL_SHEET_DATE[name]
    t = _norm(name)
    month = next((m for k, m in MONTHS_ES.items() if k in t), None)
    if month is None:
        month = next((m for k, m in MONTHS_EN.items() if k in t), None)
    if month is None:
        return None
    # "08 Agosto 2026" starts with the month's number, not with the year: four
    # digits first, then two after the month's name, then two before it.
    y = re.search(r"(?<!\d)(\d{4})(?!\d)", t) \
        or re.search(r"[a-z]\D*(?<!\d)(\d{2})(?!\d)", t) \
        or re.search(r"(?<!\d)(?!%02d)(\d{2})(?!\d)" % month, t)
    if y:
        y = int(y.group(1))
        y += 2000 if y < 100 else 0
    else:
        # A sheet called just "Agosto" does not say the year; take it from
        # Options.txt.
        y = DEFAULT_YEAR
    return (y, month) if y else None


def _is_one(v):
    """Is it a shift?  A 1 typed in a cell with text format is one too."""
    return v == 1 or (isinstance(v, str) and v.strip() == "1")


def _is_day(v, day):
    """Is `v` the title of that day's column?  A number, the same typed as
    text, or a date that Excel shows as its day."""
    if isinstance(v, str):
        return re.fullmatch(r"\s*0?%d\s*" % day, v) is not None
    return (v.day if isinstance(v, _dt.date) else v) == day


class NotAMonth(ValueError):
    """The sheet has no usable grid of days: a cover page, a summary...

    Kept apart from every other ValueError because it is the ONLY problem the
    history may step over.  Anything else wrong in a sheet that does have the
    grid is a month read badly, and carrying on with it gives a wrong rota."""


class Sheet:
    """One monthly sheet, already interpreted: grid, colours, holidays, blocks."""

    # Spanish single letters (L M X J V S D) are what the workbook uses; the
    # two-letter English forms are accepted as well because they do not clash.
    LETTER_TO_DOW = {"L": 0, "M": 1, "X": 2, "J": 3, "V": 4, "S": 5, "D": 6,
                     "MO": 0, "TU": 1, "WE": 2, "TH": 3, "FR": 4,
                     "SA": 5, "SU": 6}

    def __init__(self, wb, name):
        self.wb, self.name = wb, name
        self.ws = wb[name]
        self._locate_grid()
        self._read_doctors()
        self._read_weekdays()
        self._read_holidays()
        self._read_colours()

    # -- structure -----------------------------------------------------------
    def _locate_grid(self):
        """Finds the row with the consecutive day numbers 1, 2, 3, ..."""
        ws = self.ws
        if ws not in self.wb.worksheets:
            raise NotAMonth("'%s' is a chart, not a sheet" % self.name)
        best = None
        for r in range(1, min(12, ws.max_row) + 1):
            for c0 in range(1, min(8, ws.max_column) + 1):
                n = 0
                while (c0 + n <= ws.max_column
                       and _is_day(ws.cell(row=r, column=c0 + n).value, n + 1)):
                    n += 1
                if n >= 28 and (best is None or n > best[2]):
                    best = (r, c0, n)
        if best is None:
            raise NotAMonth("I cannot find the row of day numbers in '%s'"
                            % self.name)
        self.day_row, self.col_day1, self.n_days = best
        if best[1] < 2:
            # Without at least one column to the left there is nowhere to read
            # the names from, and openpyxl would blow up with a "Row or column
            # values must be at least 1" that means nothing to anybody.
            # verify.py does not take it for a month either.
            raise NotAMonth(
                "In sheet '%s' the day numbers start in the first column, so "
                "there is no room for the names.  Insert two columns on the "
                "left: one for the names and, before it, one for each person's "
                "number of shifts." % self.name)
        self.name_col = self.col_day1 - 1
        self.quota_col = self._find_quota_col()

    def _find_quota_col(self):
        """The column with each person's number of shifts: the nearest one
        titled TURNOS, NÚMERO, PREFERENCIA(S) or SHIFTS, in the day row or the
        one above, first left of the names and then right of the last day.
        With no title, the column just left of the names (0 if there is
        none).  Right of the days there are also totals, and "TURNOS ESTE MES"
        or "TOTAL TURNOS" is not what each person is due."""
        ws = self.ws
        for c in [*range(self.name_col - 1, 0, -1),
                  *range(self.col_of(self.n_days) + 1, ws.max_column + 1)]:
            for r in (self.day_row - 1, self.day_row):
                v = ws.cell(row=r, column=c).value if r >= 1 else None
                if (isinstance(v, str) and _has_words(v, QUOTA_TITLES)
                        and (c < self.name_col or not _has_words(
                            v, ("total",) + SO_FAR_TITLES + MONTH_TITLES))):
                    return c
        return self.col_day1 - 2

    def col_of(self, day):
        return self.col_day1 + day - 1

    def _read_doctors(self):
        """Doctor rows + monthly quota (see _find_quota_col)."""
        ws = self.ws
        self.rows, self.names, self.quota = [], {}, {}
        r = self.day_row + 1
        empty = 0
        while r <= ws.max_row and empty < 3:
            v = ws.cell(row=r, column=self.name_col).value
            # 0 is what ='May'!B9 gives when that cell is empty
            if v in (None, 0) or not str(v).strip():
                empty += 1
                r += 1
                continue
            # The first words, not the whole label: "TOTAL GUARDIAS MES" closes
            # the list too.  Otherwise that row slipped in as if it were one
            # more doctor.
            if _starts_with_label(v, STOP_LABELS):
                break
            empty = 0
            self.rows.append(r)
            self.names[r] = str(v).strip()
            q = ws.cell(row=r, column=self.quota_col).value \
                if self.quota_col >= 1 else None
            if isinstance(q, str) and re.fullmatch(r"\s*\d+\s*", q):
                q = int(q)                 # a number typed as text
            self.quota[r] = (int(q) if isinstance(q, (int, float))
                             and not isinstance(q, bool)
                             and float(q).is_integer() else None)
            r += 1
        if not self.rows:
            raise ValueError("I cannot find any doctors in sheet '%s'" % self.name)
        # The NAME is what links each doctor to earlier months, so two rows with
        # the same name would silently merge: the history would add both up and
        # the carry-over from last month would be lost.
        seen = {}
        for r in self.rows:
            k = self.names[r]
            if k in seen:
                raise ValueError(
                    "Sheet '%s' has two rows with the same name, '%s' (rows %d "
                    "and %d).  The program uses the name to link with earlier "
                    "months, so they have to be different: add the initial of "
                    "the second surname, for instance."
                    % (self.name, k, seen[k], r))
            seen[k] = r
        self.total_row = self._find_row(*TOTAL_LABELS) or (self.rows[-1] + 1)

    def _find_row(self, *labels):
        ws = self.ws
        for r in range(self.day_row + 1, ws.max_row + 2):
            v = ws.cell(row=r, column=self.name_col).value
            if isinstance(v, str) and _starts_with_label(v, labels):
                return r
        return None

    def _read_weekdays(self):
        """dow[day] = 0..6 (Monday..Sunday).  From the letters if they are
        there, otherwise from the real date of the month."""
        ws = self.ws
        self.letter_row = None
        self.dow = {}
        if self.day_row > 1:
            fr = self.day_row - 1
            letters = [ws.cell(row=fr, column=self.col_of(d)).value
                       for d in range(1, self.n_days + 1)]
            ok = [l for l in letters
                  if isinstance(l, str) and l.strip().upper() in self.LETTER_TO_DOW]
            if len(ok) == self.n_days:
                self.letter_row = fr
                for d in range(1, self.n_days + 1):
                    self.dow[d] = self.LETTER_TO_DOW[
                        str(letters[d - 1]).strip().upper()]
                self._check_letters(letters)
        if not self.dow:
            f = sheet_date(self.name)
            if f is None:
                raise ValueError(
                    "Sheet '%s' has no letter row (L M X...) and I cannot work "
                    "out from its name what month and year it is.  Add the row "
                    "L M X J V S D above the numbers, or rename the sheet with "
                    "the month ('August 26'); if it already has the month and "
                    "only the year is missing, putting YEAR = 2026 in "
                    "Options.txt is enough." % self.name)
            y, m = f
            length = calendar.monthrange(y, m)[1]
            if self.n_days > length:
                raise ValueError(
                    "Sheet '%s' has %d day columns, but that month (%02d/%d) "
                    "only has %d.  Delete the extra columns, or add the letter "
                    "row (L M X J V S D) above the numbers and it will be read "
                    "from there." % (self.name, self.n_days, m, y, length))
            for d in range(1, self.n_days + 1):
                self.dow[d] = _dt.date(y, m, d).weekday()

    DAY_NAMES = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday",
                 "Saturday", "Sunday")

    def _check_letters(self, letters):
        """The letter row has to agree with the month in the sheet name.

        Copying last month's sheet and forgetting to change the letters is easy,
        and nothing else gives it away: every weekend lands on the wrong days,
        and with them the blocks and the weekend coverage.  If the month and
        year cannot be worked out (from the name, plus YEAR in Options.txt),
        there is nothing to compare with."""
        f = sheet_date(self.name)
        if f is None:
            return
        y, m = f
        length = calendar.monthrange(y, m)[1]
        for d in range(1, min(self.n_days, length) + 1):
            real = _dt.date(y, m, d).weekday()
            if self.dow[d] != real:
                month = next(k for k, v in MONTHS_EN.items() if v == m)
                raise ValueError(
                    "In sheet '%s' the letter row says day %d is a %s ('%s'), "
                    "but %d %s %d is a %s.  The letters (L M X J V S D) above "
                    "the day numbers do not match the month in the sheet name; "
                    "it usually happens when last month's sheet is copied and "
                    "the letters are left as they were.  Fix the letters, or "
                    "rename the sheet if it is the name that is wrong."
                    % (self.name, d, self.DAY_NAMES[self.dow[d]],
                       str(letters[d - 1]).strip(), d, month.capitalize(), y,
                       self.DAY_NAMES[real]))

    def _read_holidays(self):
        """Holidays = RED cells in the letter row.  Pre-holiday = the eve."""
        man = MANUAL_HOLIDAYS.get(self.name)
        if man is not None:
            self.holidays = set(man.get("holidays", []))
            pre = man.get("pre_holidays")
            self.pre_holidays = (set(pre) if pre is not None
                                 else self._derive_pre(self.holidays))
        else:
            found = set()
            if self.letter_row:
                for d in range(1, self.n_days + 1):
                    rgb, _ = cell_colour(self.ws.cell(row=self.letter_row,
                                                      column=self.col_of(d)))
                    if is_red(rgb):
                        found.add(d)
            self.holidays = found
            self.pre_holidays = self._derive_pre(found)
        if LAST_DAY_IS_PRE_HOLIDAY.get(self.name):
            if self.n_days not in self.holidays:
                self.pre_holidays.add(self.n_days)

    def _derive_pre(self, holidays):
        return {f - 1 for f in holidays if f - 1 >= 1 and (f - 1) not in holidays}

    def block(self, day):
        """Which block a day belongs to.  Holiday and pre-holiday are blocks of
        their own and beat the day of the week."""
        if day in self.holidays:
            return "HOL"
        if day in self.pre_holidays:
            return "PRE"
        w = self.dow[day]
        if w in (0, 1, 2):
            return "MTW"
        if w == 3:
            return "THU"
        if w == 4:
            return "FRI"
        return "SS"

    # -- contents ------------------------------------------------------------
    def _read_colours(self):
        """state[row][day] = FREE/GREEN/BLOCKED   and   fixed[row] = {days}"""
        self.state = {}
        self.fixed = {}
        self.vetoes = {}
        self.agreed = {}
        self.odd_reds = []
        self.palette = defaultdict(lambda: [0, None])
        # Of a merged range only the first cell has the colour: a holiday merged
        # over a week ruled out just its first day.
        first = {}
        for m in self.ws.merged_cells.ranges:
            for r in self.rows:
                if m.min_row <= r <= m.max_row:
                    for d in range(1, self.n_days + 1):
                        if m.min_col <= self.col_of(d) <= m.max_col:
                            first[r, d] = self.ws.cell(m.min_row, m.min_col)
        for r in self.rows:
            st, fx, vt, ag = {}, set(), set(), set()
            for d in range(1, self.n_days + 1):
                c = self.ws.cell(row=r, column=self.col_of(d))
                rgb, label = cell_colour(first.get((r, d), c))
                k = classify(rgb)
                st[d] = k
                self.palette[label][0] += 1
                self.palette[label][1] = k
                if _is_one(c.value):
                    fx.add(d)
                    # The FONT COLOUR of the 1 says where it came from:
                    #   RED   = veto, that person cannot do that day after all
                    #   GREEN = shift agreed by hand, untouchable
                    #   black = the program put it there, it can be moved
                    ink = font_colour(c)
                    if is_red(ink):
                        vt.add(d)
                    elif is_green(ink):
                        ag.add(d)
                elif c.value not in (None, "") and is_red(font_colour(c)):
                    self.odd_reds.append((self.names[r], d, c.value))
            self.state[r] = st
            self.fixed[r] = fx
            self.vetoes[r] = vt
            self.agreed[r] = ag

    def assignments(self):
        """Shifts actually written in the sheet (for the history)."""
        out = {}
        for r in self.rows:
            out[r] = {d for d in range(1, self.n_days + 1)
                      if _is_one(self.ws.cell(row=r,
                                              column=self.col_of(d)).value)}
        return out

    def should_row_values(self):
        """Reads the 'Should' row if the sheet has one: {day: n_doctors}.

        An empty cell leaves that day to Options.txt.  Anything else that is
        not a whole number is an error: "3 o 4", a formula or a 2.5 used to be
        skipped without a word, and that day quietly fell back to Options.txt.
        A number typed as text ("3") is fine."""
        r = self._find_row("deberia") or self._find_row("should")
        if r is None:
            return {}
        out = {}
        for d in range(1, self.n_days + 1):
            c = self.ws.cell(row=r, column=self.col_of(d))
            where = ("In sheet '%s', cell %s of the 'Should' row (day %d)"
                     % (self.name, c.coordinate, d))
            x = _count_in(c, where, "doctors for that day")
            if x is None:
                continue
            if x > len(self.rows):
                raise ValueError(
                    "%s asks for %d doctors, but the sheet only has %d."
                    % (where, x, len(self.rows)))
            out[d] = x
        return out

    def palette_summary(self):
        lines = []
        for label, (n, k) in sorted(self.palette.items(), key=lambda x: -x[1][0]):
            lines.append("   %-22s %4d cells -> %s" % (label, n, k))
        return "\n".join(lines)


# =============================================================================
# 4. HISTORY ("SO FAR")
# =============================================================================

def starting_totals(sheet):
    """What each person had done BEFORE the month in `sheet`, read from its
    SO FAR table minus its THIS MONTH table.

    Only the first month of the workbook is read like this.  For a sheet used
    on its own, that is the month being computed; in a workbook, it is what
    happened before the workbook began.  Every later month counts its 1s.

    SO FAR includes the month it sits in: the program writes it that way, and
    so do the formulas of the real workbook.  Read on its own, the first run
    would see the totals before the month and a second run those totals plus
    the month.  SO FAR minus THIS MONTH is right both times, because the
    program writes the two together.  A THIS MONTH that does not match the 1s
    in the grid means a sheet copied from last month, or 1s changed by hand
    after a run.  There is no telling which, so it stops and asks.

    A SO FAR table with no THIS MONTH table is the totals before the month.
    It used to stop the program, though a sheet that only has SO FAR is the
    simplest one to fill in.  write_rota leaves that table as it is: adding
    the month to it with nowhere to say so would count it twice next time.

    Returns (hist, total, notes): {name: {block: n}}, {name: n} and lines for
    the screen.  None if the sheet has no SO FAR table.  A person whose SO FAR
    row is empty has no history, like a newcomer."""
    month_col, running_col = locate_columns(sheet)
    if not running_col:
        return None
    so_name, tm_name = "SO FAR (HASTA AHORA)", "THIS MONTH (ESTE MES)"

    def label(k):
        return BLOCK_NAME.get(k, k)

    missing = [label(k) for k in running_col if k not in month_col]
    if month_col and missing:
        raise ValueError(
            "Sheet '%s' has a %s table, and the %s table next to it is missing "
            "%s.  Add those columns to it, or take the %s table out: %s on its "
            "own is read as the totals before this month."
            % (sheet.name, so_name, tm_name, ", ".join(missing), tm_name,
               so_name))
    ws = sheet.ws
    asg = sheet.assignments()
    hist, total, odd = {}, {}, []
    subtracted = False
    for r in sheet.rows:
        who = sheet.names[r]

        def read(cols, k, table):
            c = ws.cell(row=r, column=cols[k])
            return _count_in(c, "In sheet '%s', cell %s of the %s table (%s, "
                             "%s)" % (sheet.name, c.coordinate, table, who,
                                      label(k)), "shifts")

        so = dict((k, read(running_col, k, so_name)) for k in running_col)
        tm = dict((k, read(month_col, k, tm_name)) for k in month_col)
        if all(v is None for v in so.values()):
            continue
        before = {}
        for k in running_col:
            before[k] = (so[k] or 0) - (tm.get(k) or 0)
            if before[k] < 0:
                raise ValueError(
                    "In sheet '%s', %s has %d %s shifts in %s but %d in %s.  "
                    "%s includes this month, so it cannot be smaller."
                    % (sheet.name, who, so[k] or 0, label(k), so_name,
                       tm[k], tm_name, so_name))
        blocks = dict((b, before.get(b, 0)) for b in BLOCKS)
        t = before["TOTAL"] if so.get("TOTAL") is not None \
            else sum(blocks.values())
        # TOTAL may hold shifts no column shows, even with every block column
        # there (a real HASTA AHORA does), but never fewer than they do
        if t < sum(blocks.values()):
            raise ValueError(
                "In sheet '%s', the %s row of %s does not add up: before this "
                "month the blocks come to %d shifts, more than its TOTAL of %d."
                % (sheet.name, so_name, who, sum(blocks.values()), t))
        if any(v is not None for v in tm.values()):
            subtracted = True
            this_month = (tm["TOTAL"] if tm.get("TOTAL") is not None
                          else sum(v or 0 for k, v in tm.items()
                                   if k != "TOTAL"))
            if this_month != len(asg[r]):
                odd.append("%s: THIS MONTH says %d, the row has %d (SO FAR "
                           "minus THIS MONTH: %d)"
                           % (who, this_month, len(asg[r]), t))
        hist[who], total[who] = blocks, t
    if odd:
        raise ValueError(
            "In sheet '%s', the %s table does not match the 1s in the grid, so "
            "I cannot tell what the %s table means:\n       - %s\n     If this "
            "sheet started as a copy of last month's, empty the THIS MONTH "
            "table: SO FAR then counts as the totals before this month.  If "
            "you changed 1s by hand after the program filled the month, put "
            "the totals before this month in SO FAR (the last number on each "
            "line above) and empty THIS MONTH."
            % (sheet.name, tm_name, so_name, "\n       - ".join(odd)))
    notes = ["history before '%s': its SO FAR table%s, %d %s with %d shifts"
             % (sheet.name, " minus THIS MONTH" if subtracted else "",
                len(total), "person" if len(total) == 1 else "people",
                sum(total.values()))]
    if not month_col:
        notes.append("there is no THIS MONTH table, so SO FAR is the totals "
                     "before '%s'" % sheet.name)
    lacking = [BLOCK_NAME[b] for b in BLOCKS if b not in running_col]
    if total and lacking:
        notes.append("the SO FAR table has no %s column%s: before '%s' those "
                     "count as 0%s" % (" or ".join(lacking),
                                       "s" if len(lacking) > 1 else "",
                                       sheet.name,
                                       ", and their shifts only in each "
                                       "person's total"
                                       if "TOTAL" in running_col else ""))
    else:
        extra = sum(1 for w in total if total[w] > sum(hist[w].values()))
        if extra:
            notes.append("for %d %s the TOTAL is bigger than the blocks: the "
                         "shifts no column shows count only in the total"
                         % (extra, "person" if extra == 1 else "people"))
    return hist, total, notes


def add_history(hist, total, start):
    """Adds the result of starting_totals() to the running totals."""
    for who, blocks in start[0].items():
        for b in BLOCKS:
            hist[who][b] += blocks[b]
    for who, t in start[1].items():
        total[who] += t


def build_history(wb, earlier_sheets, verbose=False, notes=None):
    """Recomputes the running totals per doctor and block from earlier sheets.

    It does not trust the workbook's own formulas: in 'Julio 26 ' rows 25-29 are
    crossed over and some of the sums point at the wrong cell.  The only table
    it reads is the SO FAR of the first month, for what came before it (see
    starting_totals); if no earlier sheet is a month, the caller reads the one
    being computed.  Lines about that go into `notes`, if given.

    Returns (hist, total, last, skipped):
      last    = the last monthly sheet that could be read, which is the one the
                cross-month gap is counted against.  None if there is none.
      skipped = [(name, reason)] for the sheets that are not a month.  A real
                workbook usually carries cover pages, templates or yearly
                summaries; the program blowing up on those was a bug, not a
                warning.

    Only a sheet with no grid of days counts as "not a month".  A sheet that
    has the grid and fails for any other reason (two rows with the same name,
    say) raises ValueError: skipping it linked the gap to the month before it
    and left it out of the history, all behind a one-line warning.
    """
    hist = defaultdict(lambda: dict((b, 0) for b in BLOCKS))
    total = defaultdict(int)
    detail = []
    last = None
    skipped = []
    said = []
    for name in earlier_sheets:
        try:
            h = Sheet(wb, name)
            # the first month's SO FAR table, if any, says what came before
            start = starting_totals(h) if last is None else None
        except NotAMonth as e:
            skipped.append((name, str(e).split(".")[0]))
            continue
        except ValueError as e:
            raise ValueError(
                "%s  That sheet comes before the month being computed, so it "
                "counts for the history and for the gap with last month: fix "
                "it and run again.  If it is not a month at all, move it after "
                "the month being computed." % e)
        if start:
            add_history(hist, total, start)
            said.extend(start[2])
        last = h
        asg = h.assignments()
        n = 0
        for r in h.rows:
            who = h.names[r]
            for d in asg[r]:
                hist[who][h.block(d)] += 1
                total[who] += 1
                n += 1
        detail.append((name, n, sorted(h.holidays), sorted(h.pre_holidays)))
    if notes is not None:
        notes.extend(said)
    if verbose:
        for m in said:
            print("   " + m)
        for name, n, f, p in detail:
            print("   %-14s %3d shifts  holidays=%s pre-holidays=%s"
                  % (name, n, f, p))
    return hist, total, last, skipped


def gap_link(prev_sheet, name):
    """(sheet the cross-month gap is counted against, note) for month `name`.

    `prev_sheet` is the last earlier month build_history could read.  It only
    counts for the gap if it is the month just before: with 'Junio 26' followed
    by 'Agosto 26' (July missing), the end of June said nothing about August,
    yet June 29-30 ruled out August 1-2.  When both names give month and year
    and they are not consecutive, the link is dropped and `note` says why.  If
    either date cannot be worked out, the link stays as it was.
    """
    if prev_sheet is None:
        return None, None
    before, now = sheet_date(prev_sheet.name), sheet_date(name)
    if before is None or now is None:
        return prev_sheet, None
    if (now[0] * 12 + now[1]) - (before[0] * 12 + before[1]) == 1:
        return prev_sheet, None
    y, m = (now[0], now[1] - 1) if now[1] > 1 else (now[0] - 1, 12)
    month = next(k for k, v in MONTHS_EN.items() if v == m).capitalize()
    return None, ("The last month before '%s' is '%s', not %s %d, so I am not "
                  "applying the gap with last month: the end of '%s' does not "
                  "rule out any day at the start of '%s'.  If %s %d has a "
                  "sheet, put it just before '%s' and run again."
                  % (name, prev_sheet.name, month, y, prev_sheet.name, name,
                     month, y, name))


# =============================================================================
# 5. MODEL OF THE MONTH TO SOLVE
# =============================================================================

CheckError = namedtuple("CheckError", "text about_gap")


def rota_gap(sheet, prev_sheet):
    """The smallest gap the sheet already contains, as it stands.

    Needed for touch-ups: if the month was generated with the gap relaxed to 2,
    touching it up while demanding 3 would force undoing shifts that had already
    been signed off, and the touch-up would stop being minimal.  It is measured
    on what is written, before filtering by colour, so that nothing escapes.
    """
    worst = IDEAL_GAP
    live = {}
    for r in sheet.rows:
        live[r] = sorted(d for d in sheet.fixed[r]
                         if d not in sheet.vetoes.get(r, ()))
        for a, b in zip(live[r], live[r][1:]):
            worst = min(worst, b - a)
    if prev_sheet is not None:
        np_ = prev_sheet.n_days
        asg = prev_sheet.assignments()
        by_name = {prev_sheet.names[r]: asg[r] for r in prev_sheet.rows}
        for r in sheet.rows:
            for p in by_name.get(sheet.names[r], ()):
                for d in live[r]:
                    worst = min(worst, (np_ - p) + d)
    return max(ABSOLUTE_MIN_GAP, min(IDEAL_GAP, worst))


class Problem:
    def __init__(self, sheet, prev_sheet, hist, histT, keep_ones=True,
                 gap=None, touchup=None):
        self.gap = IDEAL_GAP if gap is None else gap
        self.relaxed = self.gap < IDEAL_GAP
        # True = the gap comes from the rota that was already there (a
        # touch-up), not from the month having no solution.  It changes what the
        # report says, which otherwise accused the month of something that had
        # not happened.
        self.gap_inherited = False
        self.h = sheet
        self.N = sheet.n_days
        self.rows = sheet.rows
        self.names = [sheet.names[r] for r in self.rows]
        self.M = len(self.rows)
        self.warnings = []

        # --- monthly quota -------------------------------------------------
        self.req = []
        for r in self.rows:
            c = sheet.quota[r]
            if c is None:
                self.warnings.append(
                    "%s has no number of shifts; assuming 0." % sheet.names[r])
                c = 0
            self.req.append(c)

        # --- vetoes (ones in red) and touch-up mode -------------------------
        #
        # TOUCH-UP MODE: the sheet is already solved and somebody has marked in
        # red a 1 they cannot do after all.  Instead of recomputing the whole
        # month, we start from the rota that is already there and change the
        # MINIMUM: no 1 is nailed down (otherwise there would be no room to
        # rearrange), but moving one costs CHANGE_PENALTY, so only what is
        # strictly needed moves.
        self.vetoes = [set(sheet.vetoes.get(r, ())) for r in self.rows]
        # Touching up is the opposite of recomputing: if starting from scratch
        # has been explicitly asked for, that wins, and all that is left of the
        # veto is "that person cannot do that day".
        self.touchup = (any(self.vetoes) and keep_ones
                        if touchup is None else touchup)
        self.previous = [set(sheet.fixed[r]) - self.vetoes[idx]
                         for idx, r in enumerate(self.rows)]
        if not self.touchup:
            self.previous = [set() for _ in self.rows]

        # --- AGREED shifts (the ones in green) -----------------------------
        # They are untouchable ALWAYS: when touching up, when recomputing the
        # whole month, and even with KEEP EXISTING ONES = NO.  That option only
        # rules over the unmarked 1s, which are the ones the program put there.
        self.agreed = [set(sheet.agreed.get(r, ())) - self.vetoes[idx]
                       for idx, r in enumerate(self.rows)]

        # --- availability, greens, fixed -----------------------------------
        self.avail, self.green, self.fixed = [], [], []
        for idx, r in enumerate(self.rows):
            st = sheet.state[r]
            if self.touchup:
                # only the agreed ones are nailed down; the rest are movable but
                # sticky (each change costs CHANGE_PENALTY)
                fx = set(self.agreed[idx])
            elif keep_ones:
                fx = set(sheet.fixed[r]) - self.vetoes[idx]
            else:
                fx = set(self.agreed[idx])
            a = {d for d in range(1, self.N + 1) if st[d] in (FREE, GREEN)}
            for d in (self.previous[idx] if self.touchup else fx):
                if d not in a:
                    self.warnings.append(
                        "%s has a hand-written 1 on day %d over a coloured "
                        "cell; the 1 wins (hard constraint 4)."
                        % (sheet.names[r], d))
                    a.add(d)
            a -= self.vetoes[idx]      # the veto beats everything else
            self.previous[idx] &= a
            self.agreed[idx] &= a
            self.green.append({d for d in range(1, self.N + 1) if st[d] == GREEN})
            self.fixed.append(fx)
            self.avail.append(a)

        # --- carry-over from last month (gap >= self.gap days) -------------
        # `carry`        = genuinely forbidden, at whatever level is in use.
        # `carry_ideal`  = what would be forbidden at the normal gap.  If
        #   nothing has been relaxed, the two are the same.
        # `carry_forgiven` = days that clash with last month but are allowed
        #   through because they carry a hand-written 1.  They are kept apart so
        #   they can be excused from the check WITHOUT destroying the evidence:
        #   they stay in `carry_ideal`, so tight_pairs() keeps listing them.
        #   They used to be deleted from both, and the program ended up
        #   announcing "OK 5, nobody repeats within 3 days" with two shifts back
        #   to back.
        self.carry = [set() for _ in range(self.M)]
        self.carry_ideal = [set() for _ in range(self.M)]
        self.carry_forgiven = [set() for _ in range(self.M)]
        if prev_sheet is not None:
            np_ = prev_sheet.n_days
            asg = prev_sheet.assignments()
            by_name = {prev_sheet.names[r]: asg[r] for r in prev_sheet.rows}
            for idx, who in enumerate(self.names):
                for p in by_name.get(who, ()):
                    for d in range(1, self.N + 1):
                        dist = (np_ - p) + d
                        if dist < self.gap:
                            self.carry[idx].add(d)
                        if dist < IDEAL_GAP:
                            self.carry_ideal[idx].add(d)
            for idx in range(self.M):
                for d in sorted(self.carry[idx]):
                    if d in self.fixed[idx]:
                        self.warnings.append(
                            "%s: the 1 on day %d clashes with their shift at the "
                            "end of last month; I am respecting it anyway, but "
                            "it is listed at the end as a tight shift."
                            % (self.names[idx], d))
                        self.carry[idx].discard(d)
                        self.carry_forgiven[idx].add(d)
                self.avail[idx] -= self.carry[idx]

        for idx in range(self.M):
            self.previous[idx] &= self.avail[idx]
            self.agreed[idx] &= self.avail[idx]
        self.avail_l = [sorted(a) for a in self.avail]
        # bit mask of the starting rota, to count changes in O(1)
        self.previous_mask = [0] * self.M
        for idx in range(self.M):
            for d in self.previous[idx]:
                self.previous_mask[idx] |= 1 << d

        # --- blocks --------------------------------------------------------
        self.day_block = [None] + [sheet.block(d) for d in range(1, self.N + 1)]
        self.bidx = {b: i for i, b in enumerate(BLOCKS)}
        self.bd = [0] + [self.bidx[self.day_block[d]] for d in range(1, self.N + 1)]

        # --- history -------------------------------------------------------
        # Read with .get: hist and histT are defaultdicts and looking them up by
        # key would create the entry, so the "this one appears in no earlier
        # month" warning was lost the second time a Problem was built (when
        # touching up, or when lowering the gap).
        if histT:
            newcomers = [n for n in self.names if n not in histT]
            if newcomers:
                self.warnings.append(
                    "I cannot find any history for %s: counted as having 0 "
                    "previous shifts, so the fair share will come out skewed.  "
                    "If they are new that is normal; if not, the name is almost "
                    "certainly spelled differently in some earlier sheet (an "
                    "accent, an extra space)." % ", ".join(newcomers))
        zero = dict((b, 0) for b in BLOCKS)
        self.hist = [[hist.get(n, zero)[b] for b in BLOCKS] for n in self.names]
        self.T = [histT.get(n, 0) + self.req[i] for i, n in enumerate(self.names)]

        # --- coverage required each day -------------------------------------
        self.dmin = [0] * (self.N + 1)
        self.dmax = [0] * (self.N + 1)
        should = sheet.should_row_values() if USE_SHOULD_ROW else {}
        # The sheet's "Should" row OVERRIDES whatever Options.txt says.  That is
        # deliberate (it allows fine-tuning a single day), but it is invisible:
        # if the sheet was made by duplicating another month, it comes along
        # unnoticed and then the program complained about a coverage the user
        # had not asked for.  So when it is there, make it visible.
        #
        # Its numbers are taken exactly as written, even outside MIN_PER_DAY
        # and MAX_PER_DAY: Junio asks for 4 on its first five days.  They used
        # to be squeezed into that range, so a 4 became a 3 without a word.
        self.should = should
        self.uses_should_row = bool(should)
        if should:
            used = sorted(should)
            against = [d for d in used
                       if COVERAGE_BY_BLOCK.get(self.day_block[d]) is not None
                       and should[d] != COVERAGE_BY_BLOCK[self.day_block[d]]]
            self.warnings.append(
                "the sheet has a 'Should' row and its numbers OVERRIDE "
                "Options.txt: it pins the coverage of %d day(s)." % len(used))
            if against:
                self.warnings.append(
                    "CAREFUL: %s the 'Should' row asks for a coverage different "
                    "from the one you put in Options.txt, and the sheet wins.  "
                    "If that row is a copy from another month, delete it."
                    % ("on day %d" % against[0] if len(against) == 1
                       else "on days " + ", ".join(str(x) for x in against)))
            outside = defaultdict(list)
            for d in used:
                if not MIN_PER_DAY <= should[d] <= MAX_PER_DAY:
                    outside[should[d]].append(str(d))
            if outside:
                self.warnings.append(
                    "the 'Should' row asks for %s, outside the usual %d to %d "
                    "doctors a day.  I am following it exactly."
                    % ("; ".join("%d on day%s %s" % (n, "s" if len(ds) > 1
                                                       else "", ", ".join(ds))
                                 for n, ds in sorted(outside.items())),
                       MIN_PER_DAY, MAX_PER_DAY))
        for d in range(1, self.N + 1):
            if d in should:
                self.dmin[d] = self.dmax[d] = should[d]
                continue
            target = COVERAGE_BY_BLOCK.get(self.day_block[d])
            if target is None:
                self.dmin[d], self.dmax[d] = MIN_PER_DAY, MAX_PER_DAY
            elif isinstance(target, tuple):
                self.dmin[d], self.dmax[d] = target
            else:
                target = max(MIN_PER_DAY, min(MAX_PER_DAY, int(target)))
                self.dmin[d] = self.dmax[d] = target

        # --- neighbourhood masks (days forbidden around a given one) --------
        # `vec`       = what the gap in use genuinely forbids.
        # `vec_ideal` = what the normal gap would forbid; used to count (and
        #               penalise) the pairs left tight when relaxing was needed.
        def _masks(k):
            v = [0] * (self.N + 2)
            for d in range(1, self.N + 1):
                m = 0
                for o in range(1, k):
                    for x in (d - o, d + o):
                        if 1 <= x <= self.N:
                            m |= 1 << x
                v[d] = m
            return v

        self.vec = _masks(self.gap)
        self.vec_ideal = self.vec if not self.relaxed else _masks(IDEAL_GAP)

    # -- checks before searching ---------------------------------------------
    def forced_days(self, i):
        """Days that appear in EVERY valid rota for doctor i.

        Hand-written ones are, by definition.  And on top of that, if taking a
        day away leaves no room for their shifts (because of the colours and
        the gap in use), that day is compulsory too even though nothing is
        written: no rota of theirs can avoid it.
        """
        forced = set(self.fixed[i])
        if self.req[i] <= 0:
            return forced
        A = self.avail_l[i]
        if max_shifts(A, self.fixed[i], self.gap) < self.req[i]:
            return forced        # already impossible on its own; check() says so
        for d in A:
            if d in forced:
                continue
            A2 = [x for x in A if x != d]
            if max_shifts(A2, self.fixed[i], self.gap) < self.req[i]:
                forced.add(d)
        return forced

    def check(self):
        """A list of CheckError.  `about_gap` marks the ones that could go away
        if the minimum gap were lowered; relaxing does not fix the rest, so
        there is no point retrying."""
        errors = []

        def err(text, about_gap=False):
            errors.append(CheckError(text, about_gap))

        for i in range(self.M):
            mx = max_shifts(self.avail_l[i], self.fixed[i], self.gap)
            if self.req[i] > mx:
                err("IMPOSSIBLE: %s needs %d shifts but at most %d fit "
                    "(free days: %s)" %
                    (self.names[i], self.req[i], mx,
                     ", ".join(str(d) for d in self.avail_l[i]) or "none"),
                    # only the gap narrows this; if they do not fit even as
                    # separate days it is the colours, and there is no fixing it
                    about_gap=(len(self.avail_l[i]) >= self.req[i]))
            if self.req[i] < 0:
                err("IMPOSSIBLE: %s has %d shifts; that cannot be a negative "
                    "number." % (self.names[i], self.req[i]))
            if len(self.fixed[i]) > self.req[i]:
                err("IMPOSSIBLE: %s has %d hand-written ones but is only due "
                    "%d shifts." % (self.names[i], len(self.fixed[i]), self.req[i]))
            fj = sorted(self.fixed[i])
            for a, b in zip(fj, fj[1:]):
                if b - a < self.gap:
                    both = a in self.agreed[i] and b in self.agreed[i]
                    err("IMPOSSIBLE: %s has %s on days %d and %d, and there have "
                        "to be %d days between two shifts." %
                        (self.names[i],
                         "two agreed shifts (in green)" if both
                         else "hand-written ones", a, b, self.gap),
                        about_gap=True)
        tot = sum(self.req)
        smin = sum(self.dmin[1:])
        smax = sum(self.dmax[1:])
        if tot < smin:
            err("IMPOSSIBLE: there are %d shifts to share out, but the doctors "
                "asked for each day add up to at least %d.  Give somebody more "
                "shifts, or ask for fewer doctors a day." % (tot, smin))
        if tot > smax:
            err("IMPOSSIBLE: there are %d shifts to share out, but at most %d "
                "fit.  Give somebody fewer shifts, or ask for more doctors a "
                "day." % (tot, smax))
        for d in range(1, self.N + 1):
            free = sum(1 for i in range(self.M) if d in self.avail[i])
            if free < self.dmin[d]:
                err("IMPOSSIBLE: day %d needs %d doctors and only %d can work "
                    "it." % (d, self.dmin[d], free))

        # --- too many hand-written ones on the same day ---------------------
        for d in range(1, self.N + 1):
            who = [self.names[i] for i in range(self.M) if d in self.fixed[i]]
            if len(who) > self.dmax[d]:
                err("IMPOSSIBLE: day %d has %d hand-written ones (%s) and the "
                    "maximum per day is %d.  Delete one of them."
                    % (d, len(who), ", ".join(who), self.dmax[d]))

        # --- days that more doctors are forced into than fit ----------------
        #
        # A heavily crossed-out doctor may have no way of arranging their shifts
        # that avoids a given day.  If several of those coincide on that day,
        # plus the hand-written ones, and they add up to more than the maximum,
        # there is NO solution: VARIANT and QUALITY make no difference.  Without
        # this check the program just searched in vain and then suggested
        # exactly those two things, which are the only ones that do not help.
        forced_on = defaultdict(list)
        for i in range(self.M):
            for d in self.forced_days(i):
                forced_on[d].append(i)
        for d in sorted(forced_on):
            who = forced_on[d]
            if len(who) <= self.dmax[d]:
                continue
            lines = []
            for i in who:
                if d in self.fixed[i]:
                    lines.append("%s: has a hand-written 1" % self.names[i])
                else:
                    lines.append(
                        "%s: needs %d shifts and, with the days they have free "
                        "(%s) and the %d-day gap, EVERY possible rota of "
                        "theirs goes through day %d" %
                        (self.names[i], self.req[i],
                         ", ".join(str(x) for x in self.avail_l[i]),
                         self.gap, d))
            loose = [self.names[i] for i in who if d not in self.fixed[i]]
            fix = ("Fix it by removing one of the hand-written ones on day %d, "
                   "or by freeing up another day for %s."
                   % (d, " or ".join(loose))) if loose else \
                  ("Fix it by removing one of those ones on day %d." % d)
            err("IMPOSSIBLE: on day %d, %d doctors have to work no matter what, "
                "but the maximum is %d:\n       - %s\n     %s" %
                (d, len(who), self.dmax[d], "\n       - ".join(lines), fix),
                # forced days come from the gap: loosening it releases them
                about_gap=bool(loose))
        return errors


def _max_table(A, forced, gap=IDEAL_GAP):
    """DP: M[k] = maximum shifts selectable in A[k:] (including every forced
    day), respecting a gap >= `gap`.  minF[k] = forced days remaining."""
    n = len(A)
    NEG = -10 ** 6
    M = [NEG] * (n + 1)
    M[n] = 0
    minF = [0] * (n + 1)
    jump = [n] * n
    for k in range(n - 1, -1, -1):
        minF[k] = minF[k + 1] + (1 if A[k] in forced else 0)
        j = k + 1
        while j < n and A[j] < A[k] + gap:
            j += 1
        jump[k] = j
        # jumping from A[k] to A[j] must not step over any forced day
        gap_ok = not any(A[k] < f < (A[j] if j < n else 10 ** 6) for f in forced)
        take = (1 + M[j]) if gap_ok else NEG
        skip = M[k + 1] if A[k] not in forced else NEG
        M[k] = max(take, skip)
    return M, minF, jump


def max_shifts(A, forced, gap=IDEAL_GAP):
    if not A:
        return 0
    M, _, _ = _max_table(A, forced, gap)
    return max(0, M[0])


def random_days(A, forced, need, rng, greens=(), gap=IDEAL_GAP):
    """Picks exactly `need` days from A, with a gap >= `gap`, including the
    forced ones.  Returns None if that is not possible."""
    if need == 0 and not forced:
        return []
    M, minF, jump = _max_table(A, forced, gap)
    n = len(A)
    if not (minF[0] <= need <= M[0]):
        return None
    chosen, k = [], 0
    while k < n and need >= 0:
        if need == 0 and minF[k] == 0:
            break
        j = jump[k]
        gap_ok = not any(A[k] < f < (A[j] if j < n else 10 ** 6) for f in forced)
        can_take = (need >= 1 and gap_ok and 1 + M[j] >= need
                    and 1 + minF[j] <= need)
        can_skip = (A[k] not in forced and M[k + 1] >= need
                    and minF[k + 1] <= need)
        if can_take and can_skip:
            # probability proportional to how tight it is + a nudge for greens
            p = need / max(1.0, M[k])
            if A[k] in greens:
                p *= 1.8
            p = max(0.15, min(0.85, p))
            take = rng.random() < p
        elif can_take:
            take = True
        elif can_skip:
            take = False
        else:
            return None
        if take:
            chosen.append(A[k])
            need -= 1
            k = j
        else:
            k += 1
    return chosen if need == 0 else None


# =============================================================================
# 6. SOLVER  (simulated annealing in pure Python)
# =============================================================================
#
# The idea: the HARD per-doctor constraints (exact quota, colours, fixed ones,
# 3-day gap) are ALWAYS maintained as an invariant -- no move can break them.
# The only thing that can be wrong during the search is the number of doctors
# per day, which is penalised very heavily and ends up at zero.
#
# The fairness term is evaluated in O(6) by expanding the square:
#     sum_i (C_ib - T_i*p_b)^2  =  A_b - 2*p_b*B_b + p_b^2*K
# with A_b = sum_i C_ib^2,  B_b = sum_i C_ib*T_i,  K = sum_i T_i^2 (constant).

COVERAGE_PENALTY = 5000.0
NB = len(BLOCKS)


def _bits(x):
    """How many bits are set.  The masks here have 4 at most."""
    return bin(x).count("1")


def _day_penalty(pr, d, x):
    if x < pr.dmin[d]:
        return (pr.dmin[d] - x) ** 2
    if x > pr.dmax[d]:
        return (x - pr.dmax[d]) ** 2
    return 0


class State:
    def __init__(self, pr):
        self.pr = pr
        M, N = pr.M, pr.N
        self.u = [1.0 / t if (FAIRNESS_NORMALISATION == "per_doctor" and t)
                  else 1.0 for t in pr.T]
        # K = sum_i u_i * T_i^2.  Constant, and the same for all 6 blocks.
        self.K = [sum(self.u[i] * pr.T[i] ** 2 for i in range(M))] * NB
        self.weights = [BLOCK_WEIGHT[b] for b in BLOCKS]
        self.total_T = float(sum(pr.T)) or 1.0
        self.reset()

    def reset(self):
        pr = self.pr
        M, N = pr.M, pr.N
        self.mask = [0] * M
        self.days = [set() for _ in range(M)]
        self.load = [0] * (N + 2)
        self.C = [list(pr.hist[i]) for i in range(M)]
        self.A = [0.0] * NB
        self.B = [0.0] * NB
        self.tot = [0.0] * NB
        for i in range(M):
            for b in range(NB):
                self.A[b] += self.u[i] * self.C[i][b] ** 2
                self.B[b] += self.u[i] * self.C[i][b] * pr.T[i]
                self.tot[b] += self.C[i][b]
        self.pen = sum(_day_penalty(pr, d, 0) for d in range(1, N + 1))
        self.greens = 0
        self.tight = 0
        # cells that differ from the starting rota.  It begins worth "all of the
        # previous rota", because nothing has been placed yet, and comes down as
        # each shift is put back where it was.
        self.changes = sum(len(s) for s in pr.previous) if pr.touchup else 0

    # -- elementary moves ----------------------------------------------------
    def add(self, i, d):
        pr = self.pr
        if pr.relaxed:
            # pairs below the normal gap: counted BEFORE putting the day in,
            # against the ones the doctor already has
            self.tight += _bits(self.mask[i] & pr.vec_ideal[d])
            if d in pr.carry_ideal[i]:
                self.tight += 1
        if pr.touchup:
            self.changes += -1 if (pr.previous_mask[i] >> d) & 1 else 1
        self.mask[i] |= 1 << d
        self.days[i].add(d)
        self.pen -= _day_penalty(pr, d, self.load[d])
        self.load[d] += 1
        self.pen += _day_penalty(pr, d, self.load[d])
        b = pr.bd[d]
        c = self.C[i][b]
        self.A[b] += self.u[i] * (2 * c + 1)
        self.B[b] += self.u[i] * pr.T[i]
        self.tot[b] += 1
        self.C[i][b] = c + 1
        if d in pr.green[i]:
            self.greens += 1

    def remove(self, i, d):
        pr = self.pr
        self.mask[i] &= ~(1 << d)
        if pr.relaxed:
            # mirror image of add(): counted AFTER taking the day out
            self.tight -= _bits(self.mask[i] & pr.vec_ideal[d])
            if d in pr.carry_ideal[i]:
                self.tight -= 1
        if pr.touchup:
            self.changes += 1 if (pr.previous_mask[i] >> d) & 1 else -1
        self.days[i].discard(d)
        self.pen -= _day_penalty(pr, d, self.load[d])
        self.load[d] -= 1
        self.pen += _day_penalty(pr, d, self.load[d])
        b = pr.bd[d]
        c = self.C[i][b]
        self.A[b] -= self.u[i] * (2 * c - 1)
        self.B[b] -= self.u[i] * pr.T[i]
        self.tot[b] -= 1
        self.C[i][b] = c - 1
        if d in pr.green[i]:
            self.greens -= 1

    # -- objective function --------------------------------------------------
    def fairness(self):
        s = 0.0
        for b in range(NB):
            p = self.tot[b] / self.total_T
            s += self.weights[b] * (self.A[b] - 2 * p * self.B[b]
                                    + p * p * self.K[b])
        return s

    def soft(self):
        # the tight-pairs term lives here, and not only in cost(), so that when
        # comparing solutions that are ALREADY valid the one with fewest wins
        return (self.fairness() - GREEN_BONUS * self.greens
                + TIGHT_PENALTY * self.tight
                + CHANGE_PENALTY * self.changes)

    def cost(self):
        return COVERAGE_PENALTY * self.pen + self.soft()

    # -- helpers -------------------------------------------------------------
    def gap_ok(self, i, d, ignoring=None):
        m = self.mask[i]
        if ignoring is not None:
            m &= ~(1 << ignoring)
        return not (m & self.pr.vec[d])

    def snapshot(self):
        return [set(s) for s in self.days]

    def load_days(self, days):
        self.reset()
        for i, s in enumerate(days):
            for d in s:
                self.add(i, d)


def initial_solution(pr, st, rng, attempts=25):
    """Gives every doctor their days, respecting ALL of their individual
    constraints.  The daily coverage may come out wrong: annealing fixes that."""
    st.reset()
    order = sorted(range(pr.M), key=lambda i: len(pr.avail_l[i]))
    for i in order:
        # In touch-up mode we start from the rota each doctor ALREADY had:
        # whoever the veto does not touch gets exactly the same, and the vetoed
        # one gets their usual days plus a new one.  That way the initial
        # solution is already one step from the starting point and the annealing
        # only has to square up the coverage.
        seed_days = pr.previous[i] if pr.touchup else pr.fixed[i]
        chosen = None
        for _ in range(attempts):
            cand = random_days(pr.avail_l[i], seed_days, pr.req[i], rng,
                               pr.green[i], pr.gap)
            if cand is None and pr.touchup:
                # the starting rota no longer fits them: start from scratch
                cand = random_days(pr.avail_l[i], pr.fixed[i], pr.req[i],
                                   rng, pr.green[i], pr.gap)
            if cand is None:
                continue
            # we prefer rotas that do not pile people onto the same day
            if chosen is None:
                chosen = cand
            else:
                pc = sum(max(0, st.load[d] - pr.dmin[d] + 1) for d in cand)
                pe = sum(max(0, st.load[d] - pr.dmin[d] + 1) for d in chosen)
                if pc < pe:
                    chosen = cand
        if chosen is None:
            raise RuntimeError("I cannot fit in the shifts of %s" % pr.names[i])
        for d in chosen:
            st.add(i, d)
    return st


def anneal(pr, st, rng, iterations, t0=2.5, t1=0.02, log=None):
    """Returns (days, value, nearest), with days=None and value=inf if nothing
    came out.

    `nearest` is (penalty, days) for the rota that broke the daily coverage
    LEAST, valid or not.  If nothing valid is found, that is what is used to
    explain which days do not add up, instead of leaving the user in the dark.
    """
    M = pr.M
    movable = [i for i in range(M) if pr.req[i] > len(pr.fixed[i])]
    if not movable:
        snap = st.snapshot()
        if st.pen:
            return None, float("inf"), (st.pen, snap)
        return snap, st.cost(), (0, snap)
    cost = st.cost()
    best_pen, best_pen_days = st.pen, st.snapshot()
    best_valid = None
    best_valid_val = float("inf")
    if st.pen == 0:
        best_valid, best_valid_val = st.snapshot(), st.soft()
    dec = (t1 / t0) ** (1.0 / max(1, iterations))
    T = t0
    for it in range(iterations):
        T *= dec
        i = movable[rng.randrange(len(movable))]
        loose = [d for d in st.days[i] if d not in pr.fixed[i]]
        if not loose:
            continue
        d = loose[rng.randrange(len(loose))]
        av = pr.avail_l[i]

        if rng.random() < 0.45:
            # ---- SWAP between two doctors (does not change the coverage) ----
            j = movable[rng.randrange(len(movable))]
            if j == i:
                continue
            loose_j = [x for x in st.days[j] if x not in pr.fixed[j]]
            if not loose_j:
                continue
            e = loose_j[rng.randrange(len(loose_j))]
            if e == d or e in st.days[i] or d in st.days[j]:
                continue
            if e not in pr.avail[i] or d not in pr.avail[j]:
                continue
            if not st.gap_ok(i, e, ignoring=d) or not st.gap_ok(j, d, ignoring=e):
                continue
            st.remove(i, d); st.remove(j, e)
            st.add(i, e); st.add(j, d)
            new = st.cost()
            if new <= cost or rng.random() < math.exp((cost - new) / max(T, 1e-9)):
                cost = new
            else:
                st.remove(i, e); st.remove(j, d)
                st.add(i, d); st.add(j, e)
                continue
        else:
            # ---- MOVE one shift somewhere else ----
            nd = None
            for _ in range(10):
                cand = av[rng.randrange(len(av))]
                if cand == d or cand in st.days[i]:
                    continue
                if st.gap_ok(i, cand, ignoring=d):
                    nd = cand
                    break
            if nd is None:
                continue
            st.remove(i, d); st.add(i, nd)
            new = st.cost()
            if new <= cost or rng.random() < math.exp((cost - new) / max(T, 1e-9)):
                cost = new
            else:
                st.remove(i, nd); st.add(i, d)
                continue

        if st.pen < best_pen:
            best_pen, best_pen_days = st.pen, st.snapshot()
        if st.pen == 0:
            v = st.soft()
            if v < best_valid_val:
                best_valid_val, best_valid = v, st.snapshot()
    if best_valid is not None:
        return best_valid, best_valid_val, (0, best_valid)
    return None, float("inf"), (best_pen, best_pen_days)


def solve(pr, seed, restarts, iterations, verbose=True):
    """Returns (days, value, nearest).  `nearest` is the attempt that came
    closest to squaring up the coverage; it is used to explain the failure when
    there is no valid solution.

    Touching up starts cold, to stay near the rota there is, and can be unable
    to leave it.  Only if nothing came out are there as many attempts again,
    hot enough (against CHANGE_PENALTY) to get anywhere."""
    best, best_val = None, float("inf")
    nearest_best = None
    for k in range(restarts * (2 if pr.touchup else 1)):
        if k == restarts and best is not None:
            break
        rng = random.Random(seed + 1000 * k)
        st = State(pr)
        try:
            initial_solution(pr, st, rng)
        except RuntimeError as e:
            if verbose:
                print("   attempt %d/%d -> %s"
                      % (k % restarts + 1, restarts, e))
            continue
        days, val, nearest = anneal(pr, st, rng, iterations,
                                    t0=2.5 if k < restarts else 200)
        if val < float("inf"):
            # final polish: only moves that improve
            st.load_days(days)
            days2, val2, _ = anneal(pr, st, rng, iterations // 4,
                                    t0=0.05, t1=0.001)
            if val2 < val:
                days, val = days2, val2
        if verbose:
            print("   attempt %d/%d -> %s" %
                  (k % restarts + 1, restarts,
                   ("objective %.3f" % val) if val < float("inf")
                   else "no valid solution"))
        if nearest_best is None or nearest[0] < nearest_best[0]:
            nearest_best = nearest
        if val < best_val:
            best, best_val = days, val
    if best is None or best_val == float("inf"):
        return None, None, nearest_best
    return best, best_val, nearest_best


def relax_warning(old, new, reasons):
    """The big warning that the minimum gap is being lowered.  It has to be
    seen: the rota that comes out no longer meets the usual rule."""
    print("")
    print("   " + "!" * 68)
    print("   THERE IS NO SOLUTION WITH A GAP OF %d DAYS" % old)
    for m in reasons[:4]:
        print("     %s" % m.splitlines()[0])
    if len(reasons) > 4:
        print("     ... and %d more reason(s)." % (len(reasons) - 4))
    print("")
    if new > 1:
        print("   Lowering the minimum gap to %d days: a 1 on the 7th will now "
              "allow the 9th," % new)
        print("   but still not the 8th.")
    else:
        print("   Lowering the minimum gap to 1 day: shifts on consecutive days "
              "are allowed.")
    print("   As FEW as possible will be used (each one is penalised heavily), "
          "and at the end")
    print("   I tell you exactly who has ended up with which days back to back.")
    print("   " + "!" * 68)


def search(pr, sheet, prev_sheet, hist, histT, a):
    """Solves the month.  If there is no way at the normal gap and RELAX_GAP is
    on, it lowers it to 2 and then to 1, warning each time.

    Returns (pr, days, val) with the Problem of whichever level worked, or
    (pr, None, None) if there is no solution even at the last level."""
    levels = [pr.gap]
    if RELAX_GAP:
        levels += list(range(pr.gap - 1, ABSOLUTE_MIN_GAP - 1, -1))
    nearest = None
    totals_said = False

    for k, gap in enumerate(levels):
        last = (k == len(levels) - 1)
        if gap != pr.gap:
            pr = Problem(sheet, prev_sheet, hist, histT,
                         keep_ones=a.keep_ones, gap=gap, touchup=pr.touchup)

        errors = pr.check()
        if errors:
            # If some reason does NOT depend on the gap, lowering it will not
            # fix it: there is no point retrying.
            hard = [e for e in errors if not e.about_gap]
            if hard or last:
                print("\n   *** The problem has no solution.  Reasons: ***")
                for e in errors:
                    print("   - " + e.text)
                if hard and not last:
                    print("\n   Lowering the gap between shifts does not fix "
                          "this, so I am not trying.")
                print("\n   It is usually because somebody has too many days "
                      "crossed out for the shifts they are due, or because the "
                      "coverage asked for does not add up to the total number "
                      "of shifts.")
                if pr.uses_should_row:
                    print("   CAREFUL: this month's coverage does NOT come from "
                          "Options.txt, it comes from")
                    print("   the sheet's 'Should' row, which overrides it.  "
                          "Look at that before touching anything else.")
                return pr, None, None
            relax_warning(gap, gap - 1, [e.text for e in errors])
            continue

        if not totals_said:
            totals_said = True
            npinned = sum(1 for d in range(1, pr.N + 1)
                          if pr.dmin[d] == pr.dmax[d])
            print("   total shifts to share out: %d  (the coverage asked for "
                  "allows between %d and %d)"
                  % (sum(pr.req), sum(pr.dmin[1:]), sum(pr.dmax[1:])))
            if npinned:
                print("   %d days with pinned coverage, %d days free between "
                      "%d and %d"
                      % (npinned, pr.N - npinned, MIN_PER_DAY, MAX_PER_DAY))

        print("\n3%s) SEARCH  (%d attempts x %d moves, gap of %d day%s)"
              % ("" if k == 0 else chr(ord("a") + k - 1), a.restarts, a.iter,
                 pr.gap, "" if pr.gap == 1 else "s"))
        days, val, c = solve(pr, a.seed, a.restarts, a.iter)
        if c is not None and (nearest is None or c[0] < nearest[0]):
            nearest = c
        if days is not None:
            return pr, days, val
        if last:
            print("\n   *** I have not found any valid solution.")
            failure_diagnosis(pr, nearest)
            print("")
            print("   If the days above look right to you, try setting "
                  "QUALITY = HIGH in Options.txt or changing VARIANT.")
            return pr, None, None
        relax_warning(gap, gap - 1,
                      ["the search has not found any valid rota"])
    return pr, None, None


def failure_diagnosis(pr, nearest):
    """Explains WHY it did not come out, looking at the closest attempt.

    Without this the program could only say "try another VARIANT", which is
    exactly what does not help when the problem is that the constraints clash.
    """
    if not nearest or not nearest[1]:
        print("   I could not even get a starting rota: somebody has no room")
        print("   for all of their shifts.")
        return
    _pen, days = nearest
    load = [0] * (pr.N + 1)
    for s in days:
        for d in s:
            load[d] += 1
    bad = [d for d in range(1, pr.N + 1)
           if not (pr.dmin[d] <= load[d] <= pr.dmax[d])]
    if not bad:
        return
    print("   The closest I got leaves %d day(s) that do not add up:" % len(bad))
    MAX_LISTED = 8
    for d in bad[:MAX_LISTED]:
        how_many = ("%d" % pr.dmin[d] if pr.dmin[d] == pr.dmax[d]
                    else "between %d and %d" % (pr.dmin[d], pr.dmax[d]))
        print("   - day %d: %d doctors left and there should be %s"
              % (d, load[d], how_many))
        placed = [pr.names[i] for i in range(pr.M) if d in days[i]]
        fx = [pr.names[i] for i in range(pr.M) if d in pr.fixed[i]]
        if placed:
            print("       on that day: %s" % ", ".join(placed))
        if fx:
            print("       of those, hand-written: %s" % ", ".join(fx))
        if load[d] < pr.dmin[d]:
            free = [pr.names[i] for i in range(pr.M)
                    if d in pr.avail[i] and d not in days[i]]
            print("       have the day free but do not fit: %s"
                  % (", ".join(free) if free else "nobody"))
    if len(bad) > MAX_LISTED:
        print("   ... and %d more day(s).  So many failing usually means the "
              "search fell short:" % (len(bad) - MAX_LISTED))
        print("   raise QUALITY in Options.txt before touching the workbook.")
    print("")
    print("   Look at those days in the workbook: there is almost always a")
    print("   hand-written 1 too many or too few, or too much colour around.")


# =============================================================================
# 7. WRITING TO THE WORKBOOK
# =============================================================================

# Column headers of the two summary tables.  The Spanish spellings are what the
# real workbook has; the English ones are accepted as well.
HEADER_ALIASES = {
    "LMX": "MTW", "L-M-X": "MTW", "L-X": "MTW", "LX": "MTW",
    "MTW": "MTW", "M-T-W": "MTW",
    "J": "THU", "JUEVES": "THU", "THU": "THU", "THURSDAY": "THU",
    "V": "FRI", "VIERNES": "FRI", "FRI": "FRI", "FRIDAY": "FRI",
    "S-D": "SS", "SD": "SS", "S-D-FESTIVOS": "SS", "S/D": "SS",
    "SS": "SS", "S-S": "SS", "SAT-SUN": "SS",
    "PREFEST": "PRE", "PREFESTIVO": "PRE", "PREFESTIVOS": "PRE",
    "PRE": "PRE", "PRE-HOLIDAY": "PRE", "PREHOLIDAY": "PRE",
    "FESTIVO": "HOL", "FESTIVOS": "HOL", "HOL": "HOL", "HOLIDAY": "HOL",
    "HOLIDAYS": "HOL",
    "TOTAL": "TOTAL",
}

# Titles over the two tables, which say which one is which.  Looked for as
# whole words anywhere in the title, SO FAR first: "HASTA ESTE MES" (up to this
# month) is a SO FAR table.
SO_FAR_TITLES = ("hasta", "so far", "to date", "until now", "acumulado",
                 "acumulados", "running total", "running totals")
MONTH_TITLES = ("este mes", "this month", "mes actual")


def _has_words(text, labels):
    words = re.findall(r"[^\W_]+", _norm(text))
    for label in labels:
        want = _norm(label).split()
        if any(words[i:i + len(want)] == want for i in range(len(words))):
            return True
    return False


def locate_columns(sheet):
    """Finds the 'THIS MONTH' and 'SO FAR' columns by reading the headers that
    are already in the sheet.  Returns (month, running) as dicts
    block_key -> column.

    The headers may be in the day-number row or in the letter row above it,
    and a title over a table ("ESTE MES", "HASTA AHORA") says which one it is.
    Only the day-number row used to be read, and its first table was taken as
    THIS MONTH: in 'Julio 26 ', whose THIS MONTH headers are in the letter row,
    that was the SO FAR table.  Tables with no title keep the old rule: in
    column order, THIS MONTH first."""
    ws = sheet.ws
    groups = []
    for row in (sheet.day_row - 1, sheet.day_row):
        if row < 1:
            continue
        current, seen = [], set()
        for c in range(sheet.col_of(sheet.n_days) + 1, ws.max_column + 1):
            v = ws.cell(row=row, column=c).value
            k = (HEADER_ALIASES.get(v.strip().upper().replace(" ", ""))
                 if isinstance(v, str) else None)
            if not k:
                continue
            if k in seen:
                groups.append((row, current))
                current, seen = [], set()
            current.append((c, k))
            seen.add(k)
        if current:
            groups.append((row, current))
    # a TOTAL on its own (a title, say) is not a table
    groups = sorted((g for g in groups if any(k != "TOTAL" for _, k in g[1])),
                    key=lambda g: g[1][0][0])
    role, untitled = {}, []
    for row, g in groups:
        title = None
        for r in range(max(1, row - 2), row):
            for c in range(g[0][0], g[-1][0] + 1):
                v = ws.cell(row=r, column=c).value
                if not isinstance(v, str):
                    continue
                if _has_words(v, SO_FAR_TITLES):
                    title = "running"
                elif _has_words(v, MONTH_TITLES):
                    title = "month"
        if title:
            role.setdefault(title, g)
        else:
            untitled.append(g)
    for which in ("month", "running"):
        if which not in role and untitled:
            role[which] = untitled.pop(0)
    return tuple(dict((k, c) for c, k in role.get(which, ()))
                 for which in ("month", "running"))


def write_rota(sheet, pr, days, hist, histT, write_summary=True,
               so_far_read=False):
    """Writes the 1s, the two tables and the TOTAL row into `sheet`.  Returns
    the (month, running) columns it filled.  `so_far_read` says the sheet's
    SO FAR table was read as its history (starting_totals)."""
    from copy import copy
    ws = sheet.ws
    # --- the ones ----------------------------------------------------------
    for i, r in enumerate(pr.rows):
        for d in range(1, pr.N + 1):
            c = ws.cell(row=r, column=sheet.col_of(d))
            now = d in days[i]
            if pr.touchup:
                # the vetoed 1 goes, and its red font with it; the ones that
                # move are marked BLUE so they can be seen at a glance
                if d in pr.vetoes[i] or (not now and d in pr.previous[i]):
                    f = copy(c.font)
                    f.color = None
                    c.font = f
                elif now and d not in pr.previous[i]:
                    f = copy(c.font)
                    f.color = openpyxl.styles.Color(rgb="FF0070C0")
                    f.b = True
                    c.font = f
            if now:
                c.value = 1
            elif _is_one(c.value):
                c.value = None

    if not write_summary:
        return {}, {}

    month_col, running_col = locate_columns(sheet)
    if so_far_read and not month_col:
        # it is the totals before this month, and with no THIS MONTH table
        # to take the month off again, the next run would count it twice
        running_col = {}
    for i, r in enumerate(pr.rows):
        who = pr.names[i]
        cm = dict((b, 0) for b in BLOCKS)
        for d in days[i]:
            cm[sheet.block(d)] += 1
        for b in BLOCKS:
            if b in month_col:
                ws.cell(row=r, column=month_col[b]).value = cm[b]
        if "TOTAL" in month_col:
            ws.cell(row=r, column=month_col["TOTAL"]).value = len(days[i])
        for b in BLOCKS:
            if b in running_col:
                ws.cell(row=r, column=running_col[b]).value = hist[who][b] + cm[b]
        if "TOTAL" in running_col:
            ws.cell(row=r, column=running_col["TOTAL"]).value = \
                histT[who] + len(days[i])

    # --- TOTAL row ---------------------------------------------------------
    # Matched the same way it was found, so "TOTAL GUARDIAS MES" or "Total
    # shifts" get their numbers too.  A cell that already holds a formula is
    # left alone: it adds up by itself, and a constant would replace it for good.
    fr = sheet.total_row
    label = ws.cell(row=fr, column=sheet.name_col)
    if (label.value in (None, "")
            or _starts_with_label(label.value, TOTAL_LABELS)):
        label.value = label.value or "TOTAL SHIFTS"
        for d in range(1, pr.N + 1):
            c = ws.cell(row=fr, column=sheet.col_of(d))
            if isinstance(c.value, str) and c.value.startswith("="):
                continue
            c.value = sum(1 for i in range(pr.M) if d in days[i])
    return month_col, running_col


# =============================================================================
# 8. VERIFICATION AND REPORT
# =============================================================================

def verify(pr, days):
    """Checks the five hard constraints ONE BY ONE.  Empty list = perfect."""
    bad = []
    for i in range(pr.M):
        n = pr.names[i]
        ds = sorted(days[i])
        for d in ds:                                                    # hard 1
            if d not in pr.avail[i]:
                bad.append("[colour] %s has a shift on the %d and that cell is "
                           "coloured / blocked" % (n, d))
        if len(ds) != pr.req[i]:                                        # hard 3
            bad.append("[quota] %s does %d shifts and is due %d"
                       % (n, len(ds), pr.req[i]))
        for d in pr.fixed[i]:                                           # hard 4
            if d not in days[i]:
                bad.append("[fixed] %s has lost the hand-written 1 of day %d"
                           % (n, d))
        for a, b in zip(ds, ds[1:]):                                    # hard 5
            if b - a < pr.gap:
                bad.append("[gap] %s: shifts on days %d and %d" % (n, a, b))
        for d in ds:
            # `carry` no longer holds the forgiven days (the hand-written 1s
            # that clash with last month): those are a deliberate exception, not
            # a failure.  But they are still in `carry_ideal`, so tight_pairs()
            # lists them and main() qualifies the "OK 5".
            if d in pr.carry[i]:
                bad.append("[gap with last month] %s: day %d is less than %d "
                           "days from their last shift of last month"
                           % (n, d, pr.gap))
    for d in range(1, pr.N + 1):                                        # hard 2
        c = sum(1 for i in range(pr.M) if d in days[i])
        # a day in the 'Should' row answers to that row only, which may ask
        # for more than MAX_PER_DAY or fewer than MIN_PER_DAY
        if d not in pr.should and not (MIN_PER_DAY <= c <= MAX_PER_DAY):
            bad.append("[coverage] day %d has %d doctors" % (d, c))
        elif not (pr.dmin[d] <= c <= pr.dmax[d]):
            bad.append("[pinned coverage] day %d has %d doctors and %d were "
                       "asked for" % (d, c, pr.dmin[d]))
    return bad


def tight_pairs(pr, days):
    """Shifts that end up below the NORMAL gap.

    With the gap unrelaxed this comes out empty, unless a hand-written 1 clashes
    with last month (it is respected, but it is worth saying so)."""
    # ALL pairs below the ideal are listed, not just the consecutive ones: with
    # a gap of 1, three days in a row (5, 6, 7) are three tight pairs, not two,
    # and that way the list matches what the search penalises.
    out = []
    for i in range(pr.M):
        ds = sorted(days[i])
        for x, a in enumerate(ds):
            for b in ds[x + 1:]:
                if b - a >= IDEAL_GAP:
                    break
                out.append("%s: days %d and %d (only %d day%s apart)" %
                           (pr.names[i], a, b, b - a, "" if b - a == 1 else "s"))
        for d in ds:
            if d in pr.carry_ideal[i]:
                out.append("%s: day %d, right after their last shift of last "
                           "month%s"
                           % (pr.names[i], d,
                              "  (you put it there by hand: it is respected, "
                              "but there it is)"
                              if d in pr.carry_forgiven[i] else ""))
    return out


def touchup_changes(pr, days):
    """(list_per_doctor, cells_touched).  Each entry:
    (name, days lost, days gained)."""
    rows, cells = [], 0
    for i in range(pr.M):
        out = sorted(pr.previous[i] - days[i])
        into = sorted(days[i] - pr.previous[i])
        if out or into:
            rows.append((pr.names[i], out, into))
            cells += len(out) + len(into)
    return rows, cells


def touchup_lines(pr, days):
    """The summary of WHAT has changed.  It is the only thing that has to be
    communicated to people, so it goes both on screen and into the report."""
    L = []
    vetoes = [(pr.names[i], d) for i in range(pr.M) for d in sorted(pr.vetoes[i])]
    L.append("VETOES READ (the 1s written in RED): %d" % len(vetoes))
    for n, d in vetoes:
        L.append("  - %s no longer does the shift on day %d" % (n, d))
    rows, cells = touchup_changes(pr, days)
    L.append("")
    L.append("CHANGES FROM THE ROTA THAT WAS THERE: %d cell%s, %d doctor%s "
             "affected" % (cells, "" if cells == 1 else "s",
                           len(rows), "" if len(rows) == 1 else "s"))
    for n, out, into in rows:
        if len(out) == len(into) == 1:
            L.append("  - %s: from day %d to day %d" % (n, out[0], into[0]))
        else:
            bits = []
            if out:
                bits.append("drops %s" % ", ".join(str(x) for x in out))
            if into:
                bits.append("takes %s" % ", ".join(str(x) for x in into))
            L.append("  - %s: %s" % (n, "; ".join(bits)))
    untouched = pr.M - len(rows)
    L.append("  (%d doctors stay exactly as they were)" % untouched)
    nag = sum(len(p) for p in pr.agreed)
    if nag:
        L.append("  (%d agreed shifts, the ones in green, are still intact)"
                 % nag)
    return L


def report(pr, sheet, days, hist, histT, history_notes=()):
    L = []
    ap = L.append
    tot_b = dict((b, 0) for b in BLOCKS)
    running = {}
    for i, n in enumerate(pr.names):
        cm = dict((b, 0) for b in BLOCKS)
        for d in days[i]:
            cm[sheet.block(d)] += 1
        running[i] = dict((b, hist[n][b] + cm[b]) for b in BLOCKS)
        for b in BLOCKS:
            tot_b[b] += running[i][b]
    total_T = sum(pr.T) or 1
    p = dict((b, tot_b[b] / total_T) for b in BLOCKS)

    if pr.touchup:
        ap("")
        ap("=" * 70)
        ap("TOUCH-UP OF A ROTA THAT WAS ALREADY DONE")
        for line in touchup_lines(pr, days):
            ap(line)
        ap("=" * 70)

    tight = tight_pairs(pr, days)
    if tight:
        n_t = len(tight)
        ap("")
        ap("!" * 70)
        ap("WARNING: %d SHIFT%s BELOW THE NORMAL GAP OF %d DAYS"
           % (n_t, "" if n_t == 1 else "S", IDEAL_GAP))
        n_forg = sum(len(s) for s in pr.carry_forgiven)
        if pr.relaxed and pr.gap_inherited:
            ap("The rota that was there already had gaps of %d day(s), so the "
               "touch-up" % pr.gap)
            ap("keeps that gap rather than undo shifts that had been signed "
               "off:")
        elif pr.relaxed:
            ap("This month had no solution with a gap of %d days, so it has "
               "been" % IDEAL_GAP)
            ap("lowered to %d.  This is the fewest shifts back to back that "
               "were needed:" % pr.gap)
            if n_forg:
                ap("(and %d of them come%s from a hand-written 1 that clashes "
                   "with last month)" % (n_forg, "" if n_forg > 1 else "s"))
        else:
            ap("They come from hand-written ones that clash with last month:")
        for t in tight:
            ap("  - " + t)
        ap("Check it before publishing the rota.")
        ap("!" * 70)

    ap("")
    ap("SHARE BY BLOCK  (running total, including this month)")
    for m in history_notes:
        ap("  " + m)
    ap("  p_b target: " + "  ".join("%s=%.1f%%" % (BLOCK_NAME[b], 100 * p[b])
                                    for b in BLOCKS if tot_b[b]))
    ap("")
    # As wide as the longest name: cut at 18 characters, two names that only
    # differ further on could not be told apart.
    wide = max([18] + [len(n) for n in pr.names])
    head = ("%-*s %3s %-14s | " % (wide, "DOCTOR", "N", "days of month")
            + " ".join("%9s" % BLOCK_NAME[b] for b in BLOCKS)
            + " | %5s %5s" % ("TOT", "greens"))
    ap(head)
    ap("-" * len(head))
    worst = []
    for i, n in enumerate(pr.names):
        ds = sorted(days[i])
        cells = []
        dev = 0.0
        for b in BLOCKS:
            target = pr.T[i] * p[b]
            real = running[i][b]
            dev += BLOCK_WEIGHT[b] * (real - target) ** 2
            cells.append("%2d(%+4.1f)" % (real, real - target)
                         if (real or target > 0.4) else "        .")
        v = len(days[i] & pr.green[i])
        worst.append((dev, n))
        ap("%-*s %3d %-14s | %s | %5d %3d/%d" %
           (wide, n, len(ds), ",".join(str(x) for x in ds), " ".join(cells),
            pr.T[i], v, len(pr.green[i])))
    ap("")
    ap("  (in brackets: deviation from their proportional share)")
    worst.sort(reverse=True)
    ap("  worst fitted: " + ", ".join("%s (%.2f)" % (n, d) for d, n in worst[:4]))

    ap("")
    ap("DAILY COVERAGE")
    letters = "MTWTFSS"
    month_days = range(1, pr.N + 1)
    load = dict((d, sum(1 for i in range(pr.M) if d in days[i]))
                for d in month_days)
    ap("  day   " + "".join("%3d" % d for d in month_days))
    ap("  block " + "".join("%3s" % ("H" if d in sheet.holidays else
                                     "p" if d in sheet.pre_holidays
                                     else letters[sheet.dow[d]])
                            for d in month_days))
    ap("  n doc " + "".join("%3d" % load[d] for d in month_days))
    tot = sum(len(days[i]) for i in range(pr.M))
    # every size that occurs, not only MAX and MIN: the 'Should' row can ask
    # for a 4, and those days were missing from the count
    sizes = sorted(set(load.values()) | {MIN_PER_DAY, MAX_PER_DAY}, reverse=True)
    ap("  total %d shifts;  days with " % tot + ";  with ".join(
        "%d%s: %d" % (n, " doctors" if k == 0 else "",
                      sum(1 for d in month_days if load[d] == n))
        for k, n in enumerate(sizes)))
    nv = sum(len(days[i] & pr.green[i]) for i in range(pr.M))
    tv = sum(len(pr.green[i]) for i in range(pr.M))
    ap("  green preferences met: %d shifts on green out of %d shifts in total "
       "(there were %d green cells)" % (nv, tot, tv))
    return "\n".join(L)


# =============================================================================
# 9. MAIN PROGRAM
# =============================================================================

def apply_options(op, a):
    """Pours Options.txt over the settings.  Whatever is given on the command
    line (if anybody uses it) takes priority over the file."""
    global GREEN_BONUS, COVERAGE_BY_BLOCK, ITERATIONS, RESTARTS, SEED
    global IDEAL_GAP, RELAX_GAP, DEFAULT_YEAR
    used = []

    v = opt(op, "YEAR")
    if v and v.strip():
        if not v.strip().isdigit() or not (1900 <= int(v.strip()) <= 2999):
            raise OptionError("In Options.txt, YEAR must be a four-digit year "
                              "(you put '%s')." % v)
        DEFAULT_YEAR = int(v.strip())
        used.append("default year: %d" % DEFAULT_YEAR)

    v = opt(op, "EXCEL FILE")
    if v and a.excel == EXCEL_PATH:
        a.excel = v
        used.append("workbook: %s" % v)

    v = opt(op, "MONTH")
    if v and a.sheet == TARGET_SHEET:
        a.sheet = v
        used.append("month: %s" % v)

    v = opt(op, "VARIANT")
    if v:
        if not v.strip().lstrip("-").isdigit():
            raise OptionError("In Options.txt, VARIANT must be a whole number "
                              "(you put '%s')." % v)
        SEED = SEED + 7919 * int(v)
        if a.seed == _SEED_CLI_DEFAULT:
            a.seed = SEED
        used.append("variant: %s" % v.strip())

    weekend = (_option_coverage(opt(op, "DOCTORS ON WEEKENDS AND HOLIDAYS") or "",
                                "DOCTORS ON WEEKENDS AND HOLIDAYS")
               if opt_present(op, "DOCTORS ON WEEKENDS AND HOLIDAYS") else "?")
    weekday = (_option_coverage(opt(op, "DOCTORS ON WEEKDAYS") or "",
                                "DOCTORS ON WEEKDAYS")
               if opt_present(op, "DOCTORS ON WEEKDAYS") else "?")
    if weekend != "?" or weekday != "?":
        cov = dict(COVERAGE_BY_BLOCK)
        if weekend != "?":
            cov["SS"] = cov["PRE"] = cov["HOL"] = weekend
            used.append("weekends and holidays: %s" %
                        ("%d doctors" % weekend if weekend else "automatic"))
        if weekday != "?":
            cov["MTW"] = cov["THU"] = cov["FRI"] = weekday
            used.append("weekdays: %s" %
                        ("%d doctors" % weekday if weekday else "automatic"))
        COVERAGE_BY_BLOCK = cov

    v = opt(op, "PREFERENCE WEIGHT")
    if v and a.greens is None:
        k = _key(v)
        if k not in GREEN_LEVELS:
            raise OptionError("In Options.txt, PREFERENCE WEIGHT can only be %s "
                              "(you put '%s')."
                              % (", ".join(sorted(set(GREEN_LEVELS))), v))
        GREEN_BONUS = GREEN_LEVELS[k]
        used.append("green preferences: %s" % v.strip().lower())

    v = opt(op, "QUALITY")
    if v:
        k = _key(v)
        if k not in QUALITY_LEVELS:
            raise OptionError("In Options.txt, QUALITY can only be %s "
                              "(you put '%s')."
                              % (", ".join(sorted(set(QUALITY_LEVELS))), v))
        it, re_ = QUALITY_LEVELS[k]
        if a.iter == ITERATIONS:
            a.iter = it
        if a.restarts == RESTARTS:
            a.restarts = re_
        used.append("quality: %s" % v.strip().lower())

    v = opt(op, "MINIMUM GAP BETWEEN SHIFTS")
    if v and a.gap is None:
        k = _key(v)
        if k in AUTOMATIC:
            RELAX_GAP = True
            used.append("minimum gap: %d days, dropping to 2 or 1 only if the "
                        "month has no solution" % IDEAL_GAP)
        elif k in ("1", "2", "3"):
            IDEAL_GAP = int(k)
            RELAX_GAP = False
            used.append("minimum gap: %s day(s), fixed (never relaxed)" % k)
        else:
            raise OptionError("In Options.txt, MINIMUM GAP BETWEEN SHIFTS can "
                              "only be 3, 2, 1 or AUTOMATIC (you put '%s')." % v)

    v = opt(op, "KEEP EXISTING ONES")
    if v:
        k = _key(v)
        if k not in YES_NO:
            raise OptionError("In Options.txt, KEEP EXISTING ONES must be YES or "
                              "NO (you put '%s')." % v)
        # Like every other option: the file only rules if the opposite has NOT
        # been asked for on the command line.  (--from-scratch sets keep_ones to
        # False; if it is already False, that is what was asked for.)
        if a.keep_ones:
            a.keep_ones = YES_NO[k]
        if not a.keep_ones:
            used.append("unmarked ones are ERASED and the month is recomputed "
                        "(agreed shifts, the green ones, are kept)")

    v = opt(op, "DRY RUN")
    if v:
        k = _key(v)
        if k not in YES_NO:
            raise OptionError("In Options.txt, DRY RUN must be YES or NO (you "
                              "put '%s')." % v)
        if YES_NO[k]:
            a.dry_run = True
            used.append("dry run: nothing will be saved")

    return used


def save_report(excel_path, sheet_name, text, keep_previous=False):
    """Writes 'Report <Month>.txt' next to the workbook.

    `keep_previous` is used when touching up: the list of changes is the only
    thing that has to be communicated to people, so flattening the previous
    touch-up's report leaves no trace of what was already announced.  It is set
    aside with the date instead.
    """
    target = os.path.join(os.path.dirname(os.path.abspath(excel_path)),
                          "Report %s.txt" % sheet_name)
    try:
        if keep_previous and os.path.exists(target):
            old = "%s (previous %s).txt" % (
                os.path.splitext(target)[0],
                _dt.datetime.now().strftime("%Y%m%d-%H%M%S"))
            shutil.copy2(target, old)
        with open(target, "w", encoding="utf-8-sig") as f:
            f.write(text)
        return target
    except Exception as e:
        return "(I could not write the report: %s)" % e


def output_name(excel_path, sheet_name):
    """'Provisional.xlsx' + 'Agosto' -> 'Provisional - AGOSTO.xlsx'.

    If the input workbook ALREADY is a previous output -- which is exactly what
    happens when touching up, because the user is told to put the generated rota
    in EXCEL FILE -- no second suffix is chained on.  Otherwise the second
    touch-up came out as 'Provisional - AGOSTO - AGOSTO.xlsx' and the third one
    worse.
    """
    base, ext = os.path.splitext(excel_path)
    clean = " ".join(str(sheet_name).strip().split()).upper()
    suffix = " - " + clean
    while base.upper().endswith(suffix):
        base = base[:-len(suffix)]
    return "%s%s%s" % (base, suffix, ext or ".xlsx")


_SEED_CLI_DEFAULT = SEED


def main(argv=None):
    global GREEN_BONUS, COVERAGE_BY_BLOCK, MANUAL_HOLIDAYS
    global LAST_DAY_IS_PRE_HOLIDAY, IDEAL_GAP, RELAX_GAP

    ap = argparse.ArgumentParser(
        description="Fills in one month of on-call shifts in the hospital "
                    "workbook.  Normally you do not need to type anything "
                    "here: the settings go in Options.txt.")
    ap.add_argument("--excel", default=EXCEL_PATH)
    ap.add_argument("--sheet", default=TARGET_SHEET)
    ap.add_argument("--seed", type=int, default=_SEED_CLI_DEFAULT)
    ap.add_argument("--iter", type=int, default=ITERATIONS)
    ap.add_argument("--restarts", type=int, default=RESTARTS)
    ap.add_argument("--out", default=None)
    ap.add_argument("--overwrite", action="store_true",
                    help="write over the original workbook instead of creating "
                         "a new one")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--no-summary", action="store_true")
    ap.add_argument("--greens", type=float, default=None)
    ap.add_argument("--free-weekends", action="store_true")
    ap.add_argument("--options", default=None)
    ap.add_argument("--from-scratch", dest="keep_ones", action="store_false",
                    default=True,
                    help="ignore the 1s already written in the sheet")
    ap.add_argument("--gap", type=int, default=None, choices=(1, 2, 3),
                    help="minimum gap between shifts of the same doctor; "
                         "setting it here disables the automatic relaxing")
    a = ap.parse_args(argv)

    here = os.path.dirname(os.path.abspath(__file__))

    def resolve_path(r):
        if os.path.exists(r):
            return r
        alt = os.path.join(here, os.path.basename(r))
        return alt if os.path.exists(alt) else r

    print("=" * 78)
    print(" ON-CALL ROTA GENERATOR")
    print("=" * 78)

    # ---- 0) options ------------------------------------------------------
    if a.options is None:
        # Options.txt, or the old Spanish name if that is what is there
        a.options = OPTIONS_FILE
        if (not os.path.exists(resolve_path(OPTIONS_FILE))
                and os.path.exists(resolve_path(OPTIONS_FILE_OLD))):
            a.options = OPTIONS_FILE_OLD
    options_path = resolve_path(a.options)
    op = read_options(options_path)
    if op:
        print("\n0) OPTIONS  (%s)" % os.path.basename(options_path))
        try:
            for line in apply_options(op, a):
                print("   " + line)
        except OptionError as e:
            print("\n   *** %s" % e)
            print("   Fix the options file and try again.")
            return 1
    else:
        print("\n0) No options file (%s); using the defaults." % a.options)

    if a.gap is not None:
        IDEAL_GAP = a.gap
        RELAX_GAP = False
        print("   minimum gap: %d day(s), set on the command line" % IDEAL_GAP)
    if a.greens is not None:
        GREEN_BONUS = a.greens
    if a.free_weekends:
        COVERAGE_BY_BLOCK = dict((b, None) for b in BLOCKS)

    a.excel = resolve_path(a.excel)
    if not os.path.exists(a.excel):
        print("\n   *** I cannot find the file '%s'." % a.excel)
        print("   Check the name in Options.txt and that the workbook is in "
              "this same folder:")
        print("   %s" % here)
        return 1

    print("   file: %s" % os.path.basename(a.excel))

    try:
        wb = openpyxl.load_workbook(a.excel)
    except Exception as e:
        print("\n   *** I could not open the workbook: %s" % e)
        return 1
    if a.sheet is None:
        print("\n   *** You have not told me which month to compute.")
        print("   Write the line  MONTH = <name of the tab>  in Options.txt.")
        print("   The sheets in this workbook are: %s"
              % ", ".join("'%s'" % h for h in wb.sheetnames))
        return 1
    if a.sheet not in wb.sheetnames:
        print("\n   *** There is no sheet called '%s'." % a.sheet)
        print("   The sheets in this workbook are: %s"
              % ", ".join("'%s'" % h for h in wb.sheetnames))
        print("   Put one of those on the MONTH line of Options.txt.")
        return 1
    idx = wb.sheetnames.index(a.sheet)
    earlier = wb.sheetnames[:idx]

    # Holidays of EARLIER sheets.  They go before the history because they
    # change which block (HOL / PRE / weekday) each past shift counts towards.
    v = opt(op, "HOLIDAYS IN OTHER MONTHS")
    if v is not None and v.strip():
        try:
            others = _option_other_holidays(v, wb.sheetnames)
        except OptionError as e:
            print("\n   *** %s" % e)
            return 1
        MANUAL_HOLIDAYS = dict(MANUAL_HOLIDAYS)
        for h, dd in others.items():
            MANUAL_HOLIDAYS[h] = {"holidays": dd, "pre_holidays": None}
        print("   holidays declared in Options.txt: %s"
              % "; ".join("%s -> %s" % (h, ", ".join(str(x) for x in dd) or "none")
                          for h, dd in sorted(others.items())))

    # Same for the last day of a month whose NEXT month starts with a holiday:
    # that holiday may sit on a sheet that does not exist yet.
    v = opt(op, "MONTHS ENDING ON A PRE-HOLIDAY")
    if v is not None and v.strip():
        try:
            ending = _option_sheet_list(v, wb.sheetnames,
                                        "MONTHS ENDING ON A PRE-HOLIDAY")
        except OptionError as e:
            print("\n   *** %s" % e)
            return 1
        LAST_DAY_IS_PRE_HOLIDAY = dict(LAST_DAY_IS_PRE_HOLIDAY)
        for h in ending:
            LAST_DAY_IS_PRE_HOLIDAY[h] = True
        print("   last day taken as a pre-holiday in: %s" % ", ".join(ending))

    print("\n1) HISTORY")
    print("   earlier sheets: %s" % (", ".join(earlier) if earlier else "none"))
    history_notes = []
    try:
        hist, histT, prev_sheet, skipped = build_history(
            wb, earlier, verbose=True, notes=history_notes)
    except ValueError as e:
        print("\n   *** %s" % e)
        return 1
    first_month = prev_sheet is None
    for name, reason in skipped:
        print("   WARNING: skipping sheet '%s', it does not look like a month "
              "(%s)" % (name, reason))
    if skipped and prev_sheet is None and earlier:
        print("   No earlier sheet is a month: no history from earlier sheets "
              "and no link to last month.")
    prev_sheet, note = gap_link(prev_sheet, a.sheet)
    if note:
        print("   NOTE: " + "\n         ".join(textwrap.wrap(note, 68)))

    print("\n2) READING SHEET '%s'" % a.sheet)
    try:
        sheet = Sheet(wb, a.sheet)
        # With no earlier month, this is the first one, and its own SO FAR
        # table (if it has one) says what came before it.
        start = starting_totals(sheet) if first_month else None
    except ValueError as e:
        print("\n   *** %s" % e)
        return 1
    if start:
        add_history(hist, histT, start)
        history_notes.extend(start[2])
        for m in start[2]:
            print("   " + m)

    v = opt(op, "HOLIDAYS THIS MONTH")
    if v is not None and v.strip():
        try:
            hols = _option_day_list(v, sheet.n_days, "HOLIDAYS THIS MONTH")
        except OptionError as e:
            print("\n   *** %s" % e)
            return 1
        MANUAL_HOLIDAYS = dict(MANUAL_HOLIDAYS)
        MANUAL_HOLIDAYS[a.sheet] = {"holidays": hols, "pre_holidays": None}
        sheet._read_holidays()      # re-reading the holidays is enough
        print("   holidays given in Options.txt: %s"
              % ", ".join(str(x) for x in hols))

    print("   %d doctors, %d days" % (len(sheet.rows), sheet.n_days))
    print("   holidays: %s   pre-holidays: %s" %
          (", ".join(str(x) for x in sorted(sheet.holidays)) or "none",
           ", ".join(str(x) for x in sorted(sheet.pre_holidays)) or "none"))
    print("   colours found:")
    print(sheet.palette_summary())

    try:
        pr = Problem(sheet, prev_sheet, hist, histT, keep_ones=a.keep_ones)
    except ValueError as e:         # a bad cell in the 'Should' row
        print("\n   *** %s" % e)
        return 1
    for name, d, val in sheet.odd_reds:
        print("   WARNING: %s has red text on day %d but the cell says '%s', "
              "not a 1: I am not taking it as a veto." % (name, d, val))
    if pr.touchup:
        nvet = sum(len(v) for v in pr.vetoes)
        print("")
        print("   " + "=" * 68)
        print("   TOUCH-UP MODE: the sheet is already solved and there %s %d "
              "shift%s marked in RED"
              % ("is" if nvet == 1 else "are", nvet, "" if nvet == 1 else "s"))
        for i in range(pr.M):
            for d in sorted(pr.vetoes[i]):
                print("     - %s cannot do day %d" % (pr.names[i], d))
        print("")
        print("   I start from the rota that is already there and change as "
              "LITTLE as possible.")
        nag = sum(len(p) for p in pr.agreed)
        if nag:
            print("   The %d shifts in GREEN are agreed: they do not move." % nag)
            print("   The rest can be rearranged, but every change is penalised.")
        else:
            print("   No 1 is nailed down (there has to be room to rearrange),")
            print("   but moving each one is penalised, so only what is needed "
                  "moves.")
        g0 = rota_gap(sheet, prev_sheet)
        if RELAX_GAP and g0 < IDEAL_GAP:
            print("")
            print("   The starting rota already has gaps of %d day(s), which "
                  "means" % g0)
            print("   it was generated with the gap relaxed.  I touch it up with")
            print("   that same gap: demanding %d would force undoing shifts"
                  % IDEAL_GAP)
            print("   you had already signed off, and the touch-up would not be "
                  "minimal.")
            pr = Problem(sheet, prev_sheet, hist, histT,
                         keep_ones=a.keep_ones, gap=g0)
            pr.gap_inherited = True
        print("   " + "=" * 68)
    n_agreed = sum(len(p) for p in pr.agreed)
    n_fixed = sum(len(f) for f in pr.fixed)
    if n_agreed and not pr.touchup:
        print("   %d AGREED shifts (the 1s in green): untouchable, whatever KEEP "
              "EXISTING ONES says" % n_agreed)
    if a.keep_ones and not pr.touchup and n_fixed:
        print("   %d shifts already written by hand in the sheet: they are kept"
              % n_fixed)
        if n_fixed >= 0.9 * sum(pr.req):
            print("")
            print("   " + "!" * 68)
            print("   IMPORTANT WARNING")
            print("   This sheet is already practically full (%d of %d shifts)."
                  % (n_fixed, sum(pr.req)))
            print("   The program CANNOT move them: written ones are a hard")
            print("   requirement, so the result will be almost identical to")
            print("   what is already there and changing VARIANT will do "
                  "nothing.")
            print("")
            print("   If what you want is to recompute the whole month from "
                  "scratch,")
            print("   put this in Options.txt:   KEEP EXISTING ONES = NO")
            if n_agreed:
                print("   The %d shifts in GREEN will be kept anyway: that option"
                      % n_agreed)
                print("   only rules over the unmarked 1s, the ones the program "
                      "put there.")
            else:
                print("   CAREFUL: that also loses the agreed shifts.  To keep")
                print("   them, mark them in GREEN TEXT first.")
            print("   " + "!" * 68)
            print("")
    elif not a.keep_ones:
        if n_agreed:
            print("   the whole month is recomputed, but the %d shifts in green "
                  "stay where they are" % n_agreed)
        else:
            print("   the ones already there are ignored (everything is "
                  "recomputed from scratch)")
    for m in pr.warnings:
        print("   WARNING: " + m)

    pr, days, _ = search(pr, sheet, prev_sheet, hist, histT, a)
    if days is None:
        return 1

    print("\n4) HARD CONSTRAINT CHECK")
    bad = verify(pr, days)
    if bad:
        print("   *** THERE ARE %d FAILURES.  I am writing nothing. ***"
              % len(bad))
        for f in bad:
            print("   - " + f)
        return 1
    print("   OK  1. colours respected")
    odd = [str(d) for d in sorted(pr.should)
           if not MIN_PER_DAY <= pr.should[d] <= MAX_PER_DAY]
    print("   OK  2. between %d and %d doctors each day%s"
          % (MIN_PER_DAY, MAX_PER_DAY,
             ", except on day%s %s: what the 'Should' row asks for"
             % ("s" if len(odd) > 1 else "", ", ".join(odd)) if odd else ""))
    print("   OK  3. everybody does the shifts they are due")
    nag = sum(len(p) for p in pr.agreed)
    if a.keep_ones and not pr.touchup:
        ok4 = "the hand-written ones are still in place"
    elif nag:
        ok4 = "the %d agreed shifts (in green) are still in place" % nag
    else:
        ok4 = "(the ones already there were ignored, as you asked)"
    print("   OK  4. %s" % ok4)
    n_forg = sum(len(s) for s in pr.carry_forgiven)
    if n_forg:
        # Saying a plain "OK 5" here would be a lie: there are shifts back to
        # back.  They are the ones the user wrote by hand, and they are
        # respected, but they have to see them.
        print("   OK* 5. nobody repeats within %d day%s, EXCEPT %d shift%s you "
              "wrote" % (pr.gap, "" if pr.gap == 1 else "s",
                         n_forg, "" if n_forg == 1 else "s"))
        print("          by hand that clash%s with the end of last month (they "
              "are listed below)." % ("es" if n_forg == 1 else ""))
    else:
        # a sheet on its own has no last month: claiming the boundary was
        # checked would be a lie
        print("   OK  5. nobody repeats within %d day%s (%s)"
              % (pr.gap, "" if pr.gap == 1 else "s",
                 "not even across the month boundary" if prev_sheet
                 else "there is no last month to check against"))

    # The touch-up summary and the tight-shifts warning already come with
    # report(), which is printed just below and also saved to the .txt.
    text = report(pr, sheet, days, hist, histT, history_notes)
    print(text)

    if a.dry_run:
        path = save_report(a.excel, a.sheet, text)
        print("\n5) DRY RUN: no workbook has been modified.")
        print("   Report saved to: %s" % os.path.basename(str(path)))
        return 0

    # ---- 5) writing ------------------------------------------------------
    if a.out:
        target = a.out
    elif a.overwrite:
        target = a.excel
    else:
        target = output_name(a.excel, a.sheet)

    print("\n5) SAVING")
    if os.path.abspath(target) == os.path.abspath(a.excel):
        backup = "%s.backup-%s.xlsx" % (
            os.path.splitext(a.excel)[0],
            _dt.datetime.now().strftime("%Y%m%d-%H%M%S"))
        try:
            shutil.copy2(a.excel, backup)
            print("   backup: %s" % os.path.basename(backup))
        except Exception as e:
            print("   *** I could not make the backup: %s" % e)
            return 1

    _, running_col = write_rota(sheet, pr, days, hist, histT,
                                write_summary=not a.no_summary,
                                so_far_read=start is not None)
    if not a.no_summary:
        missing = [b for b in BLOCKS if b not in running_col]
        if start is not None and not running_col:
            print("   SO FAR left as it was, with the totals before this "
                  "month; the report has them with this month")
        elif missing:
            print("   WARNING: the SO FAR table is missing the %s columns.  Add "
                  "the header and they will fill themselves in next time."
                  % " and ".join(BLOCK_NAME[b] for b in missing))
    try:
        wb.save(target)
    except PermissionError:
        print("\n   *** I could not save '%s'." % os.path.basename(target))
        print("   Almost certainly because that workbook is OPEN.  Close it and "
              "run again.")
        return 1
    except Exception as e:
        print("\n   *** I could not save: %s" % e)
        return 1

    path = save_report(a.excel, a.sheet, text, keep_previous=pr.touchup)
    print("   rota:    %s" % os.path.basename(target))
    print("   report:  %s" % os.path.basename(str(path)))
    print("\n   Done.")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\nCancelled.")
        sys.exit(1)
    except Exception:
        import traceback
        print("\n" + "=" * 78)
        print(" UNEXPECTED ERROR -- copy all of this and send it to whoever "
              "maintains this")
        print("=" * 78)
        traceback.print_exc()
        sys.exit(1)
