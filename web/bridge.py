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
     "need": {"5": 4},             exactly this many people on these days,
                                   whatever the two above say (JSON keys are text)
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
possible, or "seed": a number, to get a different one.  "asked", if it is there,
is the "gap" that rota was made with.

Everything is said in English, and each answer brings "es" with it: {what it
says: the same in Spanish}.  The page shows one or the other.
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
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, PatternFill

import rota

LETTERS = ("MO", "TU", "WE", "TH", "FR", "SA", "SU")
GREEN, RED, YELLOW = "FF00B050", "FFFF0000", "FFFFFF00"
BEFORE = tuple(rota.BLOCKS) + ("OTHER",)
DEFAULTS = {"weekday": [2, 3], "special": [3, 3], "need": {}, "gap": 3,
            "relax": True, "eves": True, "next_holiday": False, "wishes": "NORMAL",
            "quality": "NORMAL"}


SPANISH = {}                               # what this answer says: {English: Spanish}


def _both(english, spanish):
    SPANISH[english] = spanish
    return english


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


# The same messages in Spanish: rota.py's own sentences, line by line, with what
# goes in each gap numbered from 0.  {0:t} translates what is in the gap too,
# {0:o} only its "or", and {0:rest} turns days between shifts into days off.
IN_SPANISH = {
    # Problem.check
    "IMPOSSIBLE: %s needs %d shifts but at most %d fit (free days: %s)":
        "{0} necesita {1} turnos, pero el máximo posible es {2} (días "
        "disponibles: {3:t})",
    "IMPOSSIBLE: %s has %d shifts; that cannot be a negative number.":
        "{0} tiene {1} turnos, y no puede ser un número negativo.",
    "IMPOSSIBLE: %s has %d hand-written ones but is only due %d shifts.":
        "{0} tiene {1} turnos fijos, pero solo le tocan {2} turnos.",
    "IMPOSSIBLE: %s has %s on days %d and %d, and there have to be %d days "
    "between two shifts.":
        "{0} tiene turnos fijos los días {2} y {3}, y tiene que haber al menos "
        "{4:rest}.",
    "IMPOSSIBLE: there are %d shifts to share out, but the doctors asked for "
    "each day add up to at least %d. Give somebody more shifts, or ask for "
    "fewer doctors a day.":
        "Hay {0} turnos por repartir, pero las personas que pides cada día "
        "suman al menos {1}. Da más turnos a alguien o pide menos personas al "
        "día.",
    "IMPOSSIBLE: there are %d shifts to share out, but at most %d fit. Give "
    "somebody fewer shifts, or ask for more doctors a day.":
        "Hay {0} turnos por repartir, pero el máximo posible es {1}. Da menos "
        "turnos a alguien o pide más personas al día.",
    "IMPOSSIBLE: day %d needs %d doctors and only %d can work it.":
        "El día {0} necesita {1} personas, y disponibles solo hay {2}.",
    "IMPOSSIBLE: day %d has %d hand-written ones (%s) and the maximum per day "
    "is %d. Delete one of them.":
        "El día {0} tiene {1} turnos fijos ({2}) y el máximo de ese día es {3}. "
        "Quita uno.",
    "IMPOSSIBLE: on day %d, %d doctors have to work no matter what, but the "
    "maximum is %d:":
        "El día {0} tienen que trabajar {1} personas sí o sí, pero el máximo es "
        "{2}:",
    "%s: has a hand-written 1": "{0}: tiene ahí un turno fijo",
    "%s: needs %d shifts and, with the days they have free (%s) and the %d-day "
    "gap, EVERY possible rota of theirs goes through day %d":
        "{0}: necesita {1} turnos y, con los días que tiene disponibles ({2}) y "
        "{3:rest}, CUALQUIER reparto posible pasa por el día {4}",
    "Fix it by removing one of the hand-written ones on day %d, or by freeing "
    "up another day for %s.":
        "Para arreglarlo, quita un turno fijo del día {0} o deja libre otro día "
        "para {1:o}.",
    "Fix it by removing one of those ones on day %d.":
        "Para arreglarlo, quita uno de esos turnos fijos del día {0}.",
    # Problem: warnings
    "%s has no number of shifts; assuming 0.":
        "{0} no tiene número de turnos; se cuenta como 0.",
    "%s has a hand-written 1 on day %d over a coloured cell; the 1 wins (hard "
    "constraint 4).":
        "{0} tiene un turno fijo el día {1}, aunque ese día no puede; gana el "
        "turno fijo.",
    "%s: the 1 on day %d clashes with their shift at the end of last month; I "
    "am respecting it anyway, but it is listed at the end as a tight shift.":
        "{0}: el turno fijo del día {1} choca con su turno de finales del mes "
        "anterior; se respeta, pero saldrá en la lista de turnos demasiado "
        "juntos.",
    "I cannot find any history for %s: counted as having 0 previous shifts, so "
    "the fair share will come out skewed. If they are new that is normal; if "
    "not, the name is almost certainly spelled differently in some earlier "
    "sheet (an accent, an extra space).":
        "No hay turnos anteriores de {0}: se cuentan como 0, así que el reparto "
        "saldrá desequilibrado. Si es alguien nuevo, es normal; si no, "
        "seguramente el nombre está escrito de otra forma en un mes anterior "
        "(un acento, un espacio de más).",
    # the days that do not add up, when the search finds nothing
    "day %d: %d doctors left and there should be %s":
        "Día {0}: {1} personas, y debería haber {2:t}",
    "between %d and %d": "entre {0} y {1}",
    # verify
    "[colour] %s has a shift on the %d and that cell is coloured / blocked":
        "{0} tiene turno el día {1}, y ese día no puede",
    "[quota] %s does %d shifts and is due %d":
        "{0} hace {1} turnos y le tocan {2}",
    "[fixed] %s has lost the hand-written 1 of day %d":
        "{0} no tiene turno el día {1}, que es un turno fijo",
    "[gap] %s: shifts on days %d and %d":
        "{0}: los turnos de los días {1} y {2} están demasiado juntos",
    "[gap with last month] %s: day %d is less than %d days from their last "
    "shift of last month":
        "{0}: el día {1} está demasiado cerca de su último turno del mes "
        "anterior",
    "[coverage] day %d has %d doctors": "El día {0} tiene {1} personas",
    "[pinned coverage] day %d has %d doctors and %d were asked for":
        "El día {0} tiene {1} personas y se pedían {2}",
    # tight_pairs
    "%s: days %d and %d (only %d day%s apart)":
        "{0}: días {1} y {2} ({3:rest})",
    "%s: day %d, right after their last shift of last month%s":
        "{0}: día {1}, justo después de su último turno del mes anterior{2:t}",
    # a sheet that cannot be read
    "I cannot find any doctors in sheet '%s'":
        "No hay ninguna persona en la hoja '{0}'",
    "Sheet '%s' has two rows with the same name, '%s' (rows %d and %d). The "
    "program uses the name to link with earlier months, so they have to be "
    "different: add the initial of the second surname, for instance.":
        "La hoja '{0}' tiene dos filas con el mismo nombre, '{1}' (filas {2} y "
        "{3}). El nombre sirve para enlazar con los meses anteriores, así que "
        "tienen que ser distintos: añade, por ejemplo, la inicial del segundo "
        "apellido.",
    "Sheet '%s' has %d day columns, but that month (%02d/%d) only has %d. "
    "Delete the extra columns, or add the letter row (L M X J V S D) above the "
    "numbers and it will be read from there.":
        "La hoja '{0}' tiene {1} columnas de días, pero ese mes ({2}/{3}) solo "
        "tiene {4}. Elimina las que sobran, o añade encima de los números la "
        "fila de letras (L M X J V S D) y se leerá de ahí.",
    "In sheet '%s' the letter row says day %d is a %s ('%s'), but %d %s %d is a "
    "%s. The letters (L M X J V S D) above the day numbers do not match the "
    "month in the sheet name; it usually happens when last month's sheet is "
    "copied and the letters are left as they were. Fix the letters, or rename "
    "the sheet if it is the name that is wrong.":
        "En la hoja '{0}', la fila de letras dice que el día {1} es {2:t} "
        "('{3}'), pero el {4} de {5:t} de {6} es {7:t}. Las letras (L M X J V S "
        "D) que hay encima de los números no coinciden con el mes del nombre de "
        "la hoja; suele pasar al copiar la hoja del mes anterior sin cambiar las "
        "letras. Corrige las letras, o cambia el nombre de la hoja si es lo que "
        "está mal.",
    # starting_totals
    "Sheet '%s' has a %s table, and the %s table next to it is missing %s. Add "
    "those columns to it, or take the %s table out: %s on its own is read as "
    "the totals before this month.":
        "La hoja '{0}' tiene una tabla {1:t}, y a la tabla {2:t} de al lado le "
        "falta: {3:t}. Añade esas columnas o quita la tabla {4:t}: {5:t} sin "
        "ella se lee como los totales anteriores a este mes.",
    # Sheet.should_row_values, on opening a file
    "In sheet '%s', cell %s of the 'Should' row (day %d)":
        "En la hoja '{0}', la celda {1} de la fila 'Debería' (día {2})",
    "%s asks for %d doctors, but the sheet only has %d.":
        "{0:t} pide {1} personas, pero la hoja solo tiene {2}.",
    "In sheet '%s', cell %s of the %s table (%s, %s)":
        "En la hoja '{0}', la celda {1} de la tabla {2:t} ({3}, {4:t})",
    "%s holds a formula, %s. I cannot work formulas out: type the number of %s "
    "instead, or leave the cell empty.":
        "{0:t} tiene una fórmula, {1}, y aquí no se pueden calcular: escribe el "
        "número de {2:t} o deja la celda vacía.",
    "%s holds '%s'. Write the number of %s as a whole number, or leave the cell "
    "empty.":
        "{0:t} tiene '{1}'. Escribe el número de {2:t} como número entero o "
        "deja la celda vacía.",
    "In sheet '%s', %s has %d %s shifts in %s but %d in %s. %s includes this "
    "month, so it cannot be smaller.":
        "En la hoja '{0}', {1} tiene {2} turnos ({3:t}) en {4:t} pero {5} en "
        "{6:t}. {7:t} incluye este mes, así que no puede ser menor.",
    "In sheet '%s', the %s row of %s does not add up: before this month the "
    "blocks come to %d shifts, more than its TOTAL of %d.":
        "En la hoja '{0}', la fila {1:t} de {2} no cuadra: antes de este mes los "
        "tipos de día suman {3} turnos, más que su TOTAL de {4}.",
    "In sheet '%s', the %s table does not match the 1s in the grid, so I cannot "
    "tell what the %s table means:":
        "En la hoja '{0}', la tabla {1:t} no coincide con los 1 de la "
        "cuadrícula, así que no se sabe qué significa la tabla {2:t}:",
    "%s: THIS MONTH says %d, the row has %d (SO FAR minus THIS MONTH: %d)":
        "{0}: ESTE MES dice {1} y la fila tiene {2} (HASTA AHORA menos ESTE "
        "MES: {3})",
    "If this sheet started as a copy of last month's, empty the THIS MONTH "
    "table: SO FAR then counts as the totals before this month. If you changed "
    "1s by hand after the program filled the month, put the totals before this "
    "month in SO FAR (the last number on each line above) and empty THIS MONTH.":
        "Si esta hoja empezó como copia de la del mes anterior, vacía la tabla "
        "ESTE MES: HASTA AHORA contará entonces como los totales anteriores a "
        "este mes. Si cambiaste algún 1 a mano después de que el programa "
        "rellenara el mes, pon en HASTA AHORA los totales anteriores a este mes "
        "(el último número de cada línea de arriba) y vacía ESTE MES.",
}
_AS_PATTERN = [(re.compile(re.sub(r"%\d*([sd])", lambda m: "(.*)"
                                  if m.group(1) == "s" else r"(-?\d+)",
                                  re.escape(english))), spanish)
               for english, spanish in IN_SPANISH.items()]
TERMS = {                                  # what can be in a gap
    "none": "ninguno", "shifts": "turnos", "SO FAR (HASTA AHORA)": "HASTA AHORA",
    "doctors for that day": "personas de ese día",
    "THIS MONTH (ESTE MES)": "ESTE MES", "M-T-W": "L-M-X", "S-S": "S-D",
    "Pre-holiday": "Prefestivo", "Holiday": "Festivo", "Monday": "lunes",
    "Tuesday": "martes", "Wednesday": "miércoles", "Thursday": "jueves",
    "Friday": "viernes", "Saturday": "sábado", "Sunday": "domingo",
    " (you put it there by hand: it is respected, but there it is)":
        " (lo fijaste tú: se respeta, pero ahí está)",
}
TERMS.update((english.capitalize(), next(k for k, v in rota.MONTHS_ES.items()
                                         if v == n))
             for english, n in rota.MONTHS_EN.items())


class _Gap(str):
    def __format__(self, how):
        if how == "rest":
            off = int(self) - 1
            return "%s día%s entre turnos" % (
                off or "sin", " libre" if off == 1 else "s libres")
        if how == "o":
            return self.replace(" or ", " o ")
        if how == "t":
            return _translate(self) or ", ".join(TERMS.get(x, x)
                                                 for x in self.split(", "))
        return str(self)


def _translate(line):
    """A line of rota.py's in Spanish, or None if it is not one of them."""
    if line in TERMS:
        return TERMS[line]
    for pattern, spanish in _AS_PATTERN:
        m = pattern.fullmatch(line)
        if m:
            return re.sub(r"\b1 (turno|persona)s( fijo)?s?\b", r"1 \1\2",
                          spanish.format(*map(_Gap, m.groups())))


def _say(text):
    """What rota.py says, in the page's words and in both languages."""
    if text in SPANISH:
        return text                        # said here, not there
    spanish = []
    for line in text.split("\n"):
        line = " ".join(line.split())
        bullet = "- " if line.startswith("- ") else ""
        said = _translate(line[len(bullet):]) or line[len(bullet):]
        spanish.append(bullet + said[:1].upper() + said[1:])
    for pattern, new in WORDS:
        text = re.sub(pattern, new, text)
    return _both(text[:1].upper() + text[1:], "\n".join(spanish))


def _whole(x, low, high):
    return isinstance(x, int) and not isinstance(x, bool) and low <= x <= high


def _title(m, names=rota.MONTHS_EN):
    return "%s %d" % (next(k for k, v in names.items()
                           if v == m["month"]).capitalize(), m["year"])


def _in_spanish(m):
    return _title(m, rota.MONTHS_ES).lower().replace(" ", " de ")


def _of_month(m, text):
    return _both("%s: %s" % (_title(m), text),
                 "%s: %s" % (_in_spanish(m).capitalize(), SPANISH[text]))


def _clean(name):
    """Pasted text may bring characters nobody sees and no workbook takes."""
    return " ".join(ILLEGAL_CHARACTERS_RE.sub(
        "", re.sub(r"\s", " ", name)).split())


def _name_mistakes(people):
    """Names rota.py would mix up, or drop without a word."""
    out, seen = [], set()
    for i, p in enumerate(people):
        name = _clean(p["name"])
        if not name:
            out.append(_both("Person %d has no name." % (i + 1),
                             "La persona %d no tiene nombre." % (i + 1)))
        elif name.casefold() in seen:
            out.append(_both(
                "Two people are called %s. Add an initial to tell them apart."
                % name, "Hay dos personas que se llaman %s. Añade una inicial "
                "para distinguirlas." % name))
        # rota.py would take this name for the row that closes the list, and
        # leave out everybody below it
        elif rota._starts_with_label(name, rota.STOP_LABELS):
            out.append(_both(
                "The name %s starts with a word kept for totals. Write it "
                "another way." % name, "El nombre %s empieza por una palabra "
                "reservada para los totales. Escríbelo de otra forma." % name))
        seen.add(name.casefold())
    return out


def _need(m):
    """{day: people} of the days in the month.  A month changed to a shorter
    one may keep a few beyond its end."""
    n = calendar.monthrange(m["year"], m["month"])[1]
    return {int(d): x for d, x in m.get("need", {}).items() if int(d) <= n}


def _counted(m, first):
    """Who matters in a month already past: those with shifts, or with totals
    from before it if it is the first month."""
    return [p for p in m["people"] if p["days"] or (first and p["before"])]


def _mistakes(m):
    """What is missing or mistyped, before bothering the solver with it."""
    if not m["people"]:
        return [_both("Add the people who share the shifts.",
                      "Añade a las personas que se reparten los turnos.")]
    n = calendar.monthrange(m["year"], m["month"])[1]
    out = []
    for what, que, (low, high) in (
            ("weekdays", "entre semana", m["weekday"]),
            ("weekends and holidays", "los fines de semana y festivos",
             m["special"])):
        if not (_whole(low, 0, 999) and _whole(high, 0, 999) and low <= high):
            out.append(_both(
                "People a day on %s: write two whole numbers, the smaller one "
                "first." % what, "Personas al día %s: escribe dos números "
                "enteros, el menor primero." % que))
    for d, x in sorted(_need(m).items()):
        if not _whole(x, 0, len(m["people"])):
            out.append(_both(
                "Day %d: write how many people work it, from 0 to %d, or leave "
                "it empty." % (d, len(m["people"])), "Día %d: escribe cuántas "
                "personas trabajan, de 0 a %d, o déjalo vacío."
                % (d, len(m["people"]))))
    out += _name_mistakes(m["people"])
    for p in m["people"]:
        if _clean(p["name"]) and not _whole(p["shifts"], 0, n):
            who = (_clean(p["name"]), n)
            out.append(_both("%s needs a number of shifts, from 0 to %d." % who,
                             "%s necesita un número de turnos, de 0 a %d." % who))
    for k, e in enumerate(m["earlier"]):
        out += [_of_month(e, x) for x in _name_mistakes(_counted(e, k == 0))]
    for p in (m["earlier"] or [m])[0]["people"]:
        if not all(_whole(x, 0, 9999) for x in (p["before"] or {}).values()
                   if x is not None):
            out.append(_both("%s: the shifts done before have to be whole "
                             "numbers." % _clean(p["name"]),
                             "%s: los turnos hechos antes tienen que ser números "
                             "enteros." % _clean(p["name"])))
    return out


def _write(wb, m, solved, first, spanish=False):
    """Adds the month to the workbook as a sheet rota.py can read.

    `solved`: with its rota (a month already past, or a file to save).  If not,
    only the 'Must work' days go in: to rota.py every 1 it finds is fixed.
    `first`: it is the first month there is, the one that carries `before`."""
    n = calendar.monthrange(m["year"], m["month"])[1]
    ws = wb.create_sheet(_title(m, rota.MONTHS_ES if spanish
                                else rota.MONTHS_EN))

    def paint(cell, colour):
        cell.fill = PatternFill("solid", fgColor=colour)

    for d in range(1, n + 1):
        c = ws.cell(1, d + 2, ("LMXJVSD" if spanish else LETTERS)[
            datetime.date(m["year"], m["month"], d).weekday()])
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
    if _need(m):
        # rota.py's own 'Should' row: it ends the list of people, and pins the
        # number of people of each day it has
        r = len(m["people"]) + 3
        ws.cell(r, 2, "Debería" if spanish else "Should")
        for d, x in _need(m).items():
            ws.cell(r, d + 2, x)
    if first and any(p["before"] for p in m["people"]):
        ws.cell(1, n + 4, "HASTA AHORA" if spanish else "SO FAR")
        for k, title in enumerate(
                ("L-M-X", "JUEVES", "VIERNES", "S-D", "PREFESTIVO",
                 "FESTIVOS", "TOTAL") if spanish else
                ("M-T-W", "THURSDAY", "FRIDAY", "SAT-SUN", "PRE-HOLIDAY",
                 "HOLIDAYS", "TOTAL")):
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
    # rota.py's notes about its 'Should' row are for whoever copied a sheet
    # with one: here the numbers were typed for this month
    notes = [_say(w) for w in pr.warnings if "'Should' row" not in w]
    if not errors and gap < m["gap"]:
        notes.append(_both("There is no rota with that much rest between "
                           "shifts, so some will be closer together.",
                           "No hay ningún cuadrante con tanto descanso entre "
                           "turnos, así que algunos quedarán más juntos."))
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
            out["broken"].append(_both(
                "The rules ask for another number of people on these days: "
                + ", ".join(crowd), "Las reglas piden otro número de personas "
                "estos días: " + ", ".join(crowd)))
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
    # same rest, or shifts nobody asked to move would have to.  Measured
    # without the new 'Must work' days: one of them next to a shift is no reason
    # to give anybody less rest while there is another way.  Nor when the rota is
    # updated because more rest is asked for now.
    gap = None
    if update and m["relax"] and m.get("asked", m["gap"]) >= m["gap"]:
        old = [dict(p, must=[d for d in p["must"] if d in p["days"]])
               for p in m["people"]]
        gap = rota.rota_gap(*_read(dict(m, people=old), True)[:2])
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
        out["problems"] = [_both(
            "I couldn't find a rota that meets every rule. These days don't add "
            "up in the closest one:", "No he encontrado ningún cuadrante que "
            "cumpla todas las reglas. En el que más se acerca, estos días no "
            "cuadran:")] + [
            _say(line.strip(" -")) for line in screen.getvalue().splitlines()
            if line.startswith("   - day ")]
        return out
    bad = rota.verify(pr, days)
    if bad:
        out["problems"] = [_both(
            "The rota that came out breaks a rule, so it isn't shown:",
            "El cuadrante que ha salido incumple una regla, así que no se "
            "muestra:")] + [_say(t) for t in bad]
        return out
    days = [sorted(s) for s in days]
    done = [dict(p, days=s) for p, s in zip(m["people"], days)]
    return dict(_check(dict(m, made=True, people=done)), days=days)


# --- files ------------------------------------------------------------------

RULES = ("Rules", "Reglas")                # a sheet after the months; rota.py never reads it
RULES_HEAD = ("Month", "Weekdays: fewest", "Weekdays: most",
              "Weekends and holidays: fewest", "Weekends and holidays: most",
              "Days off between shifts", "Less rest if there is no other way",
              "The day before a holiday counts too",
              "The 1st of next month is a holiday", "Rota",
              "Wishes count", "Search")
RULES_HEAD_ES = ("Mes", "Entre semana: mínimo", "Entre semana: máximo",
                 "Fines de semana y festivos: mínimo",
                 "Fines de semana y festivos: máximo",
                 "Días libres entre turnos", "Menos descanso si no hay otra forma",
                 "La víspera de un festivo también cuenta",
                 "El día 1 del mes siguiente es festivo", "Cuadrante",
                 "Las preferencias cuentan", "Búsqueda")
# rota.py and _saved_rules read these words in both languages
CELLS_ES = {"Shifts": "Turnos", "Person": "Persona",
            "TOTAL SHIFTS": "TOTAL GUARDIAS", "YES": "SÍ", "MADE": "HECHO",
            "NOT MADE": "SIN HACER", "NONE": "NINGUNA", "LOW": "BAJA",
            "HIGH": "ALTA", "MAXIMUM": "MÁXIMA", "FAST": "RÁPIDA"}


def _save(months, spanish):
    months = [m for m in months if m["people"]]
    problems = [_of_month(m, x)
                for m in months for x in _name_mistakes(m["people"])]
    if problems or not months:
        return {"problems": problems or [_both(
            "There is nobody to save yet.", "Todavía no hay nadie que guardar.")]}

    def word(x):
        return CELLS_ES.get(x, x) if spanish else x

    wb = _empty_book()
    for k, m in enumerate(months):
        ws = _write(wb, m, m["made"], k == 0, spanish)
        ws.cell(2, 1, word("Shifts"))
        ws.cell(2, 2, word("Person"))
        ws.freeze_panes = "C3"
        ws.column_dimensions["B"].width = 24
        n = calendar.monthrange(m["year"], m["month"])[1]
        for d in range(1, n + 1):
            ws.column_dimensions[ws.cell(2, d + 2).column_letter].width = 4
        if m["made"]:
            r = len(m["people"]) + 3 + bool(_need(m))
            ws.cell(r, 2, word("TOTAL SHIFTS"))
            for d in range(1, n + 1):
                ws.cell(r, d + 2, sum(d in p["days"] for p in m["people"]))
    titles = wb.sheetnames
    ws = wb.create_sheet(RULES[spanish])
    ws.append(RULES_HEAD_ES if spanish else RULES_HEAD)
    for title, m in zip(titles, months):
        ws.append([title] + m["weekday"] + m["special"] + [m["gap"] - 1]
                  + [word("YES" if m[k] else "NO")
                     for k in ("relax", "eves", "next_holiday")]
                  + [word("MADE" if m["made"] else "NOT MADE"),
                     word(m["wishes"]), word(m["quality"])])
    for c in ws[1]:
        ws.column_dimensions[c.column_letter].width = len(c.value) + 2
    out = io.BytesIO()
    wb.save(out)
    return {"file": base64.b64encode(out.getvalue()).decode("ascii")}


def _level(x, levels):
    """'MÁXIMA' or 'MAXIMUM' -> 'MAXIMUM'.  A file can say anything, and one
    from before there were any says nothing: 'NORMAL'."""
    value = levels.get(rota._key(x or ""), levels["NORMAL"])
    return next(k for k in levels if levels[k] == value)


def _saved_rules(wb):
    """{month title: its rules}, from a file saved by the page."""
    out = {}
    for name in set(RULES) & set(wb.sheetnames):
        for row in wb[name].iter_rows(min_row=2, max_col=len(RULES_HEAD),
                                      values_only=True):
            off, flags = row[5], [rota.YES_NO.get(rota._key(x), False)
                                  for x in row[6:9]]
            out[str(row[0])] = {
                "weekday": list(row[1:3]), "special": list(row[3:5]),
                "gap": off + 1 if _whole(off, 0, 2) else DEFAULTS["gap"],
                "relax": flags[0], "eves": flags[1], "next_holiday": flags[2],
                "made": row[9] not in ("NOT MADE", CELLS_ES["NOT MADE"]),
                "wishes": _level(row[10], rota.GREEN_LEVELS),
                "quality": _level(row[11], rota.QUALITY_LEVELS)}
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
            raise ValueError(_both(
                "it has no weekday letters and no month in its name. Rename it, "
                "for example 'August 2026'", "no tiene letras de los días de la "
                "semana ni un mes en el nombre. Cámbiale el nombre, por ejemplo "
                "a 'Agosto 2026'"))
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
        raise ValueError(_both(
            "its weekdays don't match any month near %d" % year,
            "sus días de la semana no coinciden con ningún mes cercano a %d"
            % year))
    return sheet, min(fits, key=lambda f: abs((f[0] - year) * 12
                                              + f[1] - month)), True


def _month_from(sheet, when, rules, is_last, notes):
    """The sheet as the page's own data.  What could not be read goes in
    `notes`."""
    quota = [sheet.quota[r] for r in sheet.rows]
    ones = [sheet.fixed[r] for r in sheet.rows]
    # Many keep 31 columns all year round: there is no 31 June
    real = set(range(1, calendar.monthrange(*when)[1] + 1))
    loose = any(sheet.fixed[r] - sheet.agreed[r] for r in sheet.rows)
    full = any(ones) and all(len(x) == q for x, q in zip(ones, quota))
    m = dict(DEFAULTS, year=when[0], month=when[1],
             holidays=sorted(sheet.holidays & real))
    # Is it a finished rota, or a month to do with some shifts written in?
    # Past months count as finished: what they did is what counts.
    m["made"] = full or (loose and not is_last)
    m.update(rules or {})
    try:
        m["need"] = {str(d): x for d, x in sheet.should_row_values().items()
                     if d in real}
    except ValueError as e:
        why = _say(str(e))
        notes.append(_both(
            "The people needed each day in %s were left out: %s"
            % (_title(m), why), "Las personas necesarias de cada día de %s se "
            "han dejado fuera: %s" % (_in_spanish(m), SPANISH[why][:1].lower()
                                       + SPANISH[why][1:])))
    m["people"] = []
    lost = set().union(*ones) - real
    if lost:
        what = (_title(m), len(real), ", ".join(map(str, sorted(lost))))
        notes.append(_both(
            "%s has %d days: the shifts in the columns after them (%s) were "
            "left out." % what, "%s tiene %d días: los turnos de las columnas "
            "que sobran (%s) se han dejado fuera."
            % ((_in_spanish(m).capitalize(),) + what[1:])))
    for r, q, x in zip(sheet.rows, quota, ones):
        x, veto = x & real, sheet.vetoes[r] & real
        must = (sheet.agreed[r] & real if m["made"] else x) - veto
        days = x if m["made"] else set()
        off = {d for d, k in sheet.state[r].items()
               if k == rota.BLOCKED and d in real - must} | veto
        like = {d for d, k in sheet.state[r].items()
                if k == rota.GREEN and d in real}
        m["people"].append({
            "name": sheet.names[r],
            "shifts": len(days) if q is None and m["made"] else q,
            "off": sorted(off), "like": sorted(like - off - must),
            "must": sorted(must), "days": sorted(days), "before": None})
    return m


def _load(data):
    """(workbook, does it need results it has not got?).  Excel saves the result
    of each formula next to it, and that is what is read.  Other programs save
    none: then the formulas stay, and only matter if they are not totals, which
    nobody reads."""
    wb = openpyxl.load_workbook(io.BytesIO(data))
    # _cells: iter_rows() would create every empty cell down to the last row
    formulas = {(ws.title, at): str(c.value) for ws in wb.worksheets
                for at, c in ws._cells.items() if c.data_type == "f"}
    if formulas:
        solved = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        if any(solved[name].cell(*at).value is not None for name, at in formulas):
            return solved, False
    return wb, not all(re.search("SUM|COUNT", x) for x in formulas.values())


def _open(data, filename, today):
    try:
        wb, unsolved = _load(data)
    except Exception:          # openpyxl raises a different one for each kind of bad file
        return {"problems": [_both(
            "%s couldn't be opened. It has to be an Excel workbook (.xlsx)."
            % filename, "No se ha podido abrir %s. Tiene que ser un libro de "
            "Excel (.xlsx)." % filename)]}
    rota.MANUAL_HOLIDAYS, rota.LAST_DAY_IS_PRE_HOLIDAY = {}, {}
    rota.DEFAULT_YEAR, rota.MANUAL_SHEET_DATE = None, {}
    found, notes, last = {}, [], None
    if unsolved:
        notes.append(_both(
            "The formulas in %s have no saved results, so they can't be read. "
            "Open it in Excel, save it and open it here again."
            % filename, "Las fórmulas de %s no tienen guardado el resultado, así "
            "que no se pueden leer. Ábrelo en Excel, guárdalo y vuelve a "
            "abrirlo aquí." % filename))
    for name in wb.sheetnames:
        try:
            sheet, when, guessed = _dated(wb, name, filename, last, today)
        except rota.NotAMonth:
            continue                       # a cover page, a summary, the rules
        except ValueError as e:
            why = _say(str(e))
            porque = SPANISH[why][:1].lower() + SPANISH[why][1:]
            notes.append(_both(
                "'%s' was left out: %s." % (name, why.rstrip(".")),
                "'%s' se ha dejado fuera: %s." % (name, porque.rstrip("."))))
            continue
        title = {"year": when[0], "month": when[1]}
        if when in found:
            notes.append(_both(
                "'%s' was left out: there was already a sheet for %s."
                % (name, _title(title)), "'%s' se ha dejado fuera: ya había una "
                "hoja de %s." % (name, _in_spanish(title))))
            continue
        if guessed:
            notes.append(_both(
                "'%s' was read as %s. If that's wrong, change the month."
                % (name, _title(title)), "'%s' se ha leído como %s. Si no es "
                "así, cambia el mes." % (name, _in_spanish(title))))
        found[when], last = sheet, when
    if not found:
        return {"problems": [_both(
            "There is no month to open in %s. A month has a row with the day "
            "numbers 1, 2, 3… and the names below, to their left." % filename,
            "En %s no hay ningún mes que abrir. Un mes tiene una fila con los "
            "números de los días, 1, 2, 3…, y los nombres debajo, a su "
            "izquierda." % filename)] + notes}
    rules = _saved_rules(wb)
    months = []
    for when in sorted(found):
        sheet, is_last = found[when], when == max(found)
        own = rules.get(sheet.name)
        m = _month_from(sheet, when, own, is_last, notes)
        months.append(m)
        written = sum(len(p["must"]) for p in m["people"])
        if own is None and is_last and not m["made"] and written:
            notes.append(_both(
                "%d shifts already written in %s are now 'Must work' days."
                % (written, _title(m)), "Los turnos que ya estaban escritos en "
                "%s (%d) ahora son turnos fijos." % (_in_spanish(m), written)))
    try:
        start = rota.starting_totals(found[min(found)])
    except ValueError as e:
        start = None
        why = _say(str(e))
        notes.append(_both(
            "The totals from before %s were left out: %s"
            % (_title(months[0]), why), "Los totales anteriores a %s se han "
            "dejado fuera: %s" % (_in_spanish(months[0]),
                                  SPANISH[why][:1].lower() + SPANISH[why][1:])))
    for p in months[0]["people"]:
        if start and start[1].get(p["name"]):
            blocks = start[0][p["name"]]
            p["before"] = dict(blocks, OTHER=start[1][p["name"]]
                               - sum(blocks.values()))
    return {"problems": [], "notes": notes, "months": months}


# --- what worker.js calls ---------------------------------------------------
# JSON text both ways (files as base64): nothing to convert or to leak.

def _answer(what, *question):
    SPANISH.clear()
    return json.dumps(dict(what(*question), es=SPANISH))


def check(text):
    return _answer(_check, json.loads(text))


def make(text, progress=None):
    return _answer(_make, json.loads(text), progress)


def save_file(text):
    q = json.loads(text)
    return _answer(_save, q["months"], q["spanish"])


def open_file(text, today=None):
    q = json.loads(text)
    return _answer(_open, base64.b64decode(q["data"]), q["name"],
                   today or datetime.date.today())
