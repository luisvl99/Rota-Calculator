#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
The web page's side: web/bridge.py turns the page's plain data into a month
rota.py can read, and rota.py's answers into words for somebody who has no
workbook.  Of the page itself (HTML and JavaScript) only this is covered here:
that its fixed text is in Spanish too.
"""
import ast
import base64
import calendar
import collections
import datetime
import html.parser
import io
import json
import os
import re
import sys
import unittest
import unittest.mock
import zipfile

import openpyxl
from openpyxl.chart import BarChart
from openpyxl.styles import PatternFill
from openpyxl.styles.colors import Color

import common
from common import R

sys.path.insert(0, os.path.join(common.ROOT, "web"))
import bridge               # noqa: E402


def person(name, shifts, off=(), like=(), must=(), days=(), before=None):
    return {"name": name, "shifts": shifts, "off": list(off),
            "like": list(like), "must": list(must), "days": list(days),
            "before": before}


def month(people, weekday=(1, 1), special=(1, 1), **kw):
    """November 2026 (30 days, starts on a Sunday) unless told otherwise."""
    m = {"year": 2026, "month": 11, "holidays": [], "eves": True,
         "next_holiday": False, "weekday": list(weekday), "special": list(special),
         "need": {}, "gap": 3,
         "relax": True, "wishes": "NORMAL", "quality": "NORMAL",
         "made": any(p["days"] for p in people),
         "people": people, "earlier": []}
    m.update(kw)
    return m


class Bridge(unittest.TestCase):
    def setUp(self):
        restore = common.settings_restored()
        restore.__enter__()
        self.addCleanup(restore.__exit__, None, None, None)
        R.ITERATIONS, R.RESTARTS = 40000, 2

    def ask(self, what, m, *more):
        out = json.loads(getattr(bridge, what)(json.dumps(m), *more))
        # whatever it says, in any test, has to come in Spanish too
        for kind in ("problems", "notes", "broken", "close"):
            for text in out.get(kind, ()):
                self.assertIn(text, out["es"])
                self.assertNotEqual(text, out["es"][text])
        return out

    def assert_obeys(self, m, out):
        """The rules, counted here again from the page's own data."""
        self.assertEqual(out["problems"], [])
        n = calendar.monthrange(m["year"], m["month"])[1]
        for p, days in zip(m["people"], out["days"]):
            self.assertEqual(len(days), p["shifts"], p["name"])
            self.assertFalse(set(days) & set(p["off"]), p["name"])
            self.assertTrue({d for d in p["must"] if d <= n} <= set(days))
        for d in range(1, n + 1):
            eve = m["eves"] and (d + 1 in m["holidays"]
                                 or (d == n and m["next_holiday"]))
            special = (d in m["holidays"] or eve
                       or calendar.weekday(m["year"], m["month"], d) >= 5)
            low, high = m["special" if special else "weekday"]
            if str(d) in m["need"]:
                low = high = m["need"][str(d)]
            self.assertTrue(low <= sum(d in x for x in out["days"]) <= high, d)


class AMonthWithNoExcel(Bridge):
    def test_it_comes_out_and_obeys_every_rule(self):
        people = [person("Person %d" % i, 7, off=[i, i + 10], like=[i + 5])
                  for i in range(1, 11)]
        people[0]["must"] = [20]
        m = month(people, weekday=(2, 3), special=(2, 4), holidays=[12])
        seen = []
        out = self.ask("make", m, lambda k, n: seen.append((k, n)))
        self.assert_obeys(m, out)
        self.assertEqual(seen, [(1, 2), (2, 2)])

    def test_weekends_can_be_left_empty(self):
        # an office: closed on Thursday 12, but open on the Wednesday before,
        # so 20 of the 21 days from Monday to Friday need somebody
        m = month([person("Ana", 7), person("Ben", 7), person("Caz", 6)],
                  special=(0, 0), holidays=[12], eves=False, next_holiday=True,
                  gap=1)
        self.assert_obeys(m, self.ask("make", m))
        self.assertEqual(self.ask("check", dict(m, eves=True))["high"], 18)

    def test_the_eve_of_a_holiday_on_the_1st_counts_as_one(self):
        # 30 November 2026 is a Monday
        m = month([person("P%d" % i, 8) for i in range(5)], special=(2, 2),
                  next_holiday=True)
        self.assertEqual(self.ask("check", m)["low"], 20 + 2 * 10)
        self.assert_obeys(m, self.ask("make", m))

    def test_days_after_the_end_of_the_month_are_ignored(self):
        # painted in a month of 31 days, then changed to February
        m = month([person("P%d" % i, 7, off=[31], must=[30] if not i else [])
                   for i in range(4)], month=2, holidays=[30])
        self.assert_obeys(m, self.ask("make", m))

    def test_a_day_with_its_own_number_of_people(self):
        # Thursday 5 needs everybody but two, Friday 6 nobody, Saturday 7 one
        m = month([person("P%d" % i, 10 - (i == 5)) for i in range(6)],
                  weekday=(2, 2), special=(2, 2), gap=2,
                  need={"5": 4, "6": 0, "7": 1})
        out = self.ask("check", m)
        self.assertEqual((out["low"], out["high"], out["notes"]), (59, 59, []))
        self.assert_obeys(m, self.ask("make", m))

    def test_the_rules_of_one_month_do_not_leak_into_the_next(self):
        tight = month([person("P%d" % i, 10) for i in range(3)], gap=1,
                      next_holiday=True, special=(1, 1))
        self.ask("check", tight)
        self.ask("check", month([person("P", 1)], weekday=(2, 3), special=(3, 3)))
        self.assertEqual((R.IDEAL_GAP, R.LAST_DAY_IS_PRE_HOLIDAY), (3, {}))
        self.assertEqual((R.MIN_PER_DAY, R.MAX_PER_DAY), (2, 3))


class WhatThePageSays(Bridge):
    def problems(self, people, **kw):
        out = self.ask("check", month(people, **kw))
        self.assertTrue(out["problems"], "no problem was found")
        for text in out["problems"]:
            # words that only mean something with the workbook or Options.txt
            self.assertIsNone(
                re.search(r"doctor|IMPOSSIBLE|written|column|cell|Options|"
                          r"COVERAGE|\(in green\)|sheet|\b1s?\b people", text), text)
        self.assertNotIn("days", self.ask("make", month(people, **kw)))
        return " / ".join(out["problems"])

    def test_nobody_yet(self):
        self.assertIn("Add the people", self.problems([]))

    def test_names_that_rota_py_could_not_tell_apart_or_would_drop(self):
        self.assertIn("Two people are called ana", self.problems(
            [person("Ana", 15), person(" ana ", 15)]))
        self.assertIn("Person 2 has no name", self.problems(
            [person("Ana", 15), person(" ", 15)]))
        # it closes the list of names: whoever came below was lost
        self.assertIn("kept for totals", self.problems(
            [person("Ana", 10), person("Total Ben", 10), person("Caz", 10)]))

    def test_a_number_left_empty(self):
        self.assertIn("needs a number", self.problems([person("Ana", None)]))
        self.assertIn("People a day on weekdays", self.problems(
            [person("Ana", 5)], weekday=(3, 2)))

    def test_people_needed_on_a_day(self):
        two = [person("Ana", 3), person("Ben", 3)]
        self.assertIn("Day 3: write how many people work it, from 0 to 2",
                      self.problems(two, need={"3": 5}))
        self.assertIn("Day 4:", self.problems(two, need={"4": 2.5}))
        # one that asks for more than all the shifts there are
        self.assertIn("Give somebody more shifts",
                      self.problems(two, need={str(d): 2 for d in range(1, 5)}))

    def test_shifts_that_do_not_add_up(self):
        self.assertIn("20 shifts to share out", self.problems(
            [person("Ana", 10), person("Ben", 10)]))
        self.assertIn("at most 30 fit", self.problems(
            [person("P%d" % i, 10) for i in range(4)]))

    def test_a_person_without_enough_free_days(self):
        self.assertIn("Ana needs 5 shifts but at most 1 fit", self.problems(
            [person("Ana", 5, off=range(2, 31)), person("Ben", 10),
             person("Caz", 10), person("Dee", 5)]))

    def test_must_work_days(self):
        rest = [person("P%d" % i, 9) for i in range(3)]
        self.assertIn("'Must work' days but is only due 1 shift", self.problems(
            [person("Ana", 1, must=[3, 9])] + rest))
        self.assertIn(
            "Ana has 'Must work' on days 3 and 4, and there have to be at "
            "least 2 days off between shifts.",
            self.problems([person("Ana", 3, must=[3, 4])] + rest, relax=False))
        self.assertIn("maximum per day is 1", self.problems(
            [person("Ana", 2, must=[3]), person("Ben", 1, must=[3])] + rest))

    def test_days_nobody_can_avoid(self):
        text = self.problems(
            [person("Ana", 1, off=set(range(1, 31)) - {5}),
             person("Ben", 1, off=set(range(1, 31)) - {5})]
            + [person("P%d" % i, 7) for i in range(4)])
        self.assertIn("On day 5, 2 people have to work no matter what", text)

    def test_when_the_search_finds_nothing_it_says_which_days_fail(self):
        R.ITERATIONS, R.RESTARTS = 1, 1
        text = " / ".join(self.ask("make", month(
            [person("P%d" % i, 10) for i in range(3)], relax=False))["problems"])
        self.assertIn("couldn't find a rota", text)
        self.assertRegex(text, r"Day \d+: \d+ (people|person), and there should be 1")
        self.assertNotIn("QUALITY", text)

    def test_closer_shifts_are_announced_and_then_listed(self):
        # 2 people for 30 days: every other day is the best there is
        m = month([person("Ana", 15), person("Ben", 15)])
        self.assertIn("closer together", " ".join(self.ask("check", m)["notes"]))
        out = self.ask("make", m)
        self.assert_obeys(m, out)
        # the page asks for days OFF, rota.py says how many days apart
        self.assertEqual(out["broken"], [])
        self.assertRegex(" ".join(out["close"]),
                         r"Ana: days \d+ and \d+ \(1 day off between shifts\)")
        self.assertTrue(self.ask("check", dict(m, relax=False))["problems"])


class AfterItIsMade(Bridge):
    def made(self, people, **kw):
        m = month(people, **kw)
        out = self.ask("make", m)
        self.assert_obeys(m, out)
        self.assertEqual((out["broken"], out["close"]), ([], []))
        return dict(m, made=True, people=[dict(p, days=d) for p, d
                                          in zip(people, out["days"])])

    def moved(self, m, out):
        return [set(p["days"]) ^ set(d) for p, d in zip(m["people"], out["days"])]

    def ten(self):
        return self.made([person("P%d" % i, 7, off=[i]) for i in range(1, 11)],
                         weekday=(2, 3), special=(2, 3))

    def test_somebody_cannot_do_a_day_after_all(self):
        m = self.ten()
        a, b = m["people"][:2]
        day = a["days"][3]
        a["off"].append(day)
        b["must"].append(b["days"][0])
        self.assertEqual(self.ask("check", m)["broken"][0],
                         "P1 has a shift on day %d, which is ruled out for them" % day)
        out = self.ask("make", dict(m, update=True))
        self.assert_obeys(m, out)
        moved = self.moved(m, out)
        self.assertIn(day, moved[0])
        # that shift goes to somebody, who may have to give one back
        self.assertLessEqual(sum(map(len, moved)), 4)
        # made from scratch, nearly everything would move
        self.assertGreater(sum(map(len, self.moved(m, self.ask("make", m)))), 20)

    def test_a_change_of_shifts_or_of_people_moves_little_too(self):
        m = self.ten()
        m["people"][0]["shifts"], m["people"][1]["shifts"] = 8, 6
        out = self.ask("make", dict(m, update=True))
        self.assert_obeys(m, out)
        self.assertLessEqual(sum(map(len, self.moved(m, out))), 6)
        m = self.ten()
        m["people"][0]["shifts"] = 4
        m["people"].append(person("New", 3))
        self.assertIn("New does 0 shifts and is due 3", self.ask("check", m)["broken"])
        out = self.ask("make", dict(m, update=True))
        self.assert_obeys(m, out)
        self.assertLessEqual(sum(map(len, self.moved(m, out))), 10)

    def test_it_still_moves_little_when_there_has_to_be_less_rest(self):
        # 11 shifts with 2 days off in between do not fit in 30 days.  The
        # second attempt, with less rest, used to nail down the whole old rota
        m = self.made([person(n, 10) for n in ("Ana", "Ben", "Caz")])
        m["people"][0]["shifts"], m["people"][1]["shifts"] = 11, 9
        out = self.ask("make", dict(m, update=True))
        self.assert_obeys(m, out)
        self.assertTrue(out["close"])
        self.assertLessEqual(sum(map(len, self.moved(m, out))), 6)

    def test_shifts_that_were_already_close_are_left_alone(self):
        # four people in turn, except that P0 and P2 swapped days 5 and 3 on
        # their own account, which leaves each of them with one day off
        turns = [[d for d in range(1, 31) if d % 4 == k] for k in (1, 2, 3, 0)]
        turns[0][1], turns[2][0] = 3, 5
        m = month([person("P%d" % i, len(x), days=x) for i, x in enumerate(turns)])
        m["people"][1]["off"].append(30)
        out = self.ask("make", dict(m, update=True))
        self.assert_obeys(m, out)
        self.assertEqual([sorted(x) for x in self.moved(m, out)],
                         [[29, 30], [29, 30], [], []])
        self.assertEqual(len(out["close"]), 2)

    def test_a_new_must_work_day_next_to_a_shift_takes_no_rest_away(self):
        # the new day made it look as if the old rota already had less rest,
        # and then others lost theirs to save a couple of moves
        m = self.ten()
        for i in range(4):
            people = [dict(p) for p in m["people"]]
            days = people[i]["days"]
            people[i]["must"] = [next(d + 1 for d in days if 9 < d < 28)]
            changed = dict(m, people=people)
            out = self.ask("make", dict(changed, update=True))
            self.assert_obeys(changed, out)
            self.assertEqual(out["close"], [])

    def test_a_day_that_needs_more_people_after_all(self):
        m = self.ten()
        day = next(d for d in range(2, 30) if calendar.weekday(2026, 11, d) < 5
                   and sum(d in p["days"] for p in m["people"]) == 2)
        m["need"] = {str(day): 5}
        self.assertEqual(self.ask("check", m)["broken"], [
            "The rules ask for another number of people on these days: %d" % day])
        out = self.ask("make", dict(m, update=True))
        self.assert_obeys(m, out)
        self.assertEqual(sum(day in d for d in out["days"]), 5)
        self.assertLessEqual(sum(map(len, self.moved(m, out))), 10)

    def test_a_change_that_breaks_nothing_needs_nothing(self):
        m = self.ten()
        p = m["people"][0]
        p["off"].append(next(d for d in range(2, 31) if d not in p["days"]))
        p["like"].append(p["days"][0])
        self.assertEqual(self.ask("check", m)["broken"], [])
        self.assertEqual(sum(map(len, self.moved(m, self.ask(
            "make", dict(m, update=True))))), 0)

    def test_another_one(self):
        m = self.ten()
        out = self.ask("make", dict(m, seed=5))
        self.assert_obeys(m, out)
        self.assertGreater(sum(map(len, self.moved(m, out))), 20)
        self.assertEqual(self.ask("make", dict(m, seed=5))["days"], out["days"])

    def test_an_update_that_is_hard_to_reach(self):
        # there is a rota with 8 cells changed, and it said there was none
        shifts = [[1, 4, 12, 16, 22, 29], [1, 8, 13, 17, 31], [3, 6, 15, 22, 30],
                  [8, 12, 16, 26, 30], [2, 5, 9, 15, 29], [2, 9, 13, 17, 31]]
        off = [[], [16, 17], [], [2], [11, 14], [8, 29]]
        m = month([person("P%d" % i, len(d), off=o, days=d)
                   for i, (d, o) in enumerate(zip(shifts, off))],
                  month=8, holidays=[13, 16, 17], next_holiday=True,
                  weekday=(0, 2), special=(2, 2), need={"23": 0, "6": 1},
                  relax=False)
        out = self.ask("make", dict(m, update=True))
        self.assert_obeys(m, out)
        self.assertLessEqual(sum(map(len, self.moved(m, out))), 12)

    def test_more_rest_asked_for_after_making_it(self):
        m = month([person("P%d" % i, 5) for i in range(6)], gap=1)
        out = self.ask("make", m)
        m = dict(m, made=True, gap=3, people=[
            dict(p, days=d) for p, d in zip(m["people"], out["days"])])
        self.assertTrue(self.ask("check", m)["close"])
        # updated because of that, everybody gets it
        out = self.ask("make", dict(m, asked=1, update=True))
        self.assertEqual((out["problems"], out["close"]), ([], []))

    def test_how_much_wishes_count_and_how_long_it_searches(self):
        # P1 to P3 only wish for weekends, which have to be shared out
        weekends = [d for d in range(1, 31) if calendar.weekday(2026, 11, d) >= 5]
        people = [person("P%d" % i, 7, like=weekends if i < 4 else [])
                  for i in range(1, 11)]
        granted = {}
        for wishes in ("NONE", "MAXIMUM"):
            m = month(people, weekday=(2, 3), special=(2, 3), wishes=wishes)
            out = self.ask("make", m)
            self.assert_obeys(m, out)
            granted[wishes] = sum(len(set(p["like"]) & set(d))
                                  for p, d in zip(people, out["days"]))
        self.assertGreater(granted["MAXIMUM"], granted["NONE"])
        with unittest.mock.patch.dict(R.QUALITY_LEVELS, HIGH=(1000, 5)):
            seen = []
            self.ask("make", dict(m, quality="HIGH"), lambda k, n: seen.append(n))
        self.assertEqual(seen, [5] * 5)

    def test_the_fair_share_is_the_one_in_the_report(self):
        done = {"MTW": 5, "THU": 0, "FRI": 1, "SS": 4, "PRE": 0, "HOL": 1, "OTHER": 2}
        people = [person("P%d" % i, 7) for i in range(1, 11)]
        people[0]["before"] = done
        m = self.made(people, weekday=(2, 3), special=(2, 3), holidays=[12])
        share = self.ask("check", m)["share"]
        self.assertEqual(share["total"], [13 + 7] + [7] * 9)
        self.assertEqual(sum(n for k in share["kinds"].values() for n, _ in k), 81)
        for kind in share["kinds"].values():
            self.assertAlmostEqual(sum(n for n, _ in kind), sum(f for _, f in kind))
        sheet, last, start, total = bridge._read(m)
        hist = collections.defaultdict(lambda: dict.fromkeys(R.BLOCKS, 0), start)
        text = R.report(R.Problem(sheet, last, hist, total), sheet,
                        [set(p["days"]) for p in m["people"]], hist, total)
        for i, p in enumerate(people):
            line = re.search(r"^%s .*" % p["name"], text, re.M).group()
            self.assertEqual(
                re.findall(r"(\d+)\(([ +-]+\d+\.\d)\)", line),
                [("%d" % n, "%+4.1f" % (n - f)) for n, f in
                 (k[i] for k in share["kinds"].values())
                 if n or f > 0.4])                 # the report prints a dot


OCTOBER = dict(year=2026, month=10)        # 31 days, starts on a Thursday


class EarlierMonths(Bridge):
    def weekends(self, days):
        return sum(calendar.weekday(2026, 11, d) >= 5 for d in days)

    def test_who_did_the_weekends_last_month_does_fewer_now(self):
        people = [person(n, 10) for n in ("Ana", "Ben", "Caz")]
        out = self.ask("make", month(people, gap=2))
        self.assertEqual({self.weekends(x) for x in out["days"]}, {3})
        # October: Ana did six weekend days, the others none
        before = month([person("Ana", 6, days=[3, 10, 17, 24, 31, 4]),
                        person("Ben", 6, days=[1, 5, 8, 12, 15, 19]),
                        person("Caz", 6, days=[2, 6, 9, 13, 16, 20])], **OCTOBER)
        m = month(people, gap=2, earlier=[before])
        out = self.ask("make", m)
        self.assert_obeys(m, out)
        ana, ben, caz = [self.weekends(x) for x in out["days"]]
        self.assertLess(ana, 3)
        self.assertGreater(min(ben, caz), ana)
        # and 31 October rules out 1 November
        self.assertNotIn(1, out["days"][0])

    def test_totals_typed_in_count_like_a_month_would(self):
        done = {"MTW": 2, "THU": None, "FRI": 1, "SS": 4, "PRE": 0, "HOL": 1,
                "OTHER": 3}
        people = [person("Ana", 15, before=done), person("Ben", 15)]
        m = month(people, gap=1)
        _, _, hist, total = bridge._read(m)
        self.assertEqual((hist["Ana"]["SS"], hist["Ana"]["THU"]), (4, 0))
        self.assertEqual(total["Ana"], 11)
        # still there when that month is no longer the one on screen, and the
        # shifts done in it add to them
        people[0]["days"] = [1, 2]
        later = month([person("Ana", 15), person("Ben", 16)], month=12,
                      earlier=[m])
        _, last, hist, total = bridge._read(later)
        self.assertEqual((last.name, total["Ana"]), ("November 2026", 13))
        self.assertEqual((hist["Ana"]["SS"], hist["Ana"]["MTW"]), (5, 3))

    def test_a_month_without_a_rota_counts_for_nothing(self):
        empty = month([person("", None), person("Ana", 5, must=[31])], **OCTOBER)
        _, last, _, total = bridge._read(
            month([person("Ana", 30)], earlier=[empty]))
        self.assertEqual((last, dict(total)), (None, {}))

    def test_a_name_that_changed_is_pointed_out(self):
        before = month([person("Ana", 1, days=[5]), person("Ben", 1, days=[9])],
                       **OCTOBER)
        out = self.ask("check", month([person("Ana", 15), person("Bén", 15)],
                                      gap=2, earlier=[before]))
        self.assertEqual(out["problems"], [])
        self.assertIn("There are no earlier shifts for Bén", out["notes"][0])
        self.assertNotRegex(" ".join(out["notes"]), "sheet|doctor|cell|I ")

    def test_mistakes_in_an_earlier_month_say_which(self):
        before = month([person("Ana", 1, days=[5]), person("ana", 1, days=[9])],
                       **OCTOBER)
        out = self.ask("check", month([person("Ana", 30)], gap=1,
                                      earlier=[before]))
        self.assertIn("October 2026: Two people are called ana",
                      out["problems"][0])


class Files(Bridge):
    def save(self, *months, spanish=False):
        out = self.ask("save_file", {"months": months, "spanish": spanish})
        self.assertNotIn("problems", out)
        return base64.b64decode(out["file"])

    def open(self, data, name="Rota.xlsx"):
        if not isinstance(data, bytes):                    # a workbook
            f = io.BytesIO()
            data.save(f)
            data = f.getvalue()
        return self.ask(
            "open_file", {"name": name, "data": base64.b64encode(data).decode()},
            datetime.date(2026, 12, 15))

    def two_months(self):
        done = {"MTW": 2, "THU": 0, "FRI": 1, "SS": 4, "PRE": 0, "HOL": 1,
                "OTHER": 3}
        october = month([person("José Núñez", 2, off=[1], like=[3, 4],
                                must=[9], days=[4, 9], before=done),
                         person("=1+1", 1, days=[31])],
                        weekday=(0, 1), special=(0, 2), eves=False, **OCTOBER)
        november = month([person("José Núñez", 3, off=[5, 6], must=[20]),
                          person("=1+1", None)], holidays=[2, 30], gap=2,
                         need={"2": 2, "29": 0},
                         relax=False, next_holiday=True, wishes="HIGH",
                         quality="FAST")
        for m in (october, november):
            del m["earlier"]                               # only for check and make
        return october, november

    def test_what_is_saved_comes_back_the_same(self):
        months = list(self.two_months())
        for spanish in (False, True):
            out = self.open(self.save(*months, spanish=spanish))
            self.assertEqual((out["problems"], out["notes"]), ([], []))
            self.assertEqual(out["months"], months)
        # pasted names may bring characters that no workbook takes
        odd = month([person("Ana\x07\x0bGil", 1)])
        self.assertEqual(self.first(openpyxl.load_workbook(io.BytesIO(
            self.save(odd))))["name"], "Ana Gil")
        # Excel must not work a name out as a formula
        wb = openpyxl.load_workbook(io.BytesIO(self.save(*months)))
        self.assertEqual(wb["October 2026"]["B4"].data_type, "s")

    def test_rules_missing_from_a_saved_file_or_made_up(self):
        wb = openpyxl.load_workbook(io.BytesIO(self.save(*self.two_months())))
        rules = wb["Rules"]
        rules["K2"], rules["L2"] = None, None      # saved before there were any
        rules["K3"], rules["L3"] = "LOTS", 7
        for m in self.open(wb)["months"]:
            self.assertEqual((m["wishes"], m["quality"]), ("NORMAL", "NORMAL"))

    def test_a_rota_that_no_longer_fits_comes_back_the_same(self):
        m = month([person("Ana", 3, off=[9], days=[9, 12, 20]),
                   person("Ben", 5, days=[1])])
        del m["earlier"]
        self.assertEqual(self.open(self.save(m))["months"], [m])

    def test_the_auditor_and_the_bat_take_a_saved_file(self):
        # with a 'Should' row, which both read too, between the people and
        # the totals
        m = month([person("P%02d" % i, 7, off=[i, i + 10]) for i in range(1, 11)],
                  weekday=(2, 3), special=(2, 3), holidays=[12],
                  need={"5": 4, "7": 0})
        for p, days in zip(m["people"], self.ask("make", m)["days"]):
            p["days"] = days
        m["made"] = True
        for sheet in ("November 2026", "Noviembre 2026"):
            wb = openpyxl.load_workbook(io.BytesIO(
                self.save(m, spanish=sheet.startswith("Novi"))))
            with common.saved(wb) as path:
                code, text = common.audit(path, sheet)
                self.assertEqual(code, 0, text)
                with common.quiet() as screen:
                    code = R.main(["--excel", path, "--sheet", sheet,
                                   "--options", "none.txt", "--from-scratch",
                                   "--free-weekends", "--dry-run", "--iter",
                                   "40000"])
                self.assertEqual(code, 0, screen.getvalue())

    def test_names_that_would_be_lost_on_opening_are_not_saved(self):
        out = self.ask("save_file", {"spanish": False, "months": [
            month([person("Ana", 1), person("ANA", 2)]),
            month([person("", 1)], month=12)]})
        self.assertIn("November 2026: Two people are called ANA", out["problems"][0])
        self.assertIn("December 2026: Person 1 has no name", out["problems"][1])
        self.assertIn("nobody", self.ask("save_file", {
            "spanish": False, "months": [month([])]})["problems"][0])

    def test_a_departments_workbook_with_its_old_months(self):
        with open(common.TOUCHUP_BOOK, "rb") as f:
            out = self.open(f.read(), "Provisional.xlsx")
        self.assertEqual([(m["year"], m["month"], m["made"], len(m["people"]))
                          for m in out["months"]],
                         [(2026, 6, True, 31), (2026, 7, True, 27),
                          (2026, 8, True, 27)])
        self.assertIn("'Agosto' was read as August 2026", " ".join(out["notes"]))
        june, _, august = out["months"]
        # June's shifts are in its "Preferencias" column, after the days; the
        # 6 people with none there get what they did (16)
        self.assertEqual(sum(p["shifts"] for p in june["people"]), 78 + 16)
        self.assertEqual(sum(len(p["must"]) for p in august["people"]), 7)
        # the two shifts in red: the person cannot do that day any more
        self.assertEqual(len(self.ask("check", dict(august, earlier=[]))["broken"]), 2)
        self.assertEqual(sum(len(set(p["days"]) & set(p["off"]))
                             for p in august["people"]), 2)

    def test_a_departments_should_row(self):
        wb = common.book("Hoja1")
        ws = wb["Hoja1"]
        r = common.row(12)
        ws.cell(r, common.COL_DAY_1 - 1, "Debería")
        ws.cell(r, common.col(3), 4)
        ws.cell(r, common.col(4), "0")
        out = self.open(wb, "Junio.xlsx")
        self.assertEqual(out["months"][0]["need"], {"3": 4, "4": 0})
        ws.cell(r, common.col(5), "3 o 4")
        out = self.open(wb, "Junio.xlsx")
        self.assertEqual(out["months"][0]["need"], {})
        self.assertIn("The people needed each day in June 2026 were left out: "
                      "In sheet 'Hoja1', cell", " ".join(out["notes"]))

    def test_a_sheet_on_its_own_called_hoja1(self):
        wb = common.book("Hoja1", ones=[(0, 5), (1, 9)], agreed=[(2, 3)],
                         vetoes=[(3, 8)], blocked=[(0, 1)], greens=[(0, 2)])
        common.tables(wb, "Hoja1", so_far={0: [3, 1, 0, 2, 0, 0, 8]},
                      this_month=False)
        out = self.open(wb, "Guardias junio.xlsx")
        (m,) = out["months"]
        self.assertEqual((m["year"], m["month"], m["made"]), (2026, 6, False))
        a, b, c, d = m["people"][:4]
        self.assertEqual((a["off"], a["like"], a["must"]), ([1], [2], [5]))
        self.assertEqual((b["must"], c["must"], d["must"], d["off"]),
                         ([9], [3], [], [8]))
        self.assertEqual((a["before"]["SS"], a["before"]["OTHER"], b["before"]),
                         (2, 2, None))
        notes = " ".join(out["notes"])
        self.assertIn("'Hoja1' was read as June 2026", notes)
        self.assertIn("3 shifts already written", notes)

    def first(self, wb):
        """The first person of a workbook with a single month."""
        (m,) = self.open(wb)["months"]
        return m["people"][0]

    def test_the_palest_colours_are_colours(self):
        # "Lighter 80%" blue was taken for white: a day off nobody saw
        wb = common.book()
        for d, colour in enumerate(("DAE3F3", "DEEBF7", "E4DFEC", "E2EFDA",
                                    "EBF1DE", "FFFFFF", "F2F2F2", "D0CECE"), 1):
            wb.active.cell(common.row(0), common.col(d)).fill = PatternFill(
                "solid", fgColor="FF" + colour)
        p = self.first(wb)
        self.assertEqual((p["off"], p["like"]), ([1, 2, 3], [4, 5]))

    def test_the_colours_of_an_older_excel(self):
        # its own theme is in the file: its orange was read as today's green,
        # and holidays in its red as days like any other.  openpyxl saves with
        # the theme of Excel 2007.
        wb = common.book()
        ws = wb.active
        ws.cell(common.row(0), common.col(3)).fill = PatternFill(
            "solid", fgColor=Color(theme=9))
        ws.cell(common.LETTER_ROW, common.col(8)).fill = PatternFill(
            "solid", fgColor=Color(theme=5))
        (m,) = self.open(wb)["months"]
        self.assertEqual(m["holidays"], [8])
        self.assertEqual((m["people"][0]["off"], m["people"][0]["like"]), ([3], []))

    def test_a_merged_absence_is_every_day_of_it(self):
        wb = common.book(blocked=[(0, 5)])
        r = common.row(0)
        wb.active.merge_cells(start_row=r, end_row=r, start_column=common.col(5),
                              end_column=common.col(12))
        self.assertEqual(self.first(wb)["off"], list(range(5, 13)))

    def test_numbers_typed_as_text(self):
        wb = common.book()
        wb.active.cell(common.row(0), common.col(4)).value = "1"
        wb.active.cell(common.row(0), 1).value = "6"
        p = self.first(wb)
        self.assertEqual((p["must"], p["shifts"]), ([4], 6))
        wb.active.cell(common.row(0), 1).value = 6.5       # left for the person to say
        self.assertIsNone(self.first(wb)["shifts"])

    def test_totals_after_the_days_are_not_the_shifts_due(self):
        for title in ("TURNOS ESTE MES", "Shifts so far", "TOTAL TURNOS"):
            wb = common.book()
            wb.active.cell(common.DAY_ROW, common.col(32)).value = title
            wb.active.cell(common.row(0), common.col(32)).value = 2
            self.assertEqual(self.first(wb)["shifts"], 6, title)

    def test_tabs_numbered_by_month(self):
        for name in ("06 Junio 2026", "06 Junio 26", "Junio 26", "6. June 2026"):
            wb = common.book()
            wb.active.title = name
            (m,) = self.open(wb)["months"]
            self.assertEqual((m["year"], m["month"]), (2026, 6), name)

    def test_there_is_no_31_june(self):
        # the page stopped with an unexpected error
        wb = common.book(n_days=31, quota=1, ones=[(i, 31 - i) for i in range(12)],
                         blocked=[(5, 31)])
        out = self.open(wb)
        (m,) = out["months"]
        self.assertEqual((m["made"], m["people"][0]["days"], m["people"][5]["off"]),
                         (True, [], []))
        self.assertIn("June 2026 has 30 days: the shifts in the columns after "
                      "them (31) were left out.", out["notes"])
        self.assertIn("Doctor 01 does 0 shifts and is due 1",
                      self.ask("check", dict(m, earlier=[]))["broken"])

    def test_a_chart_in_its_own_tab(self):
        wb = common.book()
        wb.create_chartsheet("Chart", 0).add_chart(BarChart())
        self.assertEqual(self.first(wb)["name"], "Doctor 01")

    def test_the_row_of_days_as_dates_or_as_text(self):
        for title in (str, "{:02d}".format, lambda d: datetime.datetime(2026, 6, d)):
            wb = common.book()
            for d in range(1, 31):
                wb.active.cell(common.DAY_ROW, common.col(d)).value = title(d)
            (m,) = self.open(wb)["months"]
            self.assertEqual((m["month"], len(m["people"])), (6, 12))

    def test_formulas_are_read_by_their_results(self):
        wb = common.book()
        ws = wb.active
        ws.cell(common.row(0), 2).value = "='May'!B4"
        ws.cell(common.row(0), 1).value = "=2+3"
        ws.cell(common.row(11), 2).value = "='May'!B99"    # empty there: gives 0
        for d in range(2, 31):
            ws.cell(common.DAY_ROW, common.col(d)).value = "=C3+%d" % (d - 1)
        out = self.open(wb)                                # nobody worked them out
        self.assertIn("no month", out["problems"][0])
        self.assertIn("have no saved results", out["problems"][1])
        totals = common.book()                             # those are not needed
        totals.active.cell(common.row(12), common.col(1)).value = "=SUM(C4:C15)"
        self.assertEqual(self.open(totals)["notes"], [])
        # openpyxl cannot save results, so they go in by hand, as Excel does
        f = io.BytesIO()
        wb.save(f)
        done = io.BytesIO()
        with zipfile.ZipFile(f) as old, zipfile.ZipFile(done, "w") as new:
            for name in old.namelist():
                data = old.read(name)
                if name == "xl/worksheets/sheet1.xml":
                    def result(k):
                        x = k.group(2).decode()
                        kind, x = {"'May'!B4": (b' t="str"', "Ana"), "2+3": (b"", 5),
                                   "'May'!B99": (b"", 0)}.get(
                            x) or (b"", 1 + int(x.split("+")[1]))
                        return (k.group(1) + kind + b"><f>" + k.group(2)
                                + b"</f><v>%s</v></c>" % str(x).encode())
                    data, n = re.subn(rb"(<c [^>]*?)><f>([^<]*)</f><v ?/?>(?:</v>)?</c>",
                                      result, data)
                    self.assertEqual(n, 32)
                new.writestr(name, data)
        out = self.open(done.getvalue())
        self.assertEqual((out["problems"], out["notes"]), ([], []))
        people = out["months"][0]["people"]
        self.assertEqual((people[0]["name"], people[0]["shifts"], len(people)),
                         ("Ana", 5, 11))

    def test_nothing_is_left_out_in_silence(self):
        wb = common.book("Mayo 26", n_days=31, names=["Ana", "Ana"])
        common.book("Junio 26", wb=wb)
        common.book("Junio 2026", wb=wb)
        wb.create_sheet("Notes")                           # not a month: nothing to say
        out = self.open(wb)
        self.assertEqual([m["month"] for m in out["months"]], [6])
        self.assertEqual(len(out["notes"]), 2)
        self.assertIn("'Mayo 26' was left out", out["notes"][0])
        self.assertIn("already a sheet for June 2026", out["notes"][1])

    def test_a_rota_from_a_file_is_judged_and_not_believed(self):
        october = month([person("Ana", 1, days=[31])], **OCTOBER)
        m = month([person("Ana", 4, off=[9], must=[20], days=[1, 9, 10]),
                   person("Ben", 1, days=[4])], gap=2, relax=False,
                  weekday=(0, 1), special=(0, 1), earlier=[october])
        self.assertEqual(self.ask("check", m)["broken"], [
            "Ana has a shift on day 1, which is ruled out for them",
            "Ana has a shift on day 9, which is ruled out for them",
            "Ana does 3 shifts and is due 4",
            "Ana has no shift on day 20, a 'Must work' day",
            "Ana: shifts on days 9 and 10 are too close together",
            "Ana: day 1 is too close to their last shift of the month before"])
        m["people"][1]["days"] = [1, 10]
        self.assertIn("The rules ask for another number of people on these "
                      "days: 1, 10", self.ask("check", m)["broken"])

    def test_files_that_are_not_a_rota(self):
        self.assertIn("couldn't be opened",
                      self.open(b"not a workbook", "x.xlsx")["problems"][0])
        self.assertIn("no month", self.open(openpyxl.Workbook())["problems"][0])


class InSpanish(Bridge):
    def test_the_words_and_the_numbers(self):
        out = self.ask("check", month([person("Ana", 5, off=range(3, 31)),
                                       person("Ben", 1, must=[4, 5])]))
        said = [out["es"][t] for t in out["problems"]]
        self.assertIn("Ana necesita 5 turnos, pero el máximo posible es 1 (días "
                      "disponibles: 1, 2)", said)
        self.assertIn("Ben tiene turnos fijos los días 4 y 5, y tiene que haber "
                      "al menos 2 días libres entre turnos.", said)
        self.assertIn("Ben tiene 2 turnos fijos, pero solo le tocan 1 turno.",
                      said)
        twice = [month([person("Ana", 1, days=[1]), person("Ana", 1, days=[5])],
                       **OCTOBER)]
        out = self.ask("check", month([person("Ana", 30)], earlier=twice))
        self.assertIn("Octubre de 2026: Hay dos personas que se llaman Ana. "
                      "Añade una inicial para distinguirlas.",
                      out["es"].values())

    def test_every_message_of_rota_py_has_its_translation(self):
        """One changed or added there would come out in English."""
        with open(os.path.join(common.ROOT, "rota.py"), encoding="utf-8") as f:
            tree = ast.parse(f.read())
        # where the messages the page can show are written
        wanted = {"check", "verify", "tight_pairs", "starting_totals",
                  "_count_in", "_read_doctors", "_check_letters",
                  "should_row_values"}
        there = set()
        for f in ast.walk(tree):
            if isinstance(f, ast.FunctionDef):
                there |= {(f.name in wanted, " ".join(line.split()).lstrip("- "))
                          for x in ast.walk(f) if isinstance(x, ast.BinOp)
                          and isinstance(x.op, ast.Mod)
                          and isinstance(x.left, ast.Constant)
                          for line in str(x.left.value).split("\n")}
        mine = set(bridge.IN_SPANISH)
        self.assertEqual(mine - {text for _, text in there}, set())
        # notes for the .bat's screen, which the page does not show
        screen = ("history before", "there is no THIS MONTH", "the SO FAR table "
                  "has no", "for %d %s the TOTAL")
        self.assertEqual({text for shown, text in there
                          if shown and text != "%s"
                          and not text.startswith(screen)} - mine, set())

    def test_the_fixed_text_of_the_page(self):
        with open(os.path.join(common.ROOT, "web", "index.html"),
                  encoding="utf-8") as f:
            page = f.read()
        spanish = json.loads(re.search(r"const ES = (\{.*?\n\});", page,
                                       re.S).group(1))
        texts = set()

        class Reader(html.parser.HTMLParser):
            tag = None

            def handle_starttag(self, tag, attrs):
                self.tag = tag
                texts.update(v for k, v in attrs
                             if k in ("aria-label", "title", "placeholder"))

            def handle_data(self, text):
                if self.tag not in ("style", "script"):
                    texts.add(" ".join(text.split()))

        Reader().feed(page)
        names = {"Pyodide", "openpyxl", "Español"}
        self.assertEqual({t for t in texts if re.search("[a-z]{2}", t)} - names,
                         set(spanish))


if __name__ == "__main__":
    unittest.main(verbosity=2)
