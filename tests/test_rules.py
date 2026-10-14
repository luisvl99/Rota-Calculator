#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CAPABILITY 4 -- The five hard constraints.

They are the program's promise: if any of them fails, nothing is written.  What
is checked here is (a) that a generated month satisfies all five, (b) that
`verify()` does NOT let a bad rota through, and (c) that `verify.py` -- the
independent auditor -- says the same thing reading the file from scratch.

(b) and (c) matter as much as (a): a checker that always says yes checks
nothing, so violations are introduced on purpose and it has to catch them.
"""
import unittest

import common
from common import R, book, row, col


class AWholeMonthSatisfiesAllFiveRules(unittest.TestCase):

    def setUp(self):
        self.wb = book(holidays=[6, 20],
                       greens=[(0, 3), (1, 4), (2, 11)],
                       blocked=[(2, 10), (3, 14), (4, 22)],
                       ones=[(5, 2)])
        self.h, self.pr = common.problem(self.wb)
        self.days = common.solve(self.pr)

    def test_1_nobody_works_on_a_coloured_cell(self):
        for i in range(self.pr.M):
            self.assertLessEqual(self.days[i], self.pr.avail[i])
        self.assertNotIn(10, self.days[2])

    def test_2_between_two_and_three_doctors_each_day(self):
        for d in range(1, self.pr.N + 1):
            n = sum(1 for i in range(self.pr.M) if d in self.days[i])
            self.assertTrue(R.MIN_PER_DAY <= n <= R.MAX_PER_DAY, (d, n))

    def test_3_everybody_does_the_shifts_they_are_due(self):
        for i in range(self.pr.M):
            self.assertEqual(len(self.days[i]), self.pr.req[i])

    def test_4_the_hand_written_ones_are_still_where_they_were(self):
        self.assertIn(2, self.days[5])

    def test_5_nobody_repeats_within_three_days(self):
        for i in range(self.pr.M):
            ds = sorted(self.days[i])
            self.assertTrue(all(b - a >= 3 for a, b in zip(ds, ds[1:])), ds)

    def test_verify_gives_it_the_all_clear(self):
        self.assertEqual(R.verify(self.pr, self.days), [])


class VerifyDoesNotLetABadRotaThrough(unittest.TestCase):
    """The rota is broken by hand and it has to be detected."""

    def setUp(self):
        self.wb = book(blocked=[(2, 10)], ones=[(5, 2)])
        self.h, self.pr = common.problem(self.wb)
        self.days = common.solve(self.pr)

    def _broken(self, change):
        days = [set(s) for s in self.days]
        change(days)
        return R.verify(self.pr, days)

    def test_catches_a_shift_on_a_coloured_cell(self):
        bad = self._broken(lambda d: d[2].add(10))
        self.assertTrue(any("[colour]" in f for f in bad), bad)

    def test_catches_a_day_with_too_many_doctors(self):
        day = sorted(self.days[0])[0]
        bad = self._broken(lambda d: [s.add(day) for s in d])
        self.assertTrue(any("[coverage]" in f for f in bad), bad)

    def test_catches_a_quota_that_does_not_add_up(self):
        bad = self._broken(lambda d: d[0].discard(sorted(self.days[0])[0]))
        self.assertTrue(any("[quota]" in f for f in bad), bad)

    def test_catches_the_loss_of_a_hand_written_one(self):
        bad = self._broken(lambda d: d[5].discard(2))
        self.assertTrue(any("[fixed]" in f for f in bad), bad)

    def test_catches_two_shifts_too_close_together(self):
        first = sorted(self.days[0])[0]
        bad = self._broken(lambda d: d[0].add(first + 1))
        self.assertTrue(any("[gap]" in f for f in bad), bad)


class TheIndependentAuditor(unittest.TestCase):
    """verify.py re-reading the written workbook, with its own code."""

    def _write(self, **kw):
        wb = book(**kw)
        h, pr = common.problem(wb)
        days = common.solve(pr)
        R.write_rota(h, pr, days, {}, {}, write_summary=False)
        return wb, h, pr, days

    def test_gives_a_generated_month_the_all_clear(self):
        wb, _, _, _ = self._write(holidays=[6], greens=[(0, 3)],
                                  blocked=[(2, 10)])
        with common.saved(wb) as path:
            code, text = common.audit(path)
        self.assertEqual(code, 0, text)
        self.assertIn("ALL CORRECT", text)

    def test_catches_a_shift_put_by_hand_on_a_coloured_cell(self):
        wb, _, _, _ = self._write(blocked=[(2, 10)])
        wb["Junio 26"].cell(row=row(2), column=col(10)).value = 1
        with common.saved(wb) as path:
            code, text = common.audit(path)
        self.assertEqual(code, 1)
        self.assertIn("COLOUR:", text)

    def test_catches_an_uncovered_day(self):
        wb, _, _, days = self._write()
        for i in range(12):                       # empty day 15 completely
            wb["Junio 26"].cell(row=row(i), column=col(15)).value = None
        with common.saved(wb) as path:
            code, text = common.audit(path)
        self.assertEqual(code, 1)
        self.assertIn("COVERAGE: day 15", text)

    def test_catches_a_quota_that_does_not_add_up(self):
        wb, _, _, days = self._write()
        first = sorted(days[0])[0]
        wb["Junio 26"].cell(row=row(0), column=col(first)).value = None
        with common.saved(wb) as path:
            code, text = common.audit(path)
        self.assertEqual(code, 1)
        self.assertIn("QUOTA:", text)

    def test_catches_two_shifts_back_to_back(self):
        wb, _, _, days = self._write()
        # Doctor 01 gets an extra shift right next to their first one
        first = sorted(days[0])[0]
        wb["Junio 26"].cell(row=row(0), column=col(first + 1)).value = 1
        with common.saved(wb) as path:
            code, text = common.audit(path)
        self.assertEqual(code, 1)
        self.assertIn("GAP:", text)

    def test_catches_duplicate_names(self):
        names = ["Ann", "Ann"] + ["Doctor %02d" % i for i in range(3, 13)]
        wb = book()
        for i, n in enumerate(names):
            wb["Junio 26"].cell(row=row(i), column=common.COL_DAY_1 - 1).value = n
        with common.saved(wb) as path:
            code, text = common.audit(path)
        self.assertEqual(code, 1)
        self.assertIn("DUPLICATE NAME", text)

    def test_a_sheet_that_is_not_a_month_is_refused_with_code_2(self):
        wb = book()
        wb.create_sheet("Cover")["A1"] = "x"
        with common.saved(wb) as path:
            code, text = common.audit(path, sheet="Cover")
        self.assertEqual(code, 2)
        self.assertIn("does not look like a month", text)


class TheLinkWithThePreviousMonth(unittest.TestCase):
    """Rule 5 does not stop on day 1: it counts the end of last month."""

    def _two_months(self, previous_days, **kw):
        wb = book(sheet="Mayo 26", n_days=31)
        for i, dd in previous_days.items():
            for d in dd:
                wb["Mayo 26"].cell(row=row(i), column=col(d)).value = 1
        book(sheet="Junio 26", wb=wb, **kw)
        return wb

    def test_the_31st_of_last_month_blocks_the_1st_and_the_2nd(self):
        wb = self._two_months({0: [31]})
        h, pr = common.problem(wb, sheet="Junio 26", earlier=["Mayo 26"])
        self.assertEqual(pr.carry[0], {1, 2})
        self.assertNotIn(1, pr.avail[0])
        self.assertNotIn(2, pr.avail[0])
        self.assertIn(3, pr.avail[0])

    def test_the_generated_rota_respects_it(self):
        wb = self._two_months(dict((i, [30, 31]) for i in range(4)))
        h, pr = common.problem(wb, sheet="Junio 26", earlier=["Mayo 26"])
        days = common.solve(pr)
        for i in range(4):
            self.assertFalse({1, 2} & days[i], sorted(days[i]))

    def test_a_hand_written_one_that_clashes_is_kept_but_announced(self):
        # deliberate exception to rule 5: if a person wrote it, it stays, but it
        # has to be listed as a tight shift
        wb = self._two_months({0: [31]}, ones=[(0, 1)])
        h, pr = common.problem(wb, sheet="Junio 26", earlier=["Mayo 26"])
        self.assertEqual(pr.carry_forgiven[0], {1})
        self.assertEqual(pr.carry[0], {2})
        days = common.solve(pr)
        self.assertIn(1, days[0])
        self.assertEqual(R.verify(pr, days), [])             # not a failure
        tight = R.tight_pairs(pr, days)                      # but it is said
        self.assertTrue(any("by hand" in t for t in tight), tight)

    def test_last_month_s_history_counts_towards_the_share(self):
        wb = self._two_months({0: [7, 14, 21, 28]})
        hist, histT, prev, _ = R.build_history(wb, ["Mayo 26"])
        self.assertEqual(histT["Doctor 01"], 4)
        self.assertEqual(hist["Doctor 01"]["THU"], 4)        # all four Thursdays


if __name__ == "__main__":
    unittest.main()
