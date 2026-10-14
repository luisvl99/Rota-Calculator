#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CAPABILITY 2 -- Fitting in ONE doctor's days.

Before squaring up the month, the program has to know how to place one person's
shifts: their free days, the `1`s already written for them, and the minimum gap.
It is a dynamic program (`_max_table`), and here it is checked against brute
force, which is slow but beyond argument.

The rest of the file covers the "this month has no solution" detections, which
are what stop the program searching in vain and then suggesting the wrong fix.
"""
import itertools
import random
import unittest

import common
from common import R, book


def brute_force_maximum(A, forced, gap):
    """How many shifts fit at most, trying EVERY combination."""
    for k in range(len(A), -1, -1):
        for comb in itertools.combinations(A, k):
            if not set(forced) <= set(comb):
                continue
            if all(b - a >= gap for a, b in zip(comb, comb[1:])):
                return k
    return 0


class OneDoctorSRota(unittest.TestCase):
    """300 random cases checked against brute force."""

    def test_max_shifts_matches_brute_force(self):
        rng = random.Random(7)
        cases = 0
        for _ in range(300):
            A = sorted(rng.sample(range(1, 16), rng.randrange(1, 13)))
            gap = rng.choice((1, 2, 3))
            forced = set(rng.sample(A, rng.randrange(0, min(3, len(A)) + 1)))
            fz = sorted(forced)
            if any(b - a < gap for a, b in zip(fz, fz[1:])):
                continue          # the forced days already clash with each other
            cases += 1
            self.assertEqual(R.max_shifts(A, forced, gap),
                             brute_force_maximum(A, forced, gap),
                             (A, forced, gap))
        self.assertGreater(cases, 200)

    def test_every_concrete_rota_is_valid(self):
        rng = random.Random(11)
        for _ in range(200):
            A = sorted(rng.sample(range(1, 16), rng.randrange(1, 13)))
            gap = rng.choice((1, 2, 3))
            forced = set(rng.sample(A, rng.randrange(0, min(3, len(A)) + 1)))
            fz = sorted(forced)
            if any(b - a < gap for a, b in zip(fz, fz[1:])):
                continue
            ceiling = R.max_shifts(A, forced, gap)
            for need in range(len(forced), ceiling + 1):
                chosen = R.random_days(A, forced, need, rng, (), gap)
                self.assertIsNotNone(chosen, (A, forced, need, gap))
                chosen = sorted(chosen)
                self.assertEqual(len(chosen), need)             # the exact quota
                self.assertLessEqual(set(chosen), set(A))       # only free days
                self.assertLessEqual(forced, set(chosen))       # the written 1s
                self.assertTrue(all(b - a >= gap for a, b
                                    in zip(chosen, chosen[1:])))

    def test_if_it_does_not_fit_it_says_so(self):
        rng = random.Random(13)
        # 10 days in a row and a gap of 3: 4 fit, not 5
        A = list(range(1, 11))
        self.assertEqual(R.max_shifts(A, set(), 3), 4)
        self.assertIsNotNone(R.random_days(A, set(), 4, rng, (), 3))
        self.assertIsNone(R.random_days(A, set(), 5, rng, (), 3))

    def test_a_hand_written_1_narrows_what_fits(self):
        rng = random.Random(17)
        A = list(range(1, 11))
        # with nothing forced, 4 fit (1, 4, 7, 10); forcing day 2, the only
        # possible rota is 2, 5, 8 and now only 3 fit
        self.assertEqual(R.max_shifts(A, set(), 3), 4)
        self.assertEqual(R.max_shifts(A, {2}, 3), 3)
        self.assertEqual(sorted(R.random_days(A, {2}, 3, rng, (), 3)), [2, 5, 8])
        self.assertIsNone(R.random_days(A, {2}, 4, rng, (), 3))


class CompulsoryDays(unittest.TestCase):
    """`forced_days` = days every possible rota of someone goes through."""

    def test_a_hand_written_1_is_compulsory_by_definition(self):
        _, pr = common.problem(book(ones=[(0, 7)]))
        self.assertIn(7, pr.forced_days(0))

    def test_so_is_the_day_without_which_their_shifts_do_not_fit(self):
        # 10 free days in a row and 4 shifts with a gap of 3: the only possible
        # rota is 1, 4, 7, 10, so all four are compulsory even though nothing is
        # written
        blocked = [(0, d) for d in range(11, 31)]
        _, pr = common.problem(book(quota=4, blocked=blocked))
        self.assertEqual(sorted(pr.forced_days(0)), [1, 4, 7, 10])

    def test_somebody_with_slack_has_no_compulsory_days(self):
        _, pr = common.problem(book())
        self.assertEqual(pr.forced_days(0), set())


class MonthsWithNoSolution(unittest.TestCase):
    """`check()` has to catch them BEFORE the search starts."""

    def _errors(self, wb, **kw):
        _, pr = common.problem(wb, **kw)
        return pr.check()

    def test_somebody_with_more_shifts_than_fit(self):
        errors = self._errors(book(quota=20))
        self.assertTrue(errors)
        self.assertTrue(any("at most" in e.text for e in errors))
        # loosening the gap could fix this: it is worth retrying
        self.assertTrue(any(e.about_gap for e in errors))

    def test_somebody_with_too_much_colour(self):
        wb = book(quota=6, blocked=[(0, d) for d in range(1, 26)])
        errors = self._errors(wb)
        self.assertTrue(any("IMPOSSIBLE" in e.text for e in errors))
        # with 5 free days and 6 shifts no gap can save it
        self.assertFalse(any(e.about_gap for e in errors))

    def test_quotas_that_do_not_add_up_to_the_coverage(self):
        errors = self._errors(book(quota=1))       # 12 shifts for 30 days
        self.assertTrue(any("at least" in e.text for e in errors))

    def test_more_hand_written_ones_on_a_day_than_the_maximum(self):
        wb = book(ones=[(i, 9) for i in range(4)])
        errors = self._errors(wb)
        self.assertTrue(any("hand-written ones" in e.text for e in errors))

    def test_two_hand_written_ones_too_close_together(self):
        errors = self._errors(book(ones=[(0, 7), (0, 8)]))
        self.assertTrue(any("3 days between" in e.text for e in errors))
        self.assertTrue(any(e.about_gap for e in errors))

    def test_a_day_that_too_many_doctors_are_forced_into(self):
        # Four doctors whose only free days are 1, 4, 7 and 10, doing 4 shifts:
        # EVERY possible rota of theirs goes through day 1, and the maximum for
        # that day is 3.  There is no solution, and none for any VARIANT or
        # QUALITY either.  This check is what says so instead of leaving the
        # program searching in vain.
        free = {1, 4, 7, 10}
        wb = book(quota=4, blocked=[(i, d) for i in range(4)
                                    for d in range(1, 31) if d not in free])
        _, pr = common.problem(wb)
        for i in range(4):
            self.assertEqual(pr.forced_days(i), free)
        self.assertTrue(any("no matter what" in e.text for e in pr.check()))

    def test_a_negative_quota_is_explained_instead_of_blowing_up(self):
        wb = book()
        wb["Junio 26"].cell(row=common.row(0),
                           column=common.COL_DAY_1 - 2).value = -1
        self.assertTrue(any("negative" in e.text for e in self._errors(wb)))


if __name__ == "__main__":
    unittest.main()
