#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CAPABILITY 3 -- The search (simulated annealing).

The annealer maintains seven counters on the fly (A, B, tot, pen, greens, tight
and changes) instead of recomputing the objective function on every move.  That
is where a bug does NOT show: the rota comes out valid and looking fine, but the
search has been optimising the wrong number.

That is why the central test in this file compares the incremental counters
against a from-scratch recomputation every few moves.
"""
import random
import unittest

import common
from common import R, book


class IncrementalBookkeeping(unittest.TestCase):

    def _check(self, pr, steps=4000, seed=3):
        rng = random.Random(seed)
        st = R.State(pr)
        R.initial_solution(pr, st, rng)
        checkpoints = 0
        for step in range(steps):
            i = rng.randrange(pr.M)
            loose = [d for d in st.days[i] if d not in pr.fixed[i]]
            if loose and rng.random() < 0.5:
                st.remove(i, loose[rng.randrange(len(loose))])
            else:
                cand = [d for d in pr.avail_l[i] if d not in st.days[i]]
                if not cand:
                    continue
                st.add(i, cand[rng.randrange(len(cand))])
            if step % 250:
                continue
            checkpoints += 1
            on_the_fly = self._snapshot(st)
            st.load_days(st.snapshot())          # recompute from scratch
            self.assertEqual(self._snapshot(st), on_the_fly, "step %d" % step)
        self.assertGreaterEqual(checkpoints, 5)

    @staticmethod
    def _snapshot(st):
        rounded = lambda xs: tuple(round(x, 6) for x in xs)   # noqa: E731
        return (rounded(st.A), rounded(st.B), rounded(st.tot),
                st.pen, st.greens, st.tight, st.changes,
                round(st.cost(), 6))

    def test_a_normal_month(self):
        _, pr = common.problem(book(holidays=[6], greens=[(0, 3), (1, 4)]))
        self._check(pr)

    def test_with_written_ones_and_greens(self):
        wb = book(holidays=[6, 20],
                  ones=[(0, 3), (5, 11)],
                  greens=[(i, 1 + i) for i in range(8)],
                  blocked=[(2, 10), (3, 14), (4, 22)])
        _, pr = common.problem(wb)
        self._check(pr)

    def test_in_touchup_mode_it_counts_the_changes_right(self):
        # `changes` only exists when touching up, and it is the easiest counter
        # to knock out of step: it starts worth "all of the previous rota".
        wb = book(ones=[(i, 1 + 3 * (i % 8)) for i in range(12)],
                  vetoes=[(0, 25)])
        _, pr = common.problem(wb)
        self.assertTrue(pr.touchup)
        self._check(pr, steps=2000)

    def test_with_the_gap_relaxed_it_counts_the_tight_pairs(self):
        # `tight` is only maintained when the gap is below normal; it is the
        # other counter nobody exercises in everyday use.
        _, pr = common.problem(book(), gap=1)
        self.assertTrue(pr.relaxed)
        self._check(pr, steps=2000)


class TheSearchSquaresUpTheMonth(unittest.TestCase):

    def test_it_reaches_a_valid_coverage(self):
        _, pr = common.problem(book(holidays=[6]))
        days = common.solve(pr)
        for d in range(1, pr.N + 1):
            n = sum(1 for i in range(pr.M) if d in days[i])
            self.assertTrue(pr.dmin[d] <= n <= pr.dmax[d], (d, n))

    def test_weekends_and_holidays_come_out_with_three(self):
        # COVERAGE_BY_BLOCK pins SS, PRE and HOL at 3 doctors
        h, pr = common.problem(book(holidays=[20]))
        days = common.solve(pr)
        for d in range(1, pr.N + 1):
            if h.block(d) in ("SS", "PRE", "HOL"):
                self.assertEqual(sum(1 for i in range(pr.M) if d in days[i]), 3,
                                 "day %d (%s)" % (d, h.block(d)))

    def test_the_same_seed_gives_the_same_rota(self):
        # this is what makes VARIANT reproducible
        _, pr1 = common.problem(book())
        _, pr2 = common.problem(book())
        self.assertEqual(common.solve(pr1, seed=5, iterations=20000),
                         common.solve(pr2, seed=5, iterations=20000))

    def test_different_seeds_give_different_rotas(self):
        _, pr1 = common.problem(book())
        _, pr2 = common.problem(book())
        self.assertNotEqual(common.solve(pr1, seed=1, iterations=20000),
                            common.solve(pr2, seed=99, iterations=20000))

    def test_no_solution_returns_none_not_a_bad_rota(self):
        # 12 doctors on 1 shift: 12 shifts for a month that needs 69
        _, pr = common.problem(book(quota=1))
        days, val, nearest = R.solve(pr, 1, 1, 5000, verbose=False)
        self.assertIsNone(days)
        self.assertIsNone(val)
        self.assertIsNotNone(nearest)       # used to explain which days fail


class TheSoftObjectives(unittest.TestCase):

    def test_it_prefers_the_green_days(self):
        # the same month with and without the bonus: with it, more shifts have
        # to land on green cells
        greens = [(i, d) for i in range(12) for d in (2, 9, 16, 23)]

        def greens_met(bonus):
            with common.settings_restored():
                R.GREEN_BONUS = bonus
                _, pr = common.problem(book(greens=greens))
                days = common.solve(pr, seed=4, iterations=120000)
                return sum(len(days[i] & pr.green[i]) for i in range(pr.M))
        self.assertGreater(greens_met(1.5), greens_met(0.0))

    def test_it_shares_the_weekends_instead_of_piling_them_up(self):
        _, pr = common.problem(book())
        days = common.solve(pr, iterations=120000)
        h = R.Sheet(book(), "Junio 26")
        weekends = [sum(1 for d in days[i] if h.block(d) == "SS")
                    for i in range(pr.M)]
        # 24 weekend shifts among 12 doctors: 2 each
        self.assertEqual(sum(weekends), 24)
        self.assertLessEqual(max(weekends) - min(weekends), 2, weekends)

    def test_relaxing_the_gap_is_not_a_free_for_all(self):
        # With a gap of 2 the optimiser COULD scatter tight pairs across the
        # whole month: they are free and they help it balance the fair share.
        # Since each one costs TIGHT_PENALTY, a month that does not need them
        # has to come out with zero.
        _, pr = common.problem(book(), gap=2)
        days = common.solve(pr, iterations=120000)
        self.assertEqual(R.tight_pairs(pr, days), [])

    def test_it_only_squeezes_whoever_has_no_choice(self):
        # Doctor 01's only free days are 1..11 and they do 6 shifts: with a gap
        # of 2 their only rota is 1, 3, 5, 7, 9, 11 -- five compulsory tight
        # pairs.  Nobody else should have any.
        _, pr = common.problem(book(blocked=[(0, d) for d in range(12, 31)]),
                               gap=2)
        days = common.solve(pr, iterations=120000)
        tight = R.tight_pairs(pr, days)
        self.assertEqual(len(tight), 5, tight)
        self.assertTrue(all(t.startswith("Doctor 01") for t in tight))
        self.assertEqual(sorted(days[0]), [1, 3, 5, 7, 9, 11])


if __name__ == "__main__":
    unittest.main()
