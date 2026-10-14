#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CAPABILITY 6 -- Bugs already fixed, so they do not come back.

One test per bug.  Each carries the original symptom in its docstring: if one
of these goes red, it is not a fussy test complaining, it is that bug again.

All of them failed against the code from before the September 2026 review.
"""
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

import common
from common import R, book, row, col


class TouchupVersusRecompute(unittest.TestCase):

    def test_recomputing_from_scratch_turns_off_touchup_mode(self):
        """Before: a single `1` in red turned on touch-up mode even when KEEP
        EXISTING ONES = NO had been asked for.  The program announced "the whole
        month is recomputed" and then left the rota exactly as it was, because
        every cell moved cost CHANGE_PENALTY."""
        wb = book(ones=[(i, 1 + 3 * (i % 8)) for i in range(12)],
                  vetoes=[(0, 25)])
        _, keeping = common.problem(wb, keep_ones=True)
        self.assertTrue(keeping.touchup)          # asking for nothing: touch-up

        _, fresh = common.problem(wb, keep_ones=False)
        self.assertFalse(fresh.touchup)           # asking to recompute: no
        self.assertEqual([len(p) for p in fresh.previous], [0] * 12)

    def test_but_the_veto_still_blocks_that_day(self):
        """What must survive from the red `1` is its useful half: that person
        cannot do that day, recompute or not."""
        wb = book(vetoes=[(1, 8)])
        for keep in (True, False):
            _, pr = common.problem(wb, keep_ones=keep)
            self.assertEqual(pr.vetoes[1], {8})
            self.assertNotIn(8, pr.avail[1])
            days = common.solve(pr)
            self.assertNotIn(8, days[1])

    def test_agreed_shifts_survive_the_recompute(self):
        """A `1` in green is untouchable whatever KEEP EXISTING ONES says."""
        _, pr = common.problem(book(agreed=[(0, 4)]), keep_ones=False)
        self.assertEqual(pr.fixed[0], {4})
        self.assertIn(4, common.solve(pr)[0])


class TheGapWhenTouchingUp(unittest.TestCase):

    def test_a_fixed_gap_is_respected_when_touching_up(self):
        """Before: the branch that inherits the gap from the starting rota only
        looked at the `--gap` command-line argument, so MINIMUM GAP BETWEEN
        SHIFTS = 3 in Options.txt was announced on screen and then ignored."""
        tmp = tempfile.mkdtemp()
        try:
            excel = os.path.join(tmp, "Provisional.xlsx")
            shutil.copy2(os.path.join(common.ROOT, "Provisional.xlsx"), excel)
            options = os.path.join(tmp, "Options.txt")
            with open(options, "w", encoding="utf-8-sig") as f:
                f.write("MONTH = Agosto\n"
                        "MINIMUM GAP BETWEEN SHIFTS = 3\n"
                        "DRY RUN = YES\n")
            p = subprocess.run(
                [sys.executable, os.path.join(common.ROOT, "rota.py"),
                 "--options", options, "--excel", excel,
                 "--iter", "20000", "--restarts", "1"],
                cwd=common.ROOT, capture_output=True, text=True,
                encoding="utf-8", errors="replace")
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
        # the sample workbook's Agosto sheet has vetoes, i.e. touch-up mode, and
        # a starting rota with 2-day gaps
        self.assertIn("TOUCH-UP MODE", p.stdout)
        self.assertIn("minimum gap: 3 day(s), fixed", p.stdout)
        self.assertIn("gap of 3 days", p.stdout)
        self.assertNotIn("gap of 2 days", p.stdout)

    def test_the_report_does_not_blame_the_month_for_an_inherited_gap(self):
        """Before: any gap below 3 made the report say "This month had no
        solution with a gap of 3 days", even when it had simply been inherited
        from the rota that was already there."""
        wb = book(blocked=[(0, d) for d in range(12, 31)])
        hist, histT, _, _ = R.build_history(wb, [])
        h, pr = common.problem(wb, gap=2)
        days = common.solve(pr, iterations=120000)
        self.assertTrue(R.tight_pairs(pr, days))    # there is something to report

        pr.gap_inherited = False
        self.assertIn("had no solution", R.report(pr, h, days, hist, histT))

        pr.gap_inherited = True
        text = R.report(pr, h, days, hist, histT)
        self.assertNotIn("had no solution", text)
        self.assertIn("already had gaps", text)


class WarningsThatWereLost(unittest.TestCase):

    def test_the_history_warning_survives_rebuilding_the_problem(self):
        """Before: `Problem` looked hist and histT up by key, and they are
        defaultdicts, so the first construction created the missing entries.  The
        second one -- when touching up, or when lowering the gap -- no longer saw
        anybody as new and the warning vanished exactly when it matters most (a
        name spelled differently in an earlier sheet)."""
        wb = book(sheet="Abril 26")
        wb["Abril 26"].cell(row=row(0), column=col(4)).value = 1
        book(sheet="Mayo 26", wb=wb)
        hist, histT, prev, _ = R.build_history(wb, ["Abril 26"])
        h = R.Sheet(wb, "Mayo 26")

        warnings = []
        for _ in range(3):
            pr = R.Problem(h, prev, hist, histT)
            warnings.append([m for m in pr.warnings if "history" in m])
        self.assertTrue(warnings[0])
        self.assertEqual(warnings[0], warnings[1])
        self.assertEqual(warnings[1], warnings[2])
        # and building a Problem must not invent doctors in the history
        self.assertNotIn("Doctor 02", histT)

    def test_the_touchup_summary_is_not_printed_twice(self):
        """Before: `main()` printed the touch-up summary and the tight-shifts
        warning, and then printed the report, which already contains both."""
        tmp = tempfile.mkdtemp()
        try:
            excel = os.path.join(tmp, "Provisional.xlsx")
            shutil.copy2(os.path.join(common.ROOT, "Provisional.xlsx"), excel)
            p = subprocess.run(
                [sys.executable, os.path.join(common.ROOT, "rota.py"),
                 "--options", os.path.join(tmp, "none.txt"),
                 "--excel", excel, "--sheet", "Agosto", "--dry-run",
                 "--iter", "20000", "--restarts", "1"],
                cwd=common.ROOT, capture_output=True, text=True,
                encoding="utf-8", errors="replace")
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
        self.assertEqual(p.returncode, 0, p.stdout[-2000:])
        self.assertEqual(p.stdout.count("VETOES READ"), 1, p.stdout)
        self.assertEqual(
            p.stdout.count("CHANGES FROM THE ROTA THAT WAS THERE"), 1)


class OddCellReadings(unittest.TestCase):

    def test_a_true_in_the_quota_column_is_not_a_shift(self):
        """Before: `isinstance(True, int)` is true in Python, so a cell holding
        TRUE read as a quota of 1 shift.  verify.py already guarded against it;
        rota.py did not."""
        wb = book()
        wb["Mayo 26"].cell(row=row(0), column=common.COL_DAY_1 - 2).value = True
        h = R.Sheet(wb, "Mayo 26")
        self.assertIsNone(h.quota[h.rows[0]])

    def test_nor_is_a_true_in_the_should_row(self):
        wb = book()
        ws = wb["Mayo 26"]
        ws.cell(row=row(12), column=common.COL_DAY_1 - 1).value = "Debería"
        ws.cell(row=row(12), column=col(1)).value = True
        ws.cell(row=row(12), column=col(2)).value = 2
        self.assertEqual(R.Sheet(wb, "Mayo 26").should_row_values(), {2: 2})

    def test_a_negative_quota_is_explained(self):
        """Before: it ended up as "I cannot fit in the shifts of X", which does
        not say what the problem is."""
        wb = book()
        wb["Mayo 26"].cell(row=row(0),
                           column=common.COL_DAY_1 - 2).value = -1
        _, pr = common.problem(wb)
        self.assertTrue(any("negative" in e.text for e in pr.check()))


class TheAuditor(unittest.TestCase):

    def test_the_smallest_gap_includes_the_month_boundary(self):
        """Before: verify.py advertised the smallest gap as the quick way to see
        which gap a rota was generated at, but it only looked inside the month.
        If the tightest pair crossed the month boundary, the number printed was
        too high."""
        wb = book(sheet="Abril 26")
        wb["Abril 26"].cell(row=row(0), column=col(30)).value = 1
        book(sheet="Mayo 26", wb=wb)
        h, pr = common.problem(wb, sheet="Mayo 26", earlier=["Abril 26"], gap=1)
        days = common.solve(pr)
        # force Doctor 01 onto day 1: a gap of 1 with the 30th of April
        days[0] = set(sorted(days[0])[1:]) | {1}
        R.write_rota(h, pr, days, {}, {}, write_summary=False)
        with common.saved(wb) as path:
            _, text = common.audit(path, sheet="Mayo 26", gap=1)
        self.assertIn("smallest gap    : 1 day(s)", text)


if __name__ == "__main__":
    unittest.main()
