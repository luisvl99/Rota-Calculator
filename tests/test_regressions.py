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

import openpyxl

import common
from common import R, V, book, row, col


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
            shutil.copy2(common.TOUCHUP_BOOK, excel)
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
        # the fixture's Agosto sheet has vetoes, i.e. touch-up mode, and a
        # starting rota with 2-day gaps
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
        wb = book(sheet="Mayo 26", n_days=31)
        wb["Mayo 26"].cell(row=row(0), column=col(4)).value = 1
        book(sheet="Junio 26", wb=wb)
        hist, histT, prev, _ = R.build_history(wb, ["Mayo 26"])
        h = R.Sheet(wb, "Junio 26")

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
            shutil.copy2(common.TOUCHUP_BOOK, excel)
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
        wb["Junio 26"].cell(row=row(0), column=common.COL_DAY_1 - 2).value = True
        h = R.Sheet(wb, "Junio 26")
        self.assertIsNone(h.quota[h.rows[0]])

    def test_nor_is_a_true_in_the_should_row(self):
        """It used to be skipped without a word; now it is refused, since there
        is no telling how many doctors it means."""
        wb = book()
        ws = wb["Junio 26"]
        ws.cell(row=row(12), column=common.COL_DAY_1 - 1).value = "Debería"
        ws.cell(row=row(12), column=col(1)).value = True
        ws.cell(row=row(12), column=col(2)).value = 2
        with self.assertRaisesRegex(ValueError, "holds 'True'"):
            R.Sheet(wb, "Junio 26").should_row_values()

    def test_a_negative_quota_is_explained(self):
        """Before: it ended up as "I cannot fit in the shifts of X", which does
        not say what the problem is."""
        wb = book()
        wb["Junio 26"].cell(row=row(0),
                           column=common.COL_DAY_1 - 2).value = -1
        _, pr = common.problem(wb)
        self.assertTrue(any("negative" in e.text for e in pr.check()))


class TheTouchupFixture(unittest.TestCase):

    def test_the_touchup_tests_do_not_depend_on_the_sample_workbook(self):
        """Before: two touch-up tests copied the sample Provisional.xlsx from the
        root and relied on its Agosto sheet having red vetoes.  When somebody
        emptied that sheet by hand, both failed although no code had changed.
        They now use a frozen copy in tests/fixtures/; this checks the copy
        still holds what they rely on."""
        wb = openpyxl.load_workbook(common.TOUCHUP_BOOK)
        h = R.Sheet(wb, "Agosto")
        self.assertEqual(sum(len(v) for v in h.vetoes.values()), 2)
        self.assertEqual(sum(len(v) for v in h.agreed.values()), 7)


class NamesThatLookLikeLabels(unittest.TestCase):

    def test_a_surname_that_starts_like_a_totals_label_is_a_doctor(self):
        """Before: the list of doctors stopped at the first name that merely
        STARTED like a totals label.  "Sumner, John" starts with "sum", so both
        rota.py and verify.py read 1 doctor out of 12, without a word.  And
        "Shoulders" was taken for the 'Should' row."""
        names = ["Ana Lopez", "Sumner, John", "Shoulders, Ann", "Totten, Max",
                 "Summers, Kim"] + ["Doctor %02d" % i for i in range(6, 13)]
        wb = book(names=names, ones=[(2, 5)])
        ws = wb["Junio 26"]
        ws.cell(row=row(12), column=common.COL_DAY_1 - 1).value = "TOTAL SHIFTS"

        h = R.Sheet(wb, "Junio 26")
        self.assertEqual([h.names[r] for r in h.rows], names)
        self.assertEqual(h.total_row, row(12))
        self.assertEqual(h.should_row_values(), {})

        audited = V.read_rows(ws, common.DAY_ROW, common.COL_DAY_1)
        self.assertEqual([name for _, name in audited], names)
        self.assertEqual(
            V.read_should(ws, common.DAY_ROW, common.COL_DAY_1, 30), ({}, []))


class SheetsThatAreReadWrong(unittest.TestCase):

    def test_a_broken_earlier_month_stops_the_program(self):
        """Before: the history skipped ANY earlier sheet that failed to read, as
        if it were a cover page.  A real month with a name repeated was left out
        of the history, the gap with last month was counted against the month
        before it, and all that came out was a one-line WARNING."""
        wb = book(sheet="Abril 26")
        names = ["Ann"] * 2 + ["Doctor %02d" % i for i in range(3, 13)]
        book(sheet="Mayo 26", n_days=31, names=names, wb=wb)
        book(sheet="Junio 26", wb=wb)
        with common.saved(wb) as path, common.settings_restored(), \
                common.quiet() as out:
            code = R.main(["--options", path + ".none.txt", "--excel", path,
                           "--sheet", "Junio 26", "--dry-run"])
        text = out.getvalue()
        self.assertEqual(code, 1, text[-2000:])
        self.assertIn("Sheet 'Mayo 26' has two rows with the same name", text)
        self.assertIn("comes before the month being computed", text)
        self.assertNotIn("WARNING: skipping sheet 'Mayo 26'", text)

    def test_letters_that_contradict_the_month_are_refused(self):
        """Before: the letter row was believed even when it contradicted the
        month in the sheet name.  A 'Mayo 26' copied from June and still
        lettered L on day 1 was read with 1 May as a Monday (it was a Friday):
        every weekend on the wrong days, without a word."""
        wb = book(sheet="Mayo 26", n_days=31)
        ws = wb["Mayo 26"]
        for d in range(1, 32):          # June's letters, left as they were
            ws.cell(row=common.LETTER_ROW, column=col(d)).value = \
                common.WEEK_LETTERS[(d - 1) % 7]
        with self.assertRaises(ValueError) as e:
            R.Sheet(wb, "Mayo 26")
        self.assertIn("day 1 is a Monday ('L'), but 1 May 2026 is a Friday",
                      str(e.exception))


class TheTotalRow(unittest.TestCase):

    def test_the_total_row_is_filled_whatever_its_exact_label(self):
        """Before: the per-day totals were only written under a label spelled
        exactly "TOTAL GUARDIA" or "TOTAL SHIFTS".  "TOTAL GUARDIAS MES" was
        silently left with last run's numbers.  And under an exact label, the
        =SUM() formulas the sheet had there were overwritten with constants."""
        wb = book()
        ws = wb["Junio 26"]
        ws.cell(row=row(12), column=common.COL_DAY_1 - 1).value = \
            "TOTAL GUARDIAS MES"
        formula = "=SUM(C%d:C%d)" % (row(0), row(11))
        ws.cell(row=row(12), column=col(1)).value = formula
        hist, histT, _, _ = R.build_history(wb, [])
        h, pr = common.problem(wb)
        days = common.solve(pr)
        R.write_rota(h, pr, days, hist, histT)
        self.assertEqual(ws.cell(row=row(12), column=col(1)).value, formula)
        for d in range(2, 31):
            self.assertEqual(ws.cell(row=row(12), column=col(d)).value,
                             sum(1 for i in range(12) if d in days[i]))


class TheLastDayOfTheMonth(unittest.TestCase):

    def test_the_last_day_can_be_made_a_pre_holiday_from_options_txt(self):
        """Before: when day 1 of the NEXT month was a holiday (1 January, 1 May,
        1 November) the last day of this one could only be made a pre-holiday by
        editing the code.  Every year, 31 December was shared out as an ordinary
        weekday, and counted as one in the history from then on."""
        wb = book(sheet="Mayo 26", n_days=31)
        book(sheet="Junio 26", wb=wb)
        with common.saved(wb) as path:
            options = path + ".Options.txt"
            with open(options, "w", encoding="utf-8-sig") as f:
                f.write("MONTH = Junio 26\n"
                        "MONTHS ENDING ON A PRE-HOLIDAY = mayo 26; Junio 26\n"
                        "DRY RUN = YES\n")
            with common.settings_restored(), common.quiet() as out:
                code = R.main(["--options", options, "--excel", path,
                               "--iter", "5000", "--restarts", "1"])
        text = out.getvalue()
        self.assertEqual(code, 0, text[-2000:])
        self.assertIn("pre-holidays=[31]", text)      # May, in the history
        self.assertIn("pre-holidays: 30", text)       # June, being computed


class TheAuditor(unittest.TestCase):

    def test_the_smallest_gap_includes_the_month_boundary(self):
        """Before: verify.py advertised the smallest gap as the quick way to see
        which gap a rota was generated at, but it only looked inside the month.
        If the tightest pair crossed the month boundary, the number printed was
        too high."""
        wb = book(sheet="Mayo 26", n_days=31)
        wb["Mayo 26"].cell(row=row(0), column=col(31)).value = 1
        book(sheet="Junio 26", wb=wb)
        h, pr = common.problem(wb, sheet="Junio 26", earlier=["Mayo 26"], gap=1)
        days = common.solve(pr)
        # force Doctor 01 onto day 1: a gap of 1 with the 31st of May
        days[0] = set(sorted(days[0])[1:]) | {1}
        R.write_rota(h, pr, days, {}, {}, write_summary=False)
        with common.saved(wb) as path:
            _, text = common.audit(path, sheet="Junio 26", gap=1)
        self.assertIn("smallest gap    : 1 day(s)", text)


class AMissingMonth(unittest.TestCase):

    def test_the_gap_is_not_linked_across_a_missing_month(self):
        """Before: the gap with last month was counted against the last earlier
        sheet that could be read, whichever month it was.  With 'Junio 26' then
        'Agosto 26' (no July), shifts on June 29-30 still ruled out August 1-2,
        and a 1 written by hand on August 1 was reported as clashing with "the
        end of last month"."""
        wb = book(sheet="Junio 26")
        for d in (27, 30):
            wb["Junio 26"].cell(row=row(0), column=col(d)).value = 1
        book(sheet="Agosto 26", n_days=31, ones=[(0, 1)], wb=wb)
        with common.saved(wb) as path, common.settings_restored(), \
                common.quiet() as out:
            code = R.main(["--options", path + ".none.txt", "--excel", path,
                           "--sheet", "Agosto 26", "--dry-run",
                           "--iter", "5000", "--restarts", "1"])
        text = out.getvalue()
        self.assertEqual(code, 0, text[-2000:])
        self.assertIn("NOTE: The last month before 'Agosto 26' is 'Junio 26', "
                      "not July 2026", text)
        self.assertNotIn("clashes with their shift at the end of last month",
                         text)
        self.assertRegex(text, r"Junio 26 +2 shifts")    # still in the history
        # consecutive months, and months that cannot be dated, stay linked
        wb = book(sheet="Julio 26", n_days=31)
        book(sheet="Diciembre 26", n_days=31, wb=wb)
        july, december = R.Sheet(wb, "Julio 26"), R.Sheet(wb, "Diciembre 26")
        self.assertIs(R.gap_link(july, "Agosto 26")[0], july)
        self.assertIs(R.gap_link(december, "Enero 27")[0], december)
        self.assertIs(R.gap_link(july, "Rota")[0], july)
        self.assertIsNone(R.gap_link(december, "Enero 26")[0])

    def test_a_missing_month_breaks_the_link_in_the_audit_too(self):
        """Before: verify.py checked the gap against the last earlier month,
        whichever it was.  With 'Junio 26' then 'Agosto 26' (no July), a shift
        on June 30 and another on August 1 came out as a GAP WITH LAST MONTH
        failure, although a whole month lies between them."""
        wb = book(sheet="Junio 26")
        wb["Junio 26"].cell(row=row(0), column=col(30)).value = 1
        book(sheet="Agosto 26", n_days=31, ones=[(0, 1)], wb=wb)
        with common.saved(wb) as path:
            _, text = common.audit(path, sheet="Agosto 26")
        self.assertNotIn("GAP WITH LAST MONTH", text)
        self.assertIn("'Junio 26', which is not the month just before it", text)
        self.assertIn("previous month  : none ('Junio 26' is not the month "
                      "before)", text)
        # with July in place the link is checked as before
        self.assertTrue(V.is_month_before("Julio 26", "Agosto 26"))
        self.assertTrue(V.is_month_before("Diciembre", "Enero"))
        self.assertTrue(V.is_month_before("December 2026", "January 27"))
        self.assertFalse(V.is_month_before("Diciembre 26", "Enero 26"))


class WhatTheMessagesSay(unittest.TestCase):

    def test_the_forced_day_message_gives_the_gap_in_use(self):
        """Before: with the gap lowered to 2, the explanation of why several
        doctors were all forced onto the same day still blamed "the 3-day gap",
        which was not the one in use."""
        free = (1, 3, 5)
        wb = book(blocked=[(i, d) for i in range(4) for d in range(1, 31)
                           if d not in free])
        for i in range(4):
            wb["Junio 26"].cell(row=row(i), column=common.COL_DAY_1 - 2) \
                .value = 3
        _, pr = common.problem(wb, gap=2)
        text = "\n".join(e.text for e in pr.check())
        self.assertIn("on day 1, 4 doctors have to work no matter what", text)
        self.assertIn("and the 2-day gap, EVERY possible rota", text)
        self.assertNotIn("3-day gap", text)

    def test_long_names_are_not_cut_in_the_report(self):
        """Before: the report cut every name at 18 characters, so 'María del
        Carmen López' and 'María del Carmen Lozano' both came out as 'María del
        Carmen L', and nobody could tell which line was whose."""
        names = ["María del Carmen López", "María del Carmen Lozano"] + \
            ["Doctor %02d" % i for i in range(3, 13)]
        wb = book(names=names)
        hist, histT, _, _ = R.build_history(wb, [])
        h, pr = common.problem(wb)
        text = R.report(pr, h, common.solve(pr), hist, histT)
        for n in names[:2]:
            self.assertRegex(text, r"\n%s +6 " % n)


class TheSummaryTables(unittest.TestCase):

    def test_a_this_month_table_in_the_letter_row_is_found(self):
        """Before: only the day-number row was searched for the table headers,
        and its first table was taken as THIS MONTH.  'Julio 26 ' has its THIS
        MONTH headers in the letter row and HASTA AHORA in the day row, so
        HASTA AHORA was taken as THIS MONTH: computing that month would have
        written this month's counts over the running totals."""
        wb = book()
        ws = wb["Junio 26"]
        for k, h in enumerate(common.HEADERS):
            ws.cell(row=common.LETTER_ROW, column=34 + k).value = h
            ws.cell(row=common.DAY_ROW, column=42 + k).value = h
        ws.cell(row=common.LETTER_ROW, column=42).value = "HASTA AHORA"
        month, so_far = R.locate_columns(R.Sheet(wb, "Junio 26"))
        self.assertEqual((month["MTW"], so_far["MTW"]), (34, 42))

    def test_untitled_tables_keep_the_old_order(self):
        wb = book()
        common.tables(wb, titles=(None, None))
        month, so_far = R.locate_columns(R.Sheet(wb, "Junio 26"))
        self.assertEqual((month["MTW"], so_far["MTW"]), (34, 42))

    def test_the_titles_decide_which_is_which(self):
        wb = book()
        common.tables(wb, titles=("HASTA ESTE MES", "ESTE MES"))
        month, so_far = R.locate_columns(R.Sheet(wb, "Junio 26"))
        self.assertEqual((month["MTW"], so_far["MTW"]), (42, 34))


class TheShouldRowIsTakenAsWritten(unittest.TestCase):
    """Before: the numbers of the 'Should' row were squeezed into 2-3, so a day
    that asked for 4 got 3 without a word, and verify.py squeezed them the same
    way and gave that day the all clear.  'Junio 26' in the sample workbook
    asks for 4 on its first five days."""

    @staticmethod
    def _book():
        wb = book()
        ws = wb["Junio 26"]
        ws.cell(row=row(12), column=common.COL_DAY_1 - 1).value = "Debería"
        ws.cell(row=row(12), column=col(1)).value = 4
        return wb

    def test_a_day_that_asks_for_four_gets_four(self):
        wb = self._book()
        h, pr = common.problem(wb)
        self.assertEqual((pr.dmin[1], pr.dmax[1]), (4, 4))
        self.assertTrue(any("asks for 4 on day 1, outside the usual 2 to 3"
                            in m for m in pr.warnings), pr.warnings)
        days = common.solve(pr)          # R.verify does not call it a failure
        self.assertEqual(sum(1 for s in days if 1 in s), 4)

        R.write_rota(h, pr, days, {}, {}, write_summary=False)
        with common.saved(wb) as path:
            code, text = common.audit(path)
        self.assertEqual(code, 0, text)
        self.assertIn("1 days with 4", text)
        self.assertIn("ALL CORRECT: colours, the 'Should' row, 2-3 doctors/day "
                      "on the other days", text)

        # and verify.py does not let a 3 through on that day any more
        first = next(i for i in range(pr.M) if 1 in days[i])
        wb["Junio 26"].cell(row=row(first), column=col(1)).value = None
        with common.saved(wb) as path:
            code, text = common.audit(path)
        self.assertEqual(code, 1)
        self.assertIn("SHOULD: day 1 has 3 doctors and the 'Should' row asks "
                      "for 4", text)
        self.assertNotIn("COVERAGE: day 1", text)

    def test_the_screen_and_the_report_say_so(self):
        with common.saved(self._book()) as path, common.settings_restored(), \
                common.quiet() as out:
            code = R.main(["--options", path + ".none.txt", "--excel", path,
                           "--sheet", "Junio 26", "--dry-run",
                           "--iter", "20000", "--restarts", "1"])
        text = out.getvalue()
        self.assertEqual(code, 0, text[-2000:])
        self.assertIn("OK  2. between 2 and 3 doctors each day, except on day "
                      "1: what the 'Should' row asks for", text)
        self.assertRegex(text, r"days with 4 doctors: 1;  with 3: \d+;  "
                               r"with 2: \d+")


if __name__ == "__main__":
    unittest.main()
