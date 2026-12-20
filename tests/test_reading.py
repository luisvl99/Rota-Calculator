#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CAPABILITY 1 -- Reading the workbook.

The workbook is the program's interface.  Everything it knows comes from where
the day numbers are, what colour each cell is and what colour the text of each
`1` is.  If this is read wrong, nothing else matters.
"""
import re
import unittest

import openpyxl
from openpyxl.styles import Font, PatternFill

import common
from common import R, V, book, row, col, RED, YELLOW


class LocatingTheGrid(unittest.TestCase):

    def test_finds_the_day_row_and_the_columns(self):
        h = R.Sheet(book(), "Junio 26")
        self.assertEqual(h.day_row, common.DAY_ROW)
        self.assertEqual(h.col_day1, common.COL_DAY_1)
        self.assertEqual(h.name_col, common.COL_DAY_1 - 1)
        self.assertEqual(h.quota_col, common.COL_DAY_1 - 2)
        self.assertEqual(h.n_days, 30)
        self.assertEqual(len(h.rows), 12)

    def test_demands_room_on_the_left_for_the_names(self):
        # day numbers starting in column A leave nowhere to put the names; it
        # has to say so, not blow up internally
        with self.assertRaises(ValueError) as e:
            R.Sheet(book(col1=1), "Junio 26")
        self.assertIn("first column", str(e.exception))

    def test_a_sheet_that_is_not_a_month_is_rejected(self):
        wb = book()
        wb.create_sheet("Cover")["A1"] = "Rota 2026"
        with self.assertRaises(ValueError):
            R.Sheet(wb, "Cover")

    def test_the_history_skips_sheets_that_are_not_months(self):
        wb = book(sheet="Mayo 26", n_days=31)
        wb.create_sheet("Summary")["A1"] = "totals"
        book(sheet="Junio 26", wb=wb)
        _, _, prev, skipped = R.build_history(wb, ["Mayo 26", "Summary"])
        self.assertEqual([n for n, _ in skipped], ["Summary"])
        self.assertEqual(prev.name, "Mayo 26")


class ReadingTheDoctors(unittest.TestCase):

    def test_stops_at_the_totals_row(self):
        wb = book()
        ws = wb["Junio 26"]
        ws.cell(row=row(12), column=common.COL_DAY_1 - 1).value = "TOTAL GUARDIAS MES"
        ws.cell(row=row(13), column=common.COL_DAY_1 - 1).value = "Ghost"
        h = R.Sheet(wb, "Junio 26")
        self.assertEqual(len(h.rows), 12)
        self.assertNotIn("Ghost", h.names.values())

    def test_two_doctors_with_the_same_name_are_refused(self):
        # the name is what links to earlier months: if it repeats, the history
        # adds both rows up and nobody notices
        names = ["Ann"] * 2 + ["Doctor %02d" % i for i in range(3, 13)]
        with self.assertRaises(ValueError) as e:
            R.Sheet(book(names=names), "Junio 26")
        self.assertIn("same name", str(e.exception))

    def test_reads_everybody_s_quota(self):
        h = R.Sheet(book(), "Junio 26")
        self.assertEqual([h.quota[r] for r in h.rows], [6] * 12)

    def test_the_quota_column_can_be_after_the_days_with_another_title(self):
        """Names in column A left no room for the quota on their left, and a
        'Nº preferencia' column after the days was not read: everybody got 0."""
        for title in ("Nº preferencia", "Turnos", "Número", "Preferencias",
                      "Shifts"):
            wb = book(col1=2)                  # names in A, days from B
            ws = wb["Junio 26"]
            # nearer, but PREFESTIVOS is a kind of day, not 'preferencias'
            ws.cell(row=common.DAY_ROW, column=col(31, 2)).value = "PREFESTIVOS"
            ws.cell(row=common.DAY_ROW, column=col(32, 2)).value = title
            for i in range(12):
                ws.cell(row=row(i), column=col(31, 2)).value = 1
                ws.cell(row=row(i), column=col(32, 2)).value = 6 + i % 2
            h = R.Sheet(wb, "Junio 26")
            self.assertEqual([h.quota[r] for r in h.rows], [6, 7] * 6, title)
        # and the auditor reads the same column, by itself
        h, pr = common.problem(wb)
        R.write_rota(h, pr, common.solve(pr), {}, {}, write_summary=False)
        with common.saved(wb) as path:
            code, text = common.audit(path)
            self.assertEqual(code, 0, text)
            ws.cell(row=row(0), column=col(32, 2)).value = 7
            wb.save(path)
            code, text = common.audit(path)
        self.assertIn("QUOTA: Doctor 01 does 6 shifts and is due 7", text)

    def test_an_empty_quota_is_not_a_silent_zero(self):
        wb = book()
        wb["Junio 26"].cell(row=row(0), column=common.COL_DAY_1 - 2).value = None
        h = R.Sheet(wb, "Junio 26")
        self.assertIsNone(h.quota[h.rows[0]])
        _, pr = common.problem(wb)
        self.assertTrue(any("no number of shifts" in m for m in pr.warnings))


class TheColours(unittest.TestCase):

    def test_classifies_the_fills(self):
        self.assertEqual(R.classify(None), R.FREE)
        self.assertEqual(R.classify((255, 255, 255)), R.FREE)
        self.assertEqual(R.classify((242, 242, 242)), R.FREE)   # very light grey
        self.assertEqual(R.classify((0, 176, 80)), R.GREEN)
        self.assertEqual(R.classify((146, 208, 80)), R.GREEN)
        self.assertEqual(R.classify((255, 255, 0)), R.BLOCKED)
        self.assertEqual(R.classify((255, 0, 0)), R.BLOCKED)
        self.assertEqual(R.classify((239, 0, 165)), R.BLOCKED)

    def test_resolves_all_three_excel_colour_formats(self):
        wb = book()
        ws = wb["Junio 26"]
        ws.cell(row=row(0), column=col(4)).fill = PatternFill(
            "solid", fgColor=YELLOW)                         # direct RGB
        ws.cell(row=row(1), column=col(4)).fill = PatternFill(
            "solid", start_color=theme_colour(9))            # theme colour
        ws.cell(row=row(2), column=col(4)).fill = PatternFill(
            "solid", start_color=indexed_colour(11))         # old palette
        h = R.Sheet(wb, "Junio 26")
        self.assertEqual(h.state[h.rows[0]][4], R.BLOCKED)
        self.assertEqual(h.state[h.rows[1]][4], R.GREEN)     # theme 9 = green
        self.assertEqual(h.state[h.rows[2]][4], R.GREEN)     # index 11 = green

    def test_the_auditor_reads_the_colours_the_same_way(self):
        # verify.py resolves the colours with its own code: if the two
        # disagreed, the audit would be worthless
        for rgb in ((0, 176, 80), (255, 0, 0), (255, 255, 0), (255, 255, 255),
                    (242, 242, 242), (68, 114, 196), (146, 208, 80)):
            self.assertEqual(common.V.is_blocked(rgb),
                             R.classify(rgb) == R.BLOCKED, rgb)
            self.assertEqual(common.V.is_green(rgb),
                             R.classify(rgb) == R.GREEN, rgb)

    def test_green_is_a_preference_and_any_other_colour_forbids(self):
        wb = book(greens=[(0, 4)], blocked=[(0, 10)])
        h, pr = common.problem(wb)
        self.assertIn(4, pr.green[0])
        self.assertIn(4, pr.avail[0])          # green does NOT forbid
        self.assertNotIn(10, pr.avail[0])      # yellow DOES


class TheFontColourOfTheOnes(unittest.TestCase):

    def test_green_is_an_agreed_shift(self):
        h, pr = common.problem(book(agreed=[(0, 4)]))
        self.assertEqual(pr.agreed[0], {4})

    def test_red_is_a_veto_and_turns_on_touchup_mode(self):
        h, pr = common.problem(book(ones=[(0, 4)], vetoes=[(1, 8)]))
        self.assertEqual(pr.vetoes[1], {8})
        self.assertNotIn(8, pr.avail[1])
        self.assertTrue(pr.touchup)

    def test_black_means_the_program_put_it_there_and_it_can_move(self):
        h, pr = common.problem(book(ones=[(0, 4)]))
        self.assertFalse(pr.touchup)
        self.assertEqual(pr.agreed[0], set())
        self.assertEqual(pr.fixed[0], {4})     # kept by hard constraint 4

    def test_red_text_on_something_that_is_not_a_1_is_not_a_veto(self):
        wb = book()
        c = wb["Junio 26"].cell(row=row(0), column=col(9))
        c.value, c.font = "V", Font(color=RED)
        h = R.Sheet(wb, "Junio 26")
        self.assertEqual(h.vetoes[h.rows[0]], set())
        self.assertEqual([(n, d) for n, d, _ in h.odd_reds],
                         [("Doctor 01", 9)])


class HolidaysAndWeekdays(unittest.TestCase):

    def test_a_holiday_is_a_red_cell_in_the_letter_row(self):
        h = R.Sheet(book(holidays=[6, 20]), "Junio 26")
        self.assertEqual(h.holidays, {6, 20})
        self.assertEqual(h.pre_holidays, {5, 19})      # the eve, on its own
        self.assertEqual(h.block(6), "HOL")
        self.assertEqual(h.block(5), "PRE")

    def test_two_holidays_in_a_row_are_not_each_other_s_eve(self):
        h = R.Sheet(book(holidays=[6, 7]), "Junio 26")
        self.assertEqual(h.pre_holidays, {5})

    def test_the_blocks_come_from_the_day_of_the_week(self):
        h = R.Sheet(book(), "Junio 26")          # day 1 = Monday
        self.assertEqual([h.block(d) for d in (1, 2, 3, 4, 5, 6, 7)],
                         ["MTW", "MTW", "MTW", "THU", "FRI", "SS", "SS"])

    def test_without_a_letter_row_the_month_comes_from_the_sheet_name(self):
        h = R.Sheet(book(sheet="Mayo 26", letters=False), "Mayo 26")
        self.assertIsNone(h.letter_row)
        self.assertEqual(h.dow[1], 4)           # 1 May 2026 was a Friday

    def test_english_sheet_names_work_too(self):
        h = R.Sheet(book(sheet="May 26", letters=False), "May 26")
        self.assertEqual(h.dow[1], 4)
        self.assertEqual(R.sheet_date("August 26"), (2026, 8))

    def test_it_warns_if_there_are_too_many_columns_for_that_month(self):
        with self.assertRaises(ValueError) as e:
            R.Sheet(book(sheet="Febrero 26", letters=False), "Febrero 26")
        self.assertIn("only has 28", str(e.exception))

    def test_it_works_out_the_year_from_the_sheet_name(self):
        self.assertEqual(R.sheet_date("Julio 26 "), (2026, 7))
        self.assertEqual(R.sheet_date("septiembre 2027"), (2027, 9))
        self.assertIsNone(R.sheet_date("Cover"))


class TheShouldRow(unittest.TestCase):

    def test_its_numbers_override_the_coverage_by_block(self):
        wb = book()
        ws = wb["Junio 26"]
        ws.cell(row=row(12), column=common.COL_DAY_1 - 1).value = "Debería"
        for d in range(1, 31):
            ws.cell(row=row(12), column=col(d)).value = 2
        h, pr = common.problem(wb)
        self.assertEqual(len(h.should_row_values()), 30)
        self.assertEqual(pr.dmin[6], 2)         # day 6 is a Saturday: without
        self.assertEqual(pr.dmax[6], 2)         # the 'Should' row it would be 3
        self.assertTrue(pr.uses_should_row)
        self.assertTrue(any("'Should' row" in m for m in pr.warnings))

    def test_an_english_should_row_works_too(self):
        wb = book()
        ws = wb["Junio 26"]
        ws.cell(row=row(12), column=common.COL_DAY_1 - 1).value = "Should"
        for d in range(1, 31):
            ws.cell(row=row(12), column=col(d)).value = 2
        self.assertEqual(len(R.Sheet(wb, "Junio 26").should_row_values()), 30)

    @staticmethod
    def _with_should(values):
        """book() plus a 'Debería' row holding {day: value} (row 16)."""
        wb = book()
        ws = wb["Junio 26"]
        ws.cell(row=row(12), column=common.COL_DAY_1 - 1).value = "Debería"
        for d, v in values.items():
            ws.cell(row=row(12), column=col(d)).value = v
        return wb

    def test_its_empty_cells_leave_the_day_to_the_options(self):
        _, pr = common.problem(self._with_should({3: 3}))
        self.assertEqual((pr.dmin[3], pr.dmax[3]), (3, 3))   # Wednesday, pinned
        self.assertEqual((pr.dmin[4], pr.dmax[4]), (2, 3))   # Thursday, free
        self.assertEqual((pr.dmin[6], pr.dmax[6]), (3, 3))   # Saturday, options
        self.assertEqual(pr.should, {3: 3})

    def test_a_number_typed_as_text_counts(self):
        wb = self._with_should({1: " 3 ", 2: 4.0})
        self.assertEqual(R.Sheet(wb, "Junio 26").should_row_values(),
                         {1: 3, 2: 4})
        self.assertEqual(V.read_should(wb["Junio 26"], common.DAY_ROW,
                                       common.COL_DAY_1, 30), ({1: 3, 2: 4}, []))

    def test_anything_else_stops_it(self):
        """Text, a formula, a fraction or a negative number used to be skipped
        without a word, and that day fell back to Options.txt."""
        for value in ("3 o 4", "=C15", 2.5, -1, True):
            with self.subTest(value=value):
                wb = self._with_should({1: value, 2: 3})
                with self.assertRaisesRegex(ValueError, r"cell C16 .*day 1"):
                    R.Sheet(wb, "Junio 26").should_row_values()
                self.assertEqual(
                    V.read_should(wb["Junio 26"], common.DAY_ROW,
                                  common.COL_DAY_1, 30),
                    ({2: 3}, [(1, "C16", value)]))

    def test_more_doctors_than_the_sheet_has_stops_it(self):
        wb = self._with_should({1: 13})
        with self.assertRaisesRegex(ValueError, "only has 12"):
            R.Sheet(wb, "Junio 26").should_row_values()

    def test_the_program_explains_a_bad_cell_instead_of_crashing(self):
        wb = self._with_should({1: "3 o 4"})
        with common.saved(wb) as path, common.settings_restored(), \
                common.quiet() as out:
            code = R.main(["--options", path + ".none.txt", "--excel", path,
                           "--sheet", "Junio 26", "--dry-run"])
        text = out.getvalue()
        self.assertEqual(code, 1, text[-2000:])
        self.assertIn("cell C16 of the 'Should' row (day 1) holds '3 o 4'",
                      text)


class TheSoFarTable(unittest.TestCase):
    """The SO FAR (HASTA AHORA) table of the first month: what each person had
    done before it, for a sheet used on its own.  It includes the month it
    sits in, so what counts is SO FAR minus THIS MONTH."""

    BEFORE = [5, 1, 2, 4, 0, 0, 12]          # in the order of common.HEADERS

    def _hist(self, pr, i=0):
        return dict(zip(R.BLOCKS, pr.hist[i])), pr.T[i] - pr.req[i]

    def test_a_sheet_on_its_own_starts_from_it(self):
        wb = book()
        common.tables(wb, so_far={0: self.BEFORE})
        _, pr = common.problem(wb)
        self.assertEqual(self._hist(pr), (
            {"MTW": 5, "THU": 1, "FRI": 2, "SS": 4, "PRE": 0, "HOL": 0}, 12))
        self.assertEqual(pr.hist[1], [0] * 6)
        self.assertTrue(any("Doctor 02" in m and "history" in m
                            for m in pr.warnings), pr.warnings)

    def test_this_month_is_taken_off(self):
        wb = book(ones=[(0, 1), (0, 8), (0, 15), (0, 22)])
        common.tables(wb, so_far={0: [7, 2, 2, 5, 0, 0, 16]},
                      this_month={0: [2, 1, 0, 1, 0, 0, 4]})
        _, pr = common.problem(wb)
        self.assertEqual(pr.hist[0], self.BEFORE[:6])
        self.assertEqual(self._hist(pr)[1], 12)

    def test_what_it_writes_reads_back_the_same(self):
        """Computing the month again must not count it twice."""
        wb = book()
        _, so_far_col = common.tables(wb, so_far={0: self.BEFORE})
        hist, histT, _, _ = R.build_history(wb, [])
        h = R.Sheet(wb, "Junio 26")
        start = R.starting_totals(h)
        R.add_history(hist, histT, start)
        pr = R.Problem(h, None, hist, histT)
        R.write_rota(h, pr, common.solve(pr), hist, histT)
        total_cell = wb["Junio 26"].cell(row=row(0), column=so_far_col + 6)
        self.assertEqual(total_cell.value, 12 + 6)
        again = R.starting_totals(R.Sheet(wb, "Junio 26"))
        self.assertEqual(again[0]["Doctor 01"], start[0]["Doctor 01"])
        self.assertEqual(again[1]["Doctor 01"], 12)
        self.assertEqual(sum(again[1].values()), 12)     # the rest: 0 before
        self.assertIn("minus THIS MONTH", again[2][0])

    def test_a_copy_of_last_month_stops_it(self):
        """THIS MONTH full and no 1s: there is no telling whether SO FAR
        already includes this month."""
        wb = book()
        common.tables(wb, so_far={0: [7, 2, 2, 5, 0, 0, 16]},
                      this_month={0: [2, 1, 0, 1, 0, 0, 4]})
        with self.assertRaises(ValueError) as e:
            common.problem(wb)
        self.assertIn("Doctor 01: THIS MONTH says 4, the row has 0 (SO FAR "
                      "minus THIS MONTH: 12)", str(e.exception))
        self.assertIn("empty the THIS MONTH table", str(e.exception))

    def test_without_a_this_month_table_it_is_the_totals_before(self):
        """A SO FAR table on its own used to stop the program.  It is the
        totals before the month, the 1s written by hand are not taken off it,
        and it is left as it is, so computing the month again reads the same
        numbers."""
        wb = book(ones=[(0, 1), (0, 8)])
        _, so_far_col = common.tables(wb, so_far={0: self.BEFORE},
                                      titles=(False, "HASTA AHORA"))
        hist, histT, _, _ = R.build_history(wb, [])
        h = R.Sheet(wb, "Junio 26")
        start = R.starting_totals(h)
        self.assertIn("no THIS MONTH table, so SO FAR is the totals before "
                      "'Junio 26'", start[2][1])
        R.add_history(hist, histT, start)
        pr = R.Problem(h, None, hist, histT)
        self.assertEqual(pr.hist[0], self.BEFORE[:6])
        self.assertEqual(self._hist(pr)[1], 12)
        R.write_rota(h, pr, common.solve(pr), hist, histT, so_far_read=True)
        ws = wb["Junio 26"]
        self.assertEqual([ws.cell(row=row(0), column=so_far_col + k).value
                          for k in range(7)], self.BEFORE)
        again = R.starting_totals(R.Sheet(wb, "Junio 26"))
        self.assertEqual(again[:2], start[:2])

    def test_a_this_month_table_short_of_columns_stops_it(self):
        wb = book()
        common.tables(wb, so_far={0: self.BEFORE},
                      titles=(False, "HASTA AHORA"))
        common.tables(wb, this_month={}, titles=("ESTE MES", False),
                      headers=("L-M-X", "J", "V", "S-D", "TOTAL"))
        with self.assertRaisesRegex(ValueError, "is missing Pre-holiday, "
                                                "Holiday.  Add those columns"):
            common.problem(wb)

    def test_anything_but_whole_numbers_stops_it(self):
        for value, says in (("=AH4", "holds a formula, =AH4"),
                            ("doce", "holds 'doce'"), (2.5, "holds '2.5'")):
            with self.subTest(value=value):
                wb = book()
                common.tables(wb, so_far={0: [value] + self.BEFORE[1:]})
                with self.assertRaisesRegex(
                        ValueError, r"cell AP4 of the SO FAR .*Doctor 01, "
                                    r"M-T-W\) %s" % re.escape(says)):
                    common.problem(wb)

    def test_a_total_smaller_than_the_blocks_stops_it(self):
        wb = book()
        common.tables(wb, so_far={0: self.BEFORE[:6] + [11]})
        with self.assertRaisesRegex(ValueError, "does not add up: before this "
                                    "month the blocks come to 12 shifts, more "
                                    "than its TOTAL of 11"):
            common.problem(wb)

    def test_a_total_bigger_than_the_blocks_is_kept(self):
        """With every block column there, a TOTAL bigger than the blocks
        stopped the program.  It can hold shifts no column shows, and a real
        HASTA AHORA does, by 1 or 2 for most people."""
        wb = book()
        common.tables(wb, so_far={0: self.BEFORE[:6] + [14]})
        hist, total, notes = R.starting_totals(R.Sheet(wb, "Junio 26"))
        self.assertEqual((hist["Doctor 01"]["MTW"], total["Doctor 01"]), (5, 14))
        self.assertIn("for 1 person the TOTAL is bigger than the blocks",
                      notes[1])

    def test_missing_block_columns_count_as_zero(self):
        """The sample 'Julio 26 ' has no PRE or HOL columns in HASTA AHORA."""
        wb = book()
        common.tables(wb, so_far={0: [5, 1, 2, 4, 13]},
                      this_month={}, headers=("L-M-X", "J", "V", "S-D", "TOTAL"))
        h = R.Sheet(wb, "Junio 26")
        hist, total, notes = R.starting_totals(h)
        self.assertEqual(hist["Doctor 01"]["PRE"], 0)
        self.assertEqual(total["Doctor 01"], 13)
        self.assertIn("no Pre-holiday or Holiday columns", notes[1])

    def test_the_first_month_of_a_workbook_starts_the_ones_after_it(self):
        wb = book(sheet="Mayo 26", n_days=31, ones=[(0, 4), (0, 11)])
        common.tables(wb, "Mayo 26", n_days=31,
                      so_far={0: [7, 1, 2, 4, 0, 0, 14]},
                      this_month={0: [2, 0, 0, 0, 0, 0, 2]})
        book(wb=wb)
        # only the first month's table is read: this one is output
        common.tables(wb, so_far={0: [99, 0, 0, 0, 0, 0, 99]})
        _, pr = common.problem(wb, earlier=["Mayo 26"])
        # 5 before May, plus the Mondays 4 and 11 of May
        self.assertEqual(pr.hist[0], [7, 1, 2, 4, 0, 0])
        self.assertEqual(self._hist(pr)[1], 14)

    def test_the_screen_and_the_report_say_where_it_came_from(self):
        wb = book()
        common.tables(wb, so_far={0: self.BEFORE})
        with common.saved(wb) as path, common.settings_restored(), \
                common.quiet() as out:
            code = R.main(["--options", path + ".none.txt", "--excel", path,
                           "--sheet", "Junio 26", "--dry-run",
                           "--iter", "20000", "--restarts", "1"])
        text = out.getvalue()
        self.assertEqual(code, 0, text[-2000:])
        self.assertRegex(text, r"SHARE BY BLOCK .*\n  history before 'Junio "
                               r"26': its SO FAR table, 1 person with 12 "
                               r"shifts")
        self.assertIn("OK  5. nobody repeats within 3 days (there is no last "
                      "month to check against)", text)

    def test_the_program_runs_with_only_a_so_far_table(self):
        wb = book()
        _, so_far_col = common.tables(wb, so_far={0: self.BEFORE},
                                      titles=(False, "HASTA AHORA"))
        with common.saved(wb) as path, common.settings_restored(), \
                common.quiet() as out:
            code = R.main(["--options", path + ".none.txt", "--excel", path,
                           "--sheet", "Junio 26",
                           "--iter", "20000", "--restarts", "1"])
            ws = openpyxl.load_workbook(
                R.output_name(path, "Junio 26"))["Junio 26"]
        text = out.getvalue()
        self.assertEqual(code, 0, text[-2000:])
        self.assertIn("SO FAR left as it was, with the totals before this "
                      "month", text)
        self.assertNotIn("WARNING: the SO FAR table is missing", text)
        self.assertEqual([ws.cell(row=row(0), column=so_far_col + k).value
                          for k in range(7)], self.BEFORE)


# --- small helpers to build theme and indexed colours ------------------------

def theme_colour(n):
    from openpyxl.styles.colors import Color
    return Color(theme=n, tint=0.0, type="theme")


def indexed_colour(n):
    from openpyxl.styles.colors import Color
    return Color(indexed=n, type="indexed")


if __name__ == "__main__":
    unittest.main()
