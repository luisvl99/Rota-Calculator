#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CAPABILITY 1 -- Reading the workbook.

The workbook is the program's interface.  Everything it knows comes from where
the day numbers are, what colour each cell is and what colour the text of each
`1` is.  If this is read wrong, nothing else matters.
"""
import unittest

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


# --- small helpers to build theme and indexed colours ------------------------

def theme_colour(n):
    from openpyxl.styles.colors import Color
    return Color(theme=n, tint=0.0, type="theme")


def indexed_colour(n):
    from openpyxl.styles.colors import Color
    return Color(indexed=n, type="indexed")


if __name__ == "__main__":
    unittest.main()
