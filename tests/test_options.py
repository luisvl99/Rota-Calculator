#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CAPABILITY 5 -- Options.txt and the command line.

Options.txt is edited by people who do not touch code, in Notepad.  So a
mistyped value has to produce a sentence they can read rather than a Python
traceback, a `#` mid-line has to be a comment but `Rota #2.xlsx` must not be,
and the Spanish keys the department already has in its file have to keep
working.

The last class launches rota.py for real, as a separate process, to check the
exit codes and that the command line overrides the file.
"""
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

import common
from common import R


def write_options(text, folder, name="Options.txt"):
    path = os.path.join(folder, name)
    with open(path, "w", encoding="utf-8-sig") as f:
        f.write(text)
    return path


class ReadingTheFile(unittest.TestCase):

    def _read(self, text):
        tmp = tempfile.mkdtemp()
        try:
            return R.read_options(write_options(text, tmp))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_accents_and_capitals_make_no_difference(self):
        op = self._read("QUALITY = maximum\nMÉDICOS EN FINDES Y FESTIVOS = 3\n")
        self.assertEqual(R.opt(op, "QUALITY"), "maximum")
        self.assertEqual(R.opt(op, "DOCTORS ON WEEKENDS AND HOLIDAYS"), "3")
        self.assertEqual(R._key("  Minimum_Gap : "), "MINIMUM GAP")

    def test_the_old_spanish_keys_still_work(self):
        # the department's existing Options.txt has to keep working
        op = self._read("MES = Agosto\nFICHERO EXCEL = Provisional.xlsx\n"
                        "CALIDAD = MÁXIMA\nVARIANTE = 4\n"
                        "SEPARACION MINIMA ENTRE GUARDIAS = AUTOMATICO\n"
                        "RESPETAR LOS UNOS YA ESCRITOS = SI\n"
                        "PROBAR SIN GUARDAR = NO\n")
        self.assertEqual(R.opt(op, "MONTH"), "Agosto")
        self.assertEqual(R.opt(op, "EXCEL FILE"), "Provisional.xlsx")
        self.assertEqual(R.opt(op, "QUALITY"), "MÁXIMA")
        self.assertEqual(R.opt(op, "VARIANT"), "4")
        self.assertEqual(R.opt(op, "MINIMUM GAP BETWEEN SHIFTS"), "AUTOMATICO")
        self.assertEqual(R.opt(op, "KEEP EXISTING ONES"), "SI")
        self.assertEqual(R.opt(op, "DRY RUN"), "NO")

    def test_the_spanish_values_still_work_too(self):
        for spanish, english in (("SÍ", "YES"), ("NO", "NO")):
            self.assertEqual(R.YES_NO[R._key(spanish)], R.YES_NO[english])
        self.assertEqual(R.QUALITY_LEVELS[R._key("MÁXIMA")],
                         R.QUALITY_LEVELS["MAXIMUM"])
        self.assertEqual(R.GREEN_LEVELS[R._key("NINGUNA")],
                         R.GREEN_LEVELS["NONE"])
        self.assertIn(R._key("AUTOMÁTICO"), R.AUTOMATIC)

    def test_both_equals_and_colon_work(self):
        self.assertEqual(R.opt(self._read("MONTH = Agosto"), "MONTH"), "Agosto")
        self.assertEqual(R.opt(self._read("MONTH: Agosto"), "MONTH"), "Agosto")

    def test_lines_starting_with_a_hash_are_comments(self):
        op = self._read("# MONTH = Agosto\nMONTH = Mayo")
        self.assertEqual(R.opt(op, "MONTH"), "Mayo")

    def test_a_lone_hash_starts_a_comment_mid_line(self):
        op = self._read("MONTH = Mayo  # the next one")
        self.assertEqual(R.opt(op, "MONTH"), "Mayo")

    def test_a_hash_stuck_to_the_text_does_not(self):
        # otherwise a file called "Rota #2.xlsx" was cut in half
        op = self._read("EXCEL FILE = Rota #2.xlsx")
        self.assertEqual(R.opt(op, "EXCEL FILE"), "Rota #2.xlsx")

    def test_a_file_that_does_not_exist_is_not_an_error(self):
        self.assertEqual(R.read_options("no-such-file-ever.txt"), {})

    def test_it_reads_files_saved_in_cp1252(self):
        # old Windows Notepad does not save in UTF-8
        tmp = tempfile.mkdtemp()
        try:
            path = os.path.join(tmp, "Options.txt")
            with open(path, "w", encoding="cp1252") as f:
                f.write("MONTH = Añojo\n")
            self.assertEqual(R.opt(R.read_options(path), "MONTH"), "Añojo")
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class MistypedValues(unittest.TestCase):
    """Each one has to give a readable sentence, not a raw exception."""

    def test_coverage(self):
        self.assertIsNone(R._option_coverage("AUTOMATIC", "x"))
        self.assertIsNone(R._option_coverage("AUTOMÁTICO", "x"))
        self.assertEqual(R._option_coverage("3", "x"), 3)
        with self.assertRaises(R.OptionError) as e:
            R._option_coverage("four", "DOCTORS ON WEEKDAYS")
        self.assertIn("can only be 2, 3 or AUTOMATIC", str(e.exception))

    def test_day_list(self):
        self.assertEqual(R._option_day_list("1, 5;9 12", 31, "x"), [1, 5, 9, 12])
        self.assertEqual(R._option_day_list("", 31, "x"), [])
        with self.assertRaises(R.OptionError):
            R._option_day_list("40", 31, "HOLIDAYS THIS MONTH")
        with self.assertRaises(R.OptionError):
            R._option_day_list("monday", 31, "HOLIDAYS THIS MONTH")

    def test_holidays_in_other_months(self):
        sheets = ["Julio 26 ", "Agosto"]      # mind the trailing space, it is real
        self.assertEqual(R._option_other_holidays("julio 26: 31, 25", sheets),
                         {"Julio 26 ": [25, 31]})
        with self.assertRaises(R.OptionError) as e:
            R._option_other_holidays("March: 1", sheets)
        self.assertIn("does not exist in this workbook", str(e.exception))
        with self.assertRaises(R.OptionError) as e:
            R._option_other_holidays("Julio 26", sheets)
        self.assertIn("is written", str(e.exception))


class TheOutputFileName(unittest.TestCase):

    def test_it_appends_the_month(self):
        self.assertEqual(R.output_name("Provisional.xlsx", "Agosto"),
                         "Provisional - AGOSTO.xlsx")

    def test_it_does_not_chain_suffixes_when_touching_up(self):
        # when touching up, the input workbook IS last time's output
        self.assertEqual(R.output_name("Provisional - AGOSTO.xlsx", "Agosto"),
                         "Provisional - AGOSTO.xlsx")
        self.assertEqual(
            R.output_name("Provisional - AGOSTO - AGOSTO.xlsx", "Agosto"),
            "Provisional - AGOSTO.xlsx")

    def test_the_month_is_normalised(self):
        self.assertEqual(R.output_name("x.xlsx", "  julio  26 "),
                         "x - JULIO 26.xlsx")


class TheWholeProgram(unittest.TestCase):
    """rota.py launched as a process, against the sample workbook."""

    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp()
        cls.excel = os.path.join(cls.tmp, "Provisional.xlsx")
        shutil.copy2(os.path.join(common.ROOT, "Provisional.xlsx"), cls.excel)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def run_it(self, options, *extra, **kw):
        path = write_options(options, self.tmp, kw.get("name", "Options.txt"))
        p = subprocess.run(
            [sys.executable, os.path.join(common.ROOT, "rota.py"),
             "--options", path, "--excel", self.excel,
             "--iter", "5000", "--restarts", "1"] + list(extra),
            cwd=common.ROOT, capture_output=True, text=True,
            encoding="utf-8", errors="replace")
        return p.returncode, p.stdout

    def test_a_normal_month_finishes_with_code_0(self):
        code, out = self.run_it("MONTH = Agosto\nDRY RUN = YES\n")
        self.assertEqual(code, 0, out[-2000:])
        self.assertIn("OK  1. colours respected", out)
        self.assertIn("DRY RUN", out)

    def test_an_options_file_in_spanish_still_works(self):
        code, out = self.run_it("MES = Agosto\nPROBAR SIN GUARDAR = SÍ\n")
        self.assertEqual(code, 0, out[-2000:])
        self.assertIn("READING SHEET 'Agosto'", out)
        self.assertIn("DRY RUN", out)

    def test_dry_run_creates_no_workbook(self):
        before = set(os.listdir(self.tmp))
        self.run_it("MONTH = Agosto\nDRY RUN = YES\n")
        new = set(os.listdir(self.tmp)) - before
        self.assertFalse([n for n in new if n.endswith(".xlsx")], new)

    def test_a_sheet_that_does_not_exist_lists_the_ones_that_do(self):
        code, out = self.run_it("MONTH = February\n")
        self.assertEqual(code, 1)
        self.assertIn("There is no sheet called 'February'", out)
        self.assertIn("'Agosto'", out)

    def test_without_a_month_it_does_not_guess(self):
        code, out = self.run_it("# no MONTH\n")
        self.assertEqual(code, 1)
        self.assertIn("You have not told me which month", out)

    def test_a_mistyped_option_is_explained(self):
        code, out = self.run_it("MONTH = Agosto\nQUALITY = TURBO\n")
        self.assertEqual(code, 1)
        self.assertIn("QUALITY can only be", out)
        self.assertIn("Fix the options file", out)

    def test_the_command_line_overrides_the_file(self):
        code, out = self.run_it("MONTH = Junio 26\nDRY RUN = YES\n",
                                "--sheet", "Agosto")
        self.assertEqual(code, 0, out[-2000:])
        self.assertIn("READING SHEET 'Agosto'", out)

    def test_it_writes_the_new_workbook_and_the_report(self):
        code, out = self.run_it("MONTH = Agosto\n")
        self.assertEqual(code, 0, out[-2000:])
        self.assertTrue(os.path.exists(
            os.path.join(self.tmp, "Provisional - AGOSTO.xlsx")), out[-2000:])
        self.assertTrue(os.path.exists(
            os.path.join(self.tmp, "Report Agosto.txt")))

    def test_the_input_workbook_is_left_alone(self):
        def contents():
            with open(self.excel, "rb") as f:
                return f.read()
        before = contents()
        self.run_it("MONTH = Agosto\n")
        self.assertEqual(contents(), before)


if __name__ == "__main__":
    unittest.main()
