#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Runs every check:

    python tests/run.py                   # everything
    python tests/run.py reading rules     # only those files
    python tests/run.py -q                # without the per-test detail

Equivalent to `python -m unittest discover -s tests`, but it puts the Windows
console into UTF-8 (the sample workbook has accented names) and sums up at the
end in one line.
"""
import os
import sys
import time
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

# The Windows console starts in an old code page that does not understand
# accents; the rest of the project does the same.
try:
    if sys.platform == "win32":
        import ctypes
        ctypes.windll.kernel32.SetConsoleOutputCP(65001)
except Exception:
    pass
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


def main(argv):
    detail = "-q" not in argv
    names = [a for a in argv if not a.startswith("-")]

    loader = unittest.TestLoader()
    if names:
        suite = unittest.TestSuite()
        for n in names:
            module = n if n.startswith("test_") else "test_" + n
            module = module[:-3] if module.endswith(".py") else module
            suite.addTests(loader.loadTestsFromName(module))
    else:
        suite = loader.discover(HERE, pattern="test_*.py", top_level_dir=HERE)

    print("=" * 70)
    print(" ON-CALL ROTA GENERATOR -- CHECKS")
    print("=" * 70)
    t0 = time.perf_counter()
    result = unittest.TextTestRunner(verbosity=2 if detail else 1,
                                     stream=sys.stdout).run(suite)
    seconds = time.perf_counter() - t0

    print("=" * 70)
    failed = len(result.failures) + len(result.errors)
    if failed:
        print(" %d of %d checks FAILED  (%.1f s)"
              % (failed, result.testsRun, seconds))
        print(" Each failure says above what it expected and what came out.")
    else:
        print(" %d checks, all correct  (%.1f s)" % (result.testsRun, seconds))
    print("=" * 70)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
