# Automated checks

This generator writes rotas that get signed off and published. A bug here does
not produce an error on screen: it produces a rota **that looks correct** and
that somebody publishes. So these checks concentrate on what can break silently,
not on pushing a coverage percentage up.

200 checks, about a minute, standard library only.

---

## How to run them

```bash
python tests/run.py                      # everything, with per-test detail
python tests/run.py -q                   # summary only
python tests/run.py reading rules        # just those two files
```

And, if you prefer the standard tool, it is an ordinary `unittest` package:

```bash
python -m unittest discover -s tests
python -m unittest discover -s tests -k touchup      # filter by name
python -m unittest tests.test_rules -v               # from the root, with -t .
```

Nothing else needs installing: only the standard library and `openpyxl`, which
is already the program's single requirement. `pytest` is deliberately not used,
so that whoever maintains this does not have to install anything they did not
already have.

---

## What the output should look like

With everything passing:

```
======================================================================
 ON-CALL ROTA GENERATOR -- CHECKS
======================================================================
test_a_normal_month ... ok
test_in_touchup_mode_it_counts_the_changes_right ... ok
...
test_a_true_in_the_quota_column_is_not_a_shift ... ok

----------------------------------------------------------------------
Ran 115 tests in 30.3s

OK
======================================================================
 115 checks, all correct  (30.3 s)
======================================================================
```

The only thing you need to look at is the last line, and the exit code: **0** if
all is well, **1** if anything fails. It works as-is in a git hook or in CI.

When something fails, each failure says what it expected and what came out. This
one, for example, is what one of the fixed bugs actually looked like (reproduced
by running the suite against the older code):

```
======================================================================
FAIL: test_the_history_warning_survives_rebuilding_the_problem
Before: `Problem` looked hist and histT up by key, and they are
----------------------------------------------------------------------
AssertionError: Lists differ: ['I cannot find any history for Doctor 02, ...'] != []

First list contains 1 additional elements.
======================================================================
 8 of 11 checks FAILED  (5.5 s)
```

The line under the test name is the first line of its docstring: in
`test_regressions.py` that is **the symptom of the original bug**, so a red test
there already tells you what it is without opening the file.

**No check writes into the project folder.** The test workbooks are built in
memory and, when they have to be saved, they go to a temporary directory that is
deleted afterwards. `Provisional.xlsx` is copied before anything touches it, and
there is a test that checks exactly that. The tests that need a real, filled-in
month use the frozen copy in `fixtures/` instead, because the sample workbook is
the user's to edit.

---

## What is here

| File | Checks | Capability covered |
|---|---:|---|
| `test_reading.py` | 43 | Reading the workbook: grid, doctors, colours, holidays, the `Should` row, the *SO FAR* table |
| `test_packing.py` | 14 | Fitting one doctor's days, and spotting impossible months |
| `test_search.py` | 13 | The simulated annealing and its incremental counters |
| `test_rules.py` | 22 | The five hard constraints and the independent auditor |
| `test_options.py` | 24 | `Options.txt`, the command line and the whole program |
| `test_regressions.py` | 26 | One test per bug already fixed, so it cannot come back |
| `test_web.py` | 57 | The web page's side: a month with no workbook, messages that make sense without one, changing a finished rota, the fair share, earlier months, saving and opening files, and that everything it says is in Spanish too. The page itself (HTML and JavaScript) is not covered, only that its fixed text has its Spanish |
| `common.py` | — | The test-sheet factory and the shared helpers |
| `fixtures/` | — | Frozen workbooks: `touchup_agosto.xlsx` is the sample `Agosto` with 2 vetoes and 7 agreed shifts |
| `run.py` | — | The runner |

---

## 1. `test_reading.py` — reading the workbook

The workbook **is** the program's interface. Everything it knows comes from
where the day numbers are, what colour each cell is, and what colour the text of
each `1` is. If this is read wrong, nothing else matters.

- **The grid locates itself**: the row of day numbers, the names column to its
  left and the quota column before that, or wherever a column titled TURNOS,
  NÚMERO or PREFERENCIA(S) is, before the names or after the days. A sheet that is not a month (a cover
  page, a summary) is rejected, and the history skips it instead of blowing up.
- **The doctors**: the list stops at the first totals row (`TOTAL GUARDIAS MES`
  too, not just `TOTAL`), two rows with the same name are a hard error — the
  name is what links to earlier months — and an empty quota produces a warning,
  not a silent zero.
- **The colours**: Excel stores fills in three different ways (direct RGB, theme
  colour with a tint, index into the old palette) and all three are resolved.
  Green = preference (does not forbid) and any other colour = cannot.
- **That `verify.py` reads the colours identically.** Both files resolve colours
  with their own separate code on purpose; if they disagreed, the audit would be
  worthless. This test is what ties the two together.
- **The font colour of the `1`s**: green = agreed shift (untouchable), red =
  veto, black = the program put it there. And red text on something that is
  **not** a `1` is not a veto: it is listed as an oddity.
- **Holidays and weekdays**: holiday = red cell in the letter row, pre-holiday =
  the eve (and two holidays in a row are not each other's eve). Without a letter
  row the month comes from the sheet name — in Spanish or English — and if there
  are too many columns for that month it says so.
- **The `Should` row**: its numbers override `Options.txt`, and the program warns
  that they are doing so. Spelled either `Debería` or `Should`. An empty cell
  leaves the day to `Options.txt`; anything but a whole number stops the run.
- **The *SO FAR* table** of a sheet used on its own (or of a workbook's first
  month): the history is *SO FAR* minus *THIS MONTH*, so computing the month
  again does not count it twice. Without a *THIS MONTH* table, *SO FAR* is the
  totals before the month and is left as it is. A copied sheet whose
  *THIS MONTH* does not match the `1`s stops the run, and only the first
  month's table is read.

## 2. `test_packing.py` — one doctor's days

Before squaring up the month, the program has to know how to place one person's
shifts: their free days, the `1`s already written for them, and the minimum gap.
It is a dynamic program (`_max_table`), and here it is checked **against brute
force** over 300 random cases: slow, but beyond argument.

Of each concrete rota it demands the exact quota, that it uses only free days,
that it includes the hand-written `1`s and that it respects the gap; and that
when nothing fits it returns `None` rather than a bad rota.

The rest of the file is the **"this month has no solution"** detections, which
are what stop the program searching in vain and then suggesting the one thing
that does not help (changing `VARIANT` or `QUALITY`):

| Detected | The test's example |
|---|---|
| Somebody with more shifts than fit | quota 20 in 30 days |
| Somebody with too much colour | 6 shifts and 5 free days |
| Quotas that do not add up to the coverage | 12 shifts for a month that needs 69 |
| More hand-written `1`s on a day than the maximum | four on the same day |
| Two hand-written `1`s too close together | days 7 and 8 |
| A day **forced** to hold more doctors than fit | four doctors whose every rota goes through day 1 |
| A negative quota | explained instead of blowing up |

The `about_gap` flag is checked too: if loosening the gap could fix the problem
it has to be retried, and if not, not.

## 3. `test_search.py` — the annealing

**The most important check in the whole suite is here.** The annealer maintains
seven counters on the fly (`A`, `B`, `tot`, `pen`, `greens`, `tight`, `changes`)
instead of recomputing the objective function on every one of its millions of
moves. If one of them drifts out of step, no error is raised: the rota comes out
valid and looking fine, but the search has been optimising the wrong number and
the result is worse than it claims to be.

`IncrementalBookkeeping` makes thousands of random moves and every 250 compares
all seven counters and the total cost against a from-scratch recomputation. It
does this in four scenarios, because two of the counters only exist in specific
situations: `changes` only when touching up, and `tight` only with the gap
relaxed.

The rest of the file is properties of the result:

- Coverage comes out within what was asked for, and weekends and holidays get 3
  doctors.
- **The same seed gives the same rota** (this is what makes `VARIANT`
  reproducible) and different seeds give different rotas.
- If there is no solution it returns `None`, not a bad rota.
- Greens carry weight: with a high `GREEN_BONUS`, more shifts land on green cells
  than with the bonus at zero.
- Weekends are shared out (24 shifts among 12 doctors, and nobody takes two more
  than anybody else).
- **Relaxing the gap is not a free-for-all.** With a gap of 2, a month that does
  not need tight pairs has to come out with **zero**; and in a month where one
  person has no way out, the five tight pairs are theirs and nobody else's.

## 4. `test_rules.py` — the five hard constraints

They are the program's promise: if any of them fails, nothing is written.

1. Nobody works on a coloured cell.
2. Between 2 and 3 doctors each day.
3. Everybody does exactly the shifts they are due.
4. The hand-written `1`s are still where they were.
5. Nobody repeats within 3 days, **counting the end of the previous month**.

But a checker that always says yes checks nothing. So half of the file **breaks
the rota on purpose** — adds a shift on a painted cell, empties a day, removes a
hand-written `1`, puts two shifts back to back — and demands that it be caught,
both by `verify()` (inside the generator) and by `verify.py` (the independent
auditor, re-reading the saved file, with its own code and its own exit codes: 0
correct, 1 failures, 2 could not even read it).

The last class is the link between months: a shift on 31 May blocks 1 and 2
June; the generated rota respects it; last month's history counts towards the
share; and the **deliberate exception** to rule 5 — a hand-written `1` that
clashes with last month is respected, but announced as a tight shift rather than
swallowed in silence.

## 5. `test_options.py` — `Options.txt` and the command line

`Options.txt` is edited by people who do not touch code, in Notepad. So:

- `MAXIMUM` and `MÁXIMA`, `YES` and `SÍ`, `=` and `:` all work.
- A lone `#` mid-line opens a comment; one stuck to the text does not, so a file
  called `Rota #2.xlsx` can be written as it is.
- Files that old Notepad saved in `cp1252` are read too.
- Every mistyped value produces **a readable sentence** saying what can go there,
  not a Python traceback.
- **The old Spanish keys and values still work**, because the department has an
  `Opciones.txt` with `MES`, `CALIDAD`, `VARIANTE` and the rest in it. There is a
  test for the whole file in Spanish, end to end.
- The output file name does not chain suffixes when touching up
  (`Provisional - AGOSTO - AGOSTO.xlsx` was a real bug).

The last class launches `rota.py` **as a separate process**, against a copy of
`Provisional.xlsx`, and checks the real behaviour: exit code 0 on a normal
month, exit code 1 with a useful message if the sheet does not exist or `MONTH`
is missing, `DRY RUN` creating no workbook, the command line overriding the
file, the new workbook and the report both being written, and **the input
workbook being left alone** (compared byte for byte).

## 6. `test_regressions.py` — bugs that already happened

One test per bug found, with the symptom in the docstring. If one of these goes
red, it is not a fussy test complaining: it is that bug again.

| Test | What used to happen |
|---|---|
| `test_recomputing_from_scratch_turns_off_touchup_mode` | A single `1` in red turned on touch-up mode even with `KEEP EXISTING ONES = NO`. The program announced "the whole month is recomputed" and left the rota unchanged |
| `test_but_the_veto_still_blocks_that_day` | What must survive from the red `1` is its useful half, recompute or not |
| `test_a_fixed_gap_is_respected_when_touching_up` | `MINIMUM GAP = 3` in `Options.txt` was announced on screen and then ignored: the branch that inherits the gap only looked at the command-line argument |
| `test_the_report_does_not_blame_the_month_for_an_inherited_gap` | The report said "this month had no solution with a gap of 3 days" even when the gap came from the starting rota |
| `test_the_history_warning_survives_rebuilding_the_problem` | `hist` and `histT` are `defaultdict`s: looking them up created the entries, so the "this doctor appears in no earlier month" warning vanished the second time a `Problem` was built |
| `test_the_touchup_summary_is_not_printed_twice` | It came out duplicated on screen |
| `test_a_true_in_the_quota_column_is_not_a_shift` | `isinstance(True, int)` is true in Python: a cell holding `TRUE` read as a quota of 1 |
| `test_a_negative_quota_is_explained` | It ended up as "I cannot fit in the shifts of X", which does not say what the problem is |
| `test_the_smallest_gap_includes_the_month_boundary` | `verify.py` advertised the smallest gap as the way to see which gap a rota was generated at, but only looked inside the month |
| `test_the_touchup_tests_do_not_depend_on_the_sample_workbook` | Two touch-up tests used the sample `Provisional.xlsx` at the root; when its `Agosto` sheet was emptied by hand they failed with no code changed. They now use `fixtures/touchup_agosto.xlsx` |
| `test_a_surname_that_starts_like_a_totals_label_is_a_doctor` | `Sumner, John` starts with `sum`, so both `rota.py` and `verify.py` ended the doctor list there: 1 doctor read out of 12, silently |
| `test_a_broken_earlier_month_stops_the_program` | An earlier month that failed to read (a repeated name) was skipped as if it were a cover page: out of the history, and the gap linked to the month before it |
| `test_letters_that_contradict_the_month_are_refused` | A sheet copied from last month with the letters unchanged was believed: every weekend on the wrong days |
| `test_the_total_row_is_filled_whatever_its_exact_label` | The per-day totals were only written under an exact `TOTAL GUARDIA` / `TOTAL SHIFTS`, and over any `=SUM()` formulas there |
| `test_the_last_day_can_be_made_a_pre_holiday_from_options_txt` | The last day before a 1-January-style holiday could only be made a pre-holiday by editing the code |
| `test_a_day_that_asks_for_four_gets_four` | The `Should` row was squeezed into 2–3: a day that asked for 4 got 3 without a word, and `verify.py` passed it |
| `test_the_screen_and_the_report_say_so` | With a 4 in the `Should` row, `OK 2` still said 2–3 every day and the report only counted days of 2 and of 3 |
| `test_a_this_month_table_in_the_letter_row_is_found` | Only the day-number row was searched for table headers: `Julio 26`'s *HASTA AHORA* was taken as *THIS MONTH*, and computing that month would have overwritten it |

---

## The test month

Almost everything comes from `common.book()`, which builds in memory a sheet with
the same shape as the real workbook:

- **June 2026** (sheet `Junio 26`): 30 days starting on a Monday, with the
  letter row `L M X J V S D`. The letters always follow the real calendar of
  the month in the sheet name, because `rota.py` refuses a letter row that
  contradicts it.
- **12 doctors** (`Doctor 01` … `Doctor 12`) on **6 shifts** each: 72 in total,
  which fit easily inside the 2-3 a day coverage.
- Column A = quota, column B = name, column C = day 1.

You paint whatever you need on it by passing lists of *(doctor index, day)*
pairs:

```python
from common import book, problem, solve

wb = book(holidays=[6],                # red in the letter row
          greens=[(0, 3)],             # Doctor 01 would prefer day 3
          blocked=[(2, 10)],           # Doctor 03 cannot do the 10th
          ones=[(5, 2)],               # a 1 in black
          agreed=[(1, 7)],             # a 1 in green: untouchable
          vetoes=[(4, 12)])            # a 1 in red: cannot any more
h, pr = problem(wb)
days = solve(pr)                       # already checks the five rules
```

To test the link between sheets, build last month first and pass the same
workbook to the month itself: `wb = book(sheet="Mayo 26", n_days=31)` and then
`book(sheet="Junio 26", wb=wb)`.

The other helpers in `common.py`:

| Function | What for |
|---|---|
| `problem(wb, sheet, earlier, **kw)` | `(Sheet, Problem)` built, with history |
| `solve(pr)` | The rota; fails if it does not come out or breaks a rule |
| `saved(wb)` | Saves the workbook to a temp file and deletes it on the way out |
| `audit(path, sheet, gap)` | Runs `verify.py` and returns `(exit code, text)` |
| `quiet()` | Swallows what is printed and gives it back |
| `settings_restored()` | Puts the module-level settings back as they were |

That last one is needed because `rota.py` keeps its settings in module-level
variables and `main()` changes them while reading `Options.txt`. A test that
touches them has to put them back or it contaminates the ones that follow.

---

## Adding a check

It goes in the file for whichever capability it belongs to, or in
`test_regressions.py` if it is a specific bug. Plain `unittest`:

```python
class WhateverItIs(unittest.TestCase):
    def test_what_has_to_happen(self):
        """If it is a regression: what used to happen."""
        h, pr = common.problem(book(blocked=[(0, 5)]))
        self.assertNotIn(5, common.solve(pr)[0])
```

Two habits worth keeping:

1. **The test name says what has to happen**, not which function it calls.
   `test_weekends_and_holidays_come_out_with_three`, not `test_coverage_2`.
2. **A regression test is written while it still fails.** If you have not seen
   it red, there is no proof it checks anything.

---

## What they do NOT cover

Worth knowing before trusting a green OK:

- **How good the rota is.** The hard constraints are checked and fairness is
  checked to be moving in the right direction, but *how good* a rota is is a
  human judgement. The program produces a draft; somebody reads it and signs it
  off.
- **The `.bat`.** `GENERATE ROTA.bat` finds Python, installs it if needed and
  installs `openpyxl`. That has to be tested by hand on a Windows machine
  without Python.
- **Real Excel.** Reading and writing go through `openpyxl`; nothing checks
  automatically that the file looks right when opened in Excel itself.
- **Very large months.** The test month has 12 doctors and 30 days. The
  production one has 27 and 31, and that one does go through the suite in
  `test_options.TheWholeProgram`, but only with few iterations.
