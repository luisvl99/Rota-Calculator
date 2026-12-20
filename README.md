# Hospital on-call rota generator

[![tests](https://github.com/luisvl99/Rota-Calculator/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/luisvl99/Rota-Calculator/actions/workflows/tests.yml)
[![license: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![python: 3.8+](https://img.shields.io/badge/python-3.8%2B-blue.svg)](#requirements)

**[Open it in your browser](https://luisvl99.github.io/Rota-Calculator/)**: free,
nothing to install, no Excel needed. Type the names, paint the days each person
can't work, and press *Make rota*. What you type stays on your computer. In
English and Spanish (*en inglés y en español*).

![The web page with a finished month: ten people, the days they cannot work in grey, a holiday in red and the shifts in blue](docs/web-page.png)

It shares out the weekends and holidays fairly, counting earlier months, and
tells you why when a month has no solution. If somebody drops out of a finished
rota, it moves as few shifts as possible. It opens and saves Excel files too.

## Or in the Excel workbook you already have

Fills in a monthly on-call rota for a hospital department, straight into the
Excel sheet the department already uses. You colour in the cells, say how many
shifts each person owes, double-click a `.bat`, and ten seconds later you have a
rota that satisfies every hard rule and spreads the weekends, Thursdays, Fridays
and public holidays fairly across the year.

It is a real tool, in real use, for a rota of ~27 doctors over ~31 days.

**Download for Windows, no coding needed:**
[Rota-Calculator.zip](https://github.com/luisvl99/Rota-Calculator/releases/latest/download/Rota-Calculator.zip)
from the [latest release](https://github.com/luisvl99/Rota-Calculator/releases/latest).
Unzip it and open `START HERE.txt`.

## Quick start in 60 seconds

```bash
git clone https://github.com/luisvl99/Rota-Calculator.git
cd Rota-Calculator/examples/01-basic
pip install openpyxl
python ../../rota.py
```

That reads `Rota.xlsx` and `Options.txt` in that folder and writes
`Rota - NOVEMBER 26.xlsx` next to them (the folder already holds the same rota
as `Rota - NOVEMBER 26 (expected).xlsx`, to compare with). You start from this:

![Before: ten names, the shifts each one owes, and the days they cannot work painted in](examples/01-basic/before.png)

and get this: every person on exactly the shifts they owe, never on a painted
day, 2–3 people every day, nobody twice within 3 days, and weekends spread
fairly.

![After: the same sheet with the 1s written in and a TOTAL SHIFTS row](examples/01-basic/after.png)

On Windows you can skip the command line: `GENERATE ROTA.bat`, at the top of
the repository, offers to install Python if it is missing, installs `openpyxl`
and runs the workbook named in the `Options.txt` next to it.

### What the colours mean

You paint the workbook, and the program reads the colours:

![Colour legend: red holiday, painted absences, green wishes, plain, green, red and blue 1s](examples/legend.png)

### It remembers earlier months

Keep one sheet per month in the same workbook, in order. Every sheet to the left
of the month being made is read as history, so fairness is kept **over the whole
year**, not month by month. Whoever got fewer weekends, Thursdays, Fridays or
public holidays before gets more now, in proportion to the shifts they owe.

In [example 04](examples/04-history), three people could not work any weekend in
October. Made on its own, November shares its weekends evenly and they stay
behind. Made by `rota.py` with October before it, November pays them back:

![Two bar charts of weekend shifts per person over October and November: made on its own, three people end far short of their fair share; made by rota.py, the totals end next to it](examples/04-history/fairness.png)

The 3-day gap crosses months too: a shift on October 30 rules out November 1.

**Only have this month's sheet?** Fill in its *SO FAR* (`HASTA AHORA`) table
with what each person has done up to now, and the program starts from those
numbers. A *THIS MONTH* (`ESTE MES`) table next to it is optional; if there is
one, leave it empty. Running the month again does not count it twice. See
[The history](DOCUMENTATION.md#the-history).

### Four examples to read next

| Example | Shows |
|---|---|
| [01-basic](examples/01-basic) | A plain month: quotas, names, absences. |
| [02-holidays-and-preferences](examples/02-holidays-and-preferences) | A red holiday, green wishes and one agreed shift. |
| [03-touch-up](examples/03-touch-up) | A published rota where one person drops out: the fewest changes that fix it. |
| [04-history](examples/04-history) | Two months in one workbook: November makes up for October's weekends, and the gap crosses the month boundary. |

Each folder has the input, the options, the output, the report and a README
saying what to look at. All the names are made up. Every example and picture is
rebuilt by `python examples/build_examples.py`, never edited by hand, and CI
fails if a rebuild would change any of them.

### What happens when you run it

The numbers match the steps `rota.py` prints on screen.

```mermaid
flowchart TD
    O["0) Options.txt<br/>which sheet, which file, coverage, quality"] --> H
    X[("Workbook .xlsx<br/>one sheet per month")] --> H
    H["1) History<br/>earlier sheets: running totals per person,<br/>last month's final shifts"] --> S
    S["2) Read the month's sheet<br/>quotas, colours, holidays, 1s already there"] --> C
    C{"Checks<br/>can a rota exist at all?"} -- "no: says why,<br/>writes nothing" --> F(["stop"])
    C -- yes --> Q["3) Search<br/>simulated annealing; the 3-day gap drops<br/>to 2, then 1, only if the month needs it"]
    Q --> V{"4) Verify<br/>the 5 hard rules, one by one"}
    V -- "any failure:<br/>writes nothing" --> F
    V -- "all OK" --> W["5) Write<br/>a new workbook + the report .txt"]
    W --> A["verify.py<br/>independent audit, shares no code"]
```

> **Language:** the web page is in English and Spanish. The code, the messages of
> the Excel version and the documentation are in English. The
> workbook it reads belongs to a Spanish hospital, so Spanish month names,
> weekday letters, row labels and option keys are all still understood — see
> *A note on language* in [DOCUMENTATION.md](DOCUMENTATION.md). `START HERE.txt`
> is the three-step guide for people who do not touch code.

---

## Why it exists

Building this by hand takes an afternoon and still comes out lopsided: someone
ends up with three weekends in a row, someone else with none since March. The
constraints interact — a single "I can't do the 14th" can cascade through half
the month — and a spreadsheet cannot tell you whether a solution exists at all.

The design decision that made it usable in the department it was written for is
that **the spreadsheet is the interface**. There is no database and no new thing
to learn. The department keeps the workbook it already has; the program reads
the colours out of it and writes the `1`s back in. The web page came later, for
everybody who has no such workbook, and runs the same program.

## Requirements

The [web page](https://luisvl99.github.io/Rota-Calculator/) only needs an
up-to-date browser on a computer (tried in Chrome and Edge). For the Excel
version:

- Python 3.8+
- `openpyxl` (the only dependency)
- `matplotlib`, only to redraw the examples and the pictures in this README:
  `pip install -r examples/requirements.txt`, then
  `python examples/build_examples.py` (which uses `tools/render_sheet.py` and
  `tools/draw_history.py`). The versions are pinned so the pictures come out
  byte for byte the same on every machine.

On Windows, `GENERATE ROTA.bat` finds Python, offers to install it if it is
missing (per-user, no admin rights), installs `openpyxl`, and runs the thing.
Nothing else needed.

```bash
pip install openpyxl
python rota.py                        # options come from Options.txt
python rota.py --dry-run              # compute and report, write no workbook
python verify.py "examples/01-basic/Rota - NOVEMBER 26 (expected).xlsx" "November 26"
python tests/run.py                   # the test suite
```

## How the spreadsheet has to look

This is the actual API. Nothing is hard-coded — the layout is detected.

| What | Where |
|---|---|
| Day numbers | A row of `1, 2, 3, …` (28+ consecutive cells) |
| Weekday letters | `L M X J V S D` (or `Mo Tu We Th Fr Sa Su`, as in the examples) in the row above the numbers (optional; otherwise derived from the sheet name) |
| Names | The column immediately left of day 1 |
| Shifts owed | The column left of the names, or one titled `Turnos`, `Número` or `Preferencias` before the names or after the last day |
| Cannot work | Cell filled **any colour except green** |
| Would like to work | Cell filled **green** — a preference, never a guarantee |
| Public holiday | The day's cell in the weekday-letter row filled **red**. The day before becomes a pre-holiday automatically |
| Agreed shift | A `1` written by hand in **green font** — never moved, ever |
| Can no longer do it | An existing `1` recoloured to **red font** — triggers minimal-change touch-up mode |

One sheet per month, in chronological order. Everything before the target sheet
is read as history, so the fairness accounting chains across the year by itself.

## What it guarantees

Checked one by one on the finished rota. If any fails, nothing is written:

1. No shift on a cell the person coloured (green ones are fine).
2. Between 2 and 3 doctors every day, or exactly the number in the sheet's
   "Debería" / "Should" row for the days it fills in.
3. Everyone does exactly the number of shifts they owe.
4. Hand-written `1`s stay where they are.
5. Nobody repeats within 3 days, **counting the end of the previous month**.

Rule 5 is the only one that can bend: if the month has no solution at all, it
drops to 2 days and then to 1, says so loudly, and uses the fewest tight pairs
it can — each one costs 200 against a fairness term that moves between 25 and
60, so it only squeezes where it genuinely has to.

And it tries, without promising:

- To balance weekends, Thursdays, Fridays and holidays **in proportion** to how
  many shifts each person does, using the running total for the year.
- To give people their green days.

## The independent verifier

`verify.py` re-reads a finished workbook from scratch and checks every hard rule.
It deliberately **shares no code** with the generator — it resolves the Excel
colours, locates the grid and counts the shifts with its own implementation. If
it imported the generator's functions it would inherit the same assumptions and
stop being a second opinion.

That matters more than usual here, because of the disclosure below.

```
$ python verify.py "examples/02-holidays-and-preferences/Rota - DECEMBER 26 (expected).xlsx" "December 26"
Independent check of 'December 26'  (10 doctors, 31 days)
  gap demanded    : 3 day(s)
  smallest gap    : 3 day(s) between two shifts of the same person
  shifts assigned : 75
  doctors per day : 13 days with 3, 18 days with 2
  on a green cell : 4 of 8 green cells
  previous month  : none

  ALL CORRECT: colours, 2-3 doctors/day, quotas and a gap of 3 day(s).
```

Pass a third argument to audit a month generated with the gap relaxed:
`python verify.py <workbook> <sheet> 2`.

## Tests

Over a hundred checks, about a minute, standard library only — no pytest. CI
runs them on Windows and Linux, with Python 3.8 and 3.13, on every push to
`main` and every pull request.

```bash
python tests/run.py
```

They focus on what can break silently: the per-doctor packing DP (checked
against brute force), the annealer's incremental counters (checked against a
from-scratch recomputation), the colour rules, whole months end to end, and one
regression test per bug ever found. [tests/README.md](tests/README.md) explains
what each file covers and what the output should look like.

## How it works, briefly

Simulated annealing in pure Python, no optimisation libraries. Every per-doctor
hard constraint is maintained as an invariant — no move can break one — so the
only thing that can be wrong mid-search is the number of doctors per day, which
is penalised heavily and reaches zero. The fairness term is evaluated in O(6)
per move by expanding the square, which is what makes 1.6 million moves in ten
seconds possible in CPython. [DOCUMENTATION.md](DOCUMENTATION.md) §6 has the
details.

## AI disclosure

**This project was written with extensive AI assistance (Claude).** I specified
the problem and the constraints, reviewed the output, and tested it against real
months before using it. Commits carry an `Assisted-by:` trailer.

I would rather you judged it on the evidence than on the label, so: the five
hard rules are re-checked on the finished rota before anything is written,
`verify.py` audits the result with a separately written implementation, and the
test suite deliberately breaks rotas to prove both of them catch it. The one
time those two disagreed, the verifier was right and the generator had a bug —
which is the entire reason it exists.

## Limitations

- Tuned for one department's shape: 2–3 doctors a day, ~27 people, a 3-day gap.
  Other numbers work, but the soft weights were chosen against this one.
- The test suite does not judge whether a rota is *good*; that is still a human
  reading it. Nor does it cover the `.bat` or how the file looks when actually
  opened in Excel.
- It produces a **draft**. A human reads it, sanity-checks it, and signs it off.
  Do not put a generated rota into service without looking at it.

## License

MIT — see [LICENSE](LICENSE).
