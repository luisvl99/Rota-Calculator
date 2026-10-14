# Hospital on-call rota generator

Fills in a monthly on-call rota for a hospital department, straight into the
Excel sheet the department already uses. You colour in the cells, say how many
shifts each person owes, double-click a `.bat`, and ten seconds later you have a
rota that satisfies every hard rule and spreads the weekends, Thursdays, Fridays
and public holidays fairly across the year.

It is a real tool, in real use, for a rota of ~27 doctors over ~31 days.

> **Language:** the code, the messages and the documentation are in English. The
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

The design decision that makes it usable is that **the spreadsheet is the
interface**. There is no database, no web app, no new thing to learn. The
department keeps the workbook it already has; the program reads the colours out
of it and writes the `1`s back in.

## Requirements

- Python 3.8+
- `openpyxl` (the only dependency)

On Windows, `GENERATE ROTA.bat` finds Python, offers to install it if it is
missing (per-user, no admin rights), installs `openpyxl`, and runs the thing.
Nothing else needed.

```bash
pip install openpyxl
python rota.py                        # options come from Options.txt
python rota.py --sheet Septiembre --dry-run
python verify.py "Provisional - AGOSTO.xlsx" Agosto
python tests/run.py                   # the test suite
```

## How the spreadsheet has to look

This is the actual API. Nothing is hard-coded — the layout is detected.

| What | Where |
|---|---|
| Day numbers | A row of `1, 2, 3, …` (28+ consecutive cells) |
| Weekday letters | `L M X J V S D` in the row above the numbers (optional; otherwise derived from the sheet name) |
| Names | The column immediately left of day 1 |
| Shifts owed | The column left of the names |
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
2. Between 2 and 3 doctors every day.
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
$ python verify.py "Provisional - AGOSTO.xlsx" Agosto 2
Independent check of 'Agosto'  (27 doctors, 31 days)
  gap demanded    : 2 day(s)   <-- RELAXED, the normal is 3
  smallest gap    : 2 day(s) between two shifts of the same person
  shifts assigned : 83
  doctors per day : 21 days with 3, 10 days with 2
  on a green cell : 20 of 89 green cells
  previous month  : Julio 26

  ALL CORRECT: colours, 2-3 doctors/day, quotas and a gap of 2 day(s).
```

## Tests

109 checks, about 30 seconds, standard library only — no pytest.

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
