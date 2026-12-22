# On-call rota generator — technical documentation

> If you only want to *use* it, read **`START HERE.txt`**. This document is the
> maintenance one.

## Files

| File | What it is |
|---|---|
| `GENERATE ROTA.bat` | What the user runs. Finds Python, installs it if needed, installs openpyxl and launches the calculation |
| `Options.txt` | Every setting, in plain commented text. Replaces the command line |
| `rota.py` | The program |
| `verify.py` | **Independent** auditor: re-reads a finished workbook, with code written separately, and checks the constraints. For auditing a rota that has been touched up by hand |
| `web/` | The web page: the same solver with no workbook, in the browser. See section 9 |
| `tests/` | 182 automated checks. `python tests/run.py`, and `tests/README.md` explains what each one covers |
| `START HERE.txt` | Three-step guide for people who do not touch code |

> **`verify.py` shares no code with `rota.py` on purpose.** All of its value lies
> in having been written separately: if it imported the generator's functions it
> would inherit the same assumptions and stop being a second opinion. It resolves
> the colours, locates the grid and counts the shifts on its own, however similar
> it looks. If both ever have to be changed, change them separately and on
> purpose.

Everything has to be in the same folder as the workbook (the `tests/` folder
does not: it is only needed for development).

### A note on language

The code, the messages and this document are in English; the web page is in
Spanish too (section 9). The workbook it reads
belongs to a Spanish hospital, so everything that comes *out of* the workbook or
out of `Options.txt` is understood in both languages:

| Read from | Still accepted |
|---|---|
| Sheet names | Spanish and English month names (`MONTHS_ES`, `MONTHS_EN`) |
| Weekday letter row | `L M X J V S D`, plus `MO TU WE TH FR SA SU` |
| Row that closes the doctor list | `TOTAL`, `TOTALES`, `DEBERÍA`, `SUMA`, `SUGERENCIAS`, `SHOULD`, `SUM`, `SUGGESTIONS` (as whole words) |
| The `Should` row | `Debería` or `Should` |
| Title of the quota column | `TURNOS`, `NÚMERO`, `PREFERENCIA(S)`, `SHIFTS` (as whole words: `Nº preferencia` is one, `PREFESTIVOS` is not) |
| Block column headers | `LMX`, `J`, `V`, `S-D`, `PREFESTIVO`, `FESTIVO` and the English forms (`HEADER_ALIASES`) |
| `Options.txt` keys | `MES`/`MONTH`, `CALIDAD`/`QUALITY`, … (`OPTION_ALIASES`) |
| `Options.txt` values | `SÍ`/`YES`, `AUTOMÁTICO`/`AUTOMATIC`, `MÁXIMA`/`MAXIMUM`, … |
| The options file name | `Options.txt`, falling back to `Opciones.txt` |

So the department's existing workbook and its old `Opciones.txt` keep working
untouched. Keys and values are compared with accents stripped, which is why the
internal keys in the code (`"MAXIMA"`, `"AUTOMATICO"`, `"deberia"`…) are
**deliberately written without accents** — accent them and they stop matching.

### From the command line (optional)

`Options.txt` covers normal use. If need be, everything can be forced with
arguments, which take priority over the file:

```bash
python rota.py --sheet "Septiembre" --dry-run
python rota.py --greens 1.2 --iter 1000000 --restarts 8
python rota.py --overwrite            # write over the original, with a backup
python rota.py --from-scratch         # ignore the 1s already there
python rota.py --gap 2                # fix the gap (disables the auto-relaxing)
python verify.py "Provisional.xlsx" Agosto
python verify.py "Provisional - AGOSTO.xlsx" Agosto 2   # audit a relaxed month
python verify.py --help
python tests/run.py                   # the automated checks
```

### The output file name

`output_name()` appends the suffix ` - <MONTH>` to the input workbook:
`Provisional.xlsx` → `Provisional - AGOSTO.xlsx`. If the input workbook
**already carries that suffix** — which is exactly what happens when touching
up, because the user is told to put the generated rota in `EXCEL FILE` — no
second one is chained on: the existing one is stripped and put back. Without
that, the second touch-up came out as `Provisional - AGOSTO - AGOSTO.xlsx` and
the third one worse.

The consequence is that when touching up, the output coincides with the input,
and then the branch of `main()` that makes a **backup with the date and time**
kicks in before writing. The previous touch-up's report is kept too
(`Report Agosto (previous YYYYMMDD-HHMMSS).txt`): the list of changes is the
only thing that has to be communicated to people, so flattening it left no trace
of what had already been announced.

---

## 1. The .bat

It looks for Python in four places, in order: `py -3`, `python`, `python3`, and
the usual "just for me" install paths
(`%LOCALAPPDATA%\Programs\Python\Python3*`).

The detection is **not** done with `where python` or by looking at the exit
code, but by running `python -c "print(42)"` and checking the output is exactly
`42`. That is deliberate: Windows 10/11 ships an *App Execution Alias* called
`python.exe` that is not Python — invoking it opens the Microsoft Store. With
the output check, that decoy rules itself out.

If there is no Python, it asks for confirmation and first tries
`winget install --scope user`; if winget does not exist or fails, it downloads
the official installer from python.org and runs it with
`/quiet InstallAllUsers=0 PrependPath=1`. Neither route needs an administrator.
After installing it does not relaunch the `cmd` session — the new PATH would not
be visible — it searches again instead, including the direct install paths.

The downloaded installer is **checked before it runs**: `Get-AuthenticodeSignature`
has to report the signature as `Valid` and the signing certificate's name has to
be exactly `Python Software Foundation`. Anything else (unsigned, tampered with,
signed by somebody else) is deleted without being run, and the `.bat` tells the
user to install Python by hand or ask IT. A leftover `install-python.exe` from an
earlier attempt is deleted before downloading, so a failed download can never
end up running an old file.

The file is in **CRLF and UTF-8 without BOM**: a BOM at the start of a `.bat`
makes `cmd` fail on the first line. It is plain ASCII now that the text is
English, but `chcp 65001` on line 3 stays, because the workbook's names are not.

### Encodings

It is the boring detail that breaks things on Windows, so it is covered on all
four sides:

- The `.bat` does `chcp 65001`, and `rota.py` also calls
  `SetConsoleOutputCP(65001)` in case somebody launches it from a bare `cmd`.
  Without that, a surname with an accent wrecks the output.
- `Options.txt` is read trying **UTF-8, then cp1252, then latin-1**. Modern
  Notepad saves in UTF-8, but older versions save in ANSI, and you cannot assume
  which one they will use.
- It makes no difference whether they write `MAXIMUM` or `MÁXIMA`, `YES` or
  `SÍ`: keys and values are normalised by stripping accents before comparing.
- `Options.txt`, `START HERE.txt` and the reports are written in UTF-8 **with a
  BOM** and CRLF line endings, which is what Notepad detects unambiguously.

---

## 2. How it reads the workbook

Nothing is hard-coded: the structure detects itself, so that it works the same
in September, October and whatever comes next.

| What | How it finds it |
|---|---|
| Day grid | Looks for the row with consecutive `1, 2, 3, …` (28 or more). The numbers can be text, or dates that show as their day. Chart tabs are not sheets |
| Names | The column immediately left of day 1 |
| Monthly quota | The nearest column titled `TURNOS`, `NÚMERO`, `PREFERENCIA(S)` or `SHIFTS` (in the day-number row or the letter row), first left of the names, then right of the last day (there, not one that also says `TOTAL`, `ESTE MES` or `HASTA AHORA`: those are totals). With no such title, the column left of the names. `verify.py` finds it with its own code, which does not skip the totals |
| Days of the week | The letter row `L M X J V S D` above the numbers, checked against the real date when the sheet name gives the month and year. If the row does not exist (as in Junio), it works them out from the real date |
| Doctors | Rows downwards until the first whose label **begins with the word** `TOTAL`, `DEBERÍA`, `SUMA`, `SUGERENCIAS`, `SHOULD`, `SUM` or `SUGGESTIONS` (tolerates 3 blank rows) |
| Block columns | Reads the headers, in the day-number row or the letter row above it. A title over a table says which is which (`ESTE MES` / `THIS MONTH`, `HASTA AHORA` / `SO FAR`); untitled tables go in column order, *THIS MONTH* first |

The label is compared by its first words, not as a whole: with equality, a row
labelled `TOTAL GUARDIAS MES` did not close the list and slipped in as one more
doctor, quota and all. But they are compared as **whole words**: with a plain
`startswith`, a doctor called `Sumner, John` ended the list (it starts with
`sum`), and so did `Shoulders` or `Totten` — silently, in both `rota.py` and
`verify.py`. `Shoulders` was even taken for the `Should` row.

If the sheet name says the month and year (`Mayo 26`, or `Agosto` with `YEAR =
2026` in `Options.txt`), the **letter row has to agree with the calendar**. A
sheet copied from last month with the letters left as they were would otherwise
put every weekend on the wrong days, and with them the blocks and the weekend
coverage. The program stops and says which day is wrong: *the letter row says
day 1 is a Monday ('L'), but 1 May 2026 is a Friday*.

**The names are the join key** between months, so two rows with the same name in
one sheet are a hard error: they would merge unnoticed and the carry-over from
last month would be lost. And if somebody on the current sheet appears in no
earlier month, a warning comes out — usually they are new, but it is also what
happens when a name is spelled differently on another sheet (an accent, an extra
space).

If the grid starts in **column A** there is nowhere to read the names from, and
without checking, openpyxl blew up with a `Row or column values must be at least
1` that means nothing to anybody. Now it is detected and explained.

On the way out, the row of **per-day totals** gets each day's number of doctors
if its label begins with `TOTAL GUARDIA(S)` or `TOTAL SHIFT(S)`, in any case and
with any words after it (or if the row under the last doctor is empty). A cell
there that already holds a formula (`=SUM(…)`) is left alone: it adds up by
itself, and a number written over it would replace it for good.

### The colours

Excel stores a fill in three different ways — direct RGB, theme colour with a
*tint*, or indexed colour. The script resolves all three to a real RGB (theme
colours with the workbook's own theme: Excel 2007's red is not today's) and then
classifies it **by hue (HSV)**, not by comparing specific codes:

- **Green** (hue 75°–175°) → a preference, they *can* work.
- **White or light grey** (saturation < 2%) → no colour, free. It used to be 12%,
  and Excel's palest blues ("Lighter 80%") passed for white.
- **Any other colour** → blocked.

This is deliberate: the sheets contain **four different greens** (`00FF00`,
`00B050`, `70AD47`, `00843B`, some with tints) and **seven different
pinks/magentas**. Comparing exact codes would have failed; hue does not.

Every run prints **the full list of colours found and what it decided about
each**. That is the safety net: if somebody ever uses an odd colour and it is
classified wrongly, you can see it there.

### Holidays

A **holiday** is a day whose cell in the **letter row** is painted **red**. The
**pre-holiday** is derived on its own: the eve. They can also be written by hand
in `Options.txt`, and then they override what is painted.

Sheets that do not follow that convention — usually old months filled in by hand
— are declared in `Options.txt`, not in the code:

```
HOLIDAYS THIS MONTH      = 15, 25
HOLIDAYS IN OTHER MONTHS = Enero 26: 1, 6; Mayo 26: 1
```

The second one matters for the **history**: the fair share counts by block, and
a shift on a holiday does not count the same as one on a Thursday, so if an
earlier month had an unmarked holiday the running total comes out skewed. The
sheet name is matched ignoring case and extra spaces, because the real workbook
has a tab called `Julio 26 ` with a trailing space nobody can see.

`MANUAL_HOLIDAYS` and `MANUAL_SHEET_DATE` still exist in the code but **start
empty**: they are data about one particular hospital, not about the program, and
having them in there was what stopped this being publishable as it stood.

If day 1 of the next month is a holiday (1 January, 1 May, 1 November…), the
last day of this one is a pre-holiday. The program cannot see it when next
month's sheet does not exist yet, so it is declared in `Options.txt`, by sheet:

```
MONTHS ENDING ON A PRE-HOLIDAY = Diciembre 26; Abril 27
```

It counts both for the month being computed and for the history of earlier
ones, and because it names the sheet it can stay in `Options.txt` from one month
to the next without spilling over. In the code it fills `LAST_DAY_IS_PRE_HOLIDAY`.

For a sheet called just `Agosto` — with no year — and **without** a letter row,
the program cannot work out the days of the week. `YEAR = 2026` in `Options.txt`
fixes it.

Holiday and pre-holiday are **blocks of their own**: a holiday on a Thursday
does not count as a Thursday.

### The history

The "so far" running total is **not read from the workbook's formulas**: it is
recomputed from scratch by walking every earlier sheet. That is on purpose — the
formulas in `Julio 26` are crossed over: `AH25` adds up row 26, `AP25` adds
`AH29` instead of `AH25`, and rows 25 to 29 are all wrongly chained.
Recomputing avoids that, and it also makes the month-to-month chaining work by
itself.

#### A sheet on its own: the *SO FAR* table as the starting point

Not everybody keeps every month in one workbook. A sheet used **on its own**
can still carry the history: fill in its *SO FAR* (`HASTA AHORA`) table with
what each person had done before this month, one column per block, and the
program starts from those numbers.

It is read from **the first month of the workbook only**. For a sheet on its
own, that is the month being computed. In a workbook it is the leftmost month,
and its table brings in what happened before the workbook began; every month
after it adds its `1`s as usual. The tables of the later months stay output
only, as before (in `Julio 26` they are formulas pointing at `Junio 26`).
`Provisional.xlsx` starts at `Junio 26`, which has no *SO FAR* table, so
nothing changes for it.

*SO FAR* **includes the month it sits in**: the program writes it that way, and
so do the formulas of the real workbook. So what counts as the history is
**SO FAR minus THIS MONTH**, person by person and block by block:

- **First run.** *THIS MONTH* is still empty, so the history is *SO FAR* as you
  typed it.
- **Any later run** (a touch-up, another `VARIANT`). The program wrote both
  tables together, so their difference is still the history before the month,
  and this month is not counted twice. A `1` moved by hand to another day does
  not change that.
- **A copied sheet.** A sheet copied from last month brings last month's
  *THIS MONTH* along. When a person's *THIS MONTH* total does not match the
  `1`s in their row, the program **stops** rather than guessing: it could be a
  copy, or `1`s changed by hand after a run, and the two need opposite
  readings. The message lists each person with both numbers and *SO FAR minus
  THIS MONTH*. If it is a copy, empty *THIS MONTH*. If you changed `1`s by
  hand, put that last number in *SO FAR* and empty *THIS MONTH*.

The rules for the cells:

- **Whole numbers or empty.** A formula, text, a fraction or a negative number
  stops the program with the cell named. Formulas cannot be read because the
  workbook is opened without Excel's calculated values; type the numbers in.
- A person whose *SO FAR* row is empty has **no history**, like a newcomer, and
  the usual warning says so.
- **No *THIS MONTH* table at all** is fine: *SO FAR* is then the totals
  before the month, and the program **leaves it as it is** in the rota it
  writes. Adding the month with no *THIS MONTH* to take it off again would
  count it twice on the next run. The totals with the month are in the
  report, under *SHARE BY BLOCK*. A *THIS MONTH* table short of some of
  *SO FAR*'s columns stops the program.
- Missing block columns count as 0. `Julio 26`'s `HASTA AHORA` has no
  pre-holiday or holiday columns; then `TOTAL` still gives each person's total,
  and a line on screen says so. Even with every block column there, `TOTAL`
  may be **bigger** than their sum: the shifts no column shows count only in
  the person's total, and a line on screen says how many people have them. A
  `TOTAL` **smaller** than the blocks stops the program.

On screen, under *2) READING SHEET* (or *1) HISTORY* for an earlier first
month), and at the top of the report's share table:

```
history before 'Agosto': its SO FAR table minus THIS MONTH, 27 people with 176 shifts
```

That line, for the sample `Agosto` taken out of the workbook on its own, gives
exactly the history that walking `Junio 26` and `Julio 26` gives for the same
27 people.

A sheet on its own has **no last month**, so the 3-day gap cannot be checked
across the boundary; `OK 5` says so instead of claiming it. Whoever worked the
last days of last month needs those days coloured at the start of this one.

Earlier sheets that are **not a month** (cover pages, templates, yearly
summaries) are skipped with a warning instead of blowing up. The previous month
the gap is linked to is the last earlier sheet that *could* be read, not the
immediately preceding one: with a tab in between, that link was silently lost.

That sheet only counts for the gap if it **is the month just before**. When both
sheet names give month and year (`Junio 26`, or `Junio` plus `YEAR =` in
`Options.txt`) and they are not consecutive months — `Junio 26` followed by
`Agosto 26`, with no July — the gap with last month is not applied and a `NOTE:`
under *1) HISTORY* says so: the end of June says nothing about August 1–2. June
still counts for the fairness history. If either name cannot be dated, the link
stays as it was. `verify.py` makes the same decision with its own reading of
the names (it does not see `Options.txt`; without a year on one side it compares
the months alone, December → January included) and prints a note instead of
checking the gap.

"Not a month" means **no grid of day numbers** (or one starting in column A,
which `verify.py` does not take for a month either), and nothing else. An
earlier sheet that has the grid but cannot be read — two rows with the same
name, a letter row that contradicts the calendar — **stops the program** and
says why. Skipping it, as it used to, left that month out of the history and
linked the gap to the month before it, all behind a one-line warning. If such a
sheet really is not a month (a template with day numbers, say), move it after
the month being computed: only the sheets before it are read.

---

## 3. The hard constraints

They are guaranteed by construction and then **checked again one by one** on the
result. If any of them failed, nothing is written.

1. **Colours** — no shift on a coloured cell (greens are fine).
2. **Coverage** — between 2 and 3 doctors every day, or exactly the number the
   sheet's `Should` row gives that day (see section 5).
3. **Quota** — every doctor does exactly the number in their column.
4. **Hand-written ones** — respected. If a `1` sits on a coloured cell, the `1`
   wins and a warning comes out. The ones marked with **green text** are agreed
   shifts and do not move even when recomputing the whole month (see 3a).
5. **A 3-day gap** — a `1` on the 7th rules out the 8th and the 9th, **linking
   with the previous month** (only when it is the month just before: see *The
   history*). It is the only one that gives: if the month has no
   solution at 3, it drops to 2 on its own and then to 1, with a warning (see
   below).

#### The exception to rule 5, and why it has to be visible

A hand-written `1` that clashes with the end of the previous month **is
respected**: the user is in charge. The problem was *how* it was implemented.
The collision was deleted from `carry` (what is genuinely forbidden) and **also**
from `carry_ideal` (what counts as tight), so from then on the day was
invisible: `verify()` did not see it, `tight_pairs()` did not either, and the
program ended up printing

```
OK  5. nobody repeats within 3 days (not even across the month boundary)
```

with two shifts on consecutive days. A false "OK" on the very rule the program
promises to check one by one is worse than an exception; `verify.py`, which
knows nothing about exceptions, caught it and the two programs contradicted each
other.

Now the exception lives in a third set, `carry_forgiven`: it leaves `carry` (so
it is allowed) but **stays in `carry_ideal`** (so it is reported). The day
appears in the list of tight shifts, on screen and in the report, and the check
line becomes `OK* 5 … EXCEPT n shifts you wrote by hand`.

Since the forgiven days are fixed, they are always placed, so the
`TIGHT_PENALTY` they now add is a constant offset and does not distort the
search.

Before searching, it checks that the problem *has* a solution (with a dynamic
program that works out, for each doctor, the maximum number of shifts that fit
while respecting colours and the gap). If somebody needs 4 but only 3 fit, it
says so and stops.

### The days that overflow

The checks above look at each doctor on their own and each day on its own, so
the most annoying case slipped past them: **several doctors forced onto the same
day**.

`Problem.forced_days(i)` works out the days that appear in *every* valid rota of
a doctor. A hand-written `1` is one by definition; and on top of that, if taking
a day away leaves no room for their shifts, that day is compulsory too even
though nothing is written — no rota of theirs can avoid it. It is checked by
removing each day and calling `max_shifts` again: O(days²) per doctor, about 8 ms
for the whole month.

If more forced doctors coincide on a day than `MAX_PER_DAY`, **there is no
solution**, and `VARIANT` and `QUALITY` make no difference. That is exactly what
happened in Agosto: three hand-written `1`s on day 3 and a fourth doctor who,
with their colours and the 3-day gap, had only three possible rotas and all
three went through day 3. The program just searched in vain and then suggested
changing `QUALITY` or `VARIANT`, which is the only thing that does not fix it.
Now it says so in three tenths of a second, with the names and with what to
change.

The obvious missing check is there too: **more hand-written `1`s on a day than
that day's maximum**.

### Lowering the gap as a last resort

When the month does not work out, the 3-day gap is usually the bottleneck, so
the program lowers it **by itself**: it tries 3, then 2, then 1, and stops as
soon as it finds a solution. Every drop comes out on screen in big letters, and
at the end the shifts that ended up close together are listed one by one — also
in `Report <Month>.txt`, which is what survives closing the window.

Level *k* forbids the next *k−1* days: 3 is the usual (the 7th rules out the 8th
and the 9th), 2 rules out only the next day, and 1 rules out nothing.

**Relaxing is not a free-for-all.** If the optimiser were left to its own devices
after dropping to 2, it would scatter tight pairs across the whole month: they
are free and they help it balance the fair share. So the gap drops as a **hard**
constraint but every pair below 3 days costs `TIGHT_PENALTY` (200, well above
fairness, which moves between 25 and 60, and well below the coverage penalty,
5000). The result: as few as possible are squeezed, and only where they are
genuinely needed. In Agosto, **one**.

The term lives in `State.soft()`, not only in `cost()`, so that when comparing
solutions that are already valid, the one with the fewest tight pairs also wins.

The counter is incremental like the rest: `State` keeps `vec_ideal` (the ±1, ±2
mask) as well as `vec` (the one for the gap in use), and when adding or removing
a day it counts the bits that overlap with what the doctor already has. **All**
pairs are counted, not only the consecutive ones: with a gap of 1, days 5, 6 and
7 are three tight pairs, not two.

If the reason there is no solution does **not** depend on the gap — four
hand-written ones on the same day, a quota that does not add up to the coverage,
too much colour — nothing is retried: lowering it would not fix it. `check()`
returns `CheckError(text, about_gap)` precisely so that can be told apart.

`verify.py` takes the level as its third argument
(`python verify.py "Provisional - AGOSTO.xlsx" Agosto 2`). Without it, it demands
3 and will mark as failures what the generator relaxed on purpose, which is
exactly what you want in a real audit; when that happens, it prints the exact
command to repeat the audit at the right level. The level is **not** autodetected
by reading the generator's output: that would mean trusting the thing under
audit.

It also prints the **smallest gap** in the rota, which is the quick way to see
which level it was generated at without having to remember.

### When it still does not work out

If the prior checks pass but the search finds nothing, `failure_diagnosis()`
takes the attempt that broke the coverage **least** (`anneal` and `solve` return
it as a third value, `nearest`) and says which days came out wrong, how many
people were on them and which were hand-written. If many days fail at once, what
fell short is the search, and that is when raising `QUALITY` is the right move.

A touch-up starts cold, so as to move little, and can get stuck next to the rota
it started from. Only when no attempt finds anything, `solve` makes as many again
starting hot, before the gap is lowered.

### The case of the already-full sheet

If it is run on a sheet that **already has the 1s in it** — for instance last
month's generated workbook — those 1s are read as hand-written, and by rule 4
they are untouchable. The result comes out identical and changing `VARIANT` does
nothing.

It is an easy trap to fall into, so it is detected: if the existing 1s cover ≥90%
of the quota, a large warning comes out explaining it and telling you to set
`KEEP EXISTING ONES = NO`.

---

## 3a. The font colour of the `1`s

A `1` in the sheet does not say where it came from, and that matters: a shift
agreed with a person is not the same as one the program placed. The **font
colour** tells them apart, and it is read the same way in every mode:

| Font of the `1` | What it means | What the program does |
|---|---|---|
| **Green** | agreed by hand | **always untouchable** (`fixed`) |
| **Red** | veto: cannot after all | removes it and blocks that day |
| Black (or untouched) | the program put it there | can be moved |

`KEEP EXISTING ONES = NO` **turns off touch-up mode**: touching up and
recomputing are opposites, so if starting from scratch is explicitly asked for,
that wins, and all that is left of the red `1` is its useful effect — that person
cannot do that day. Touch-up used to win silently: the program announced "the
whole month is recomputed" and left the rota exactly as it was, because every
cell that departed from the starting point cost `CHANGE_PENALTY`.

The important rule: **`KEEP EXISTING ONES` only rules over the unmarked `1`s.**
The green ones are respected even with `NO`. That is what makes a full recompute
of an already-solved sheet usable: before, `NO` took the agreements down with it,
so you had to choose between not being able to recompute anything and losing
them.

Red and green fonts are resolved by `font_colour`, sister of `cell_colour`:
direct RGB, theme colour with tint, or indexed, and then `is_red` / `is_green` by
hue. Resolving the theme is not optional: the normal font in these sheets is not
`FF000000` but **theme 1**, and without resolving it there would be no way to
tell it from a mark.

Careful not to confuse the two greens: a green **fill** is a preference (that
person *would like* to work that day) and `classify()` deals with it; green
**text** on a `1` is a closed agreement. They are different things and they
coexist quite happily in the same cell.

When writing, green is preserved as it is, so the agreements stay marked in the
output sheet and count for the next run. The red on a vetoed `1` is removed
along with its value, so that a second run does not read it as a veto again.

---

## 3b. Touch-up mode: fixing a rota that is already done

The situation: the month is solved and shared out, and then somebody says they
cannot do the 17th — a day nobody had crossed out in the workbook. Redoing the
whole month would move dozens of shifts that had already been communicated, so
what is needed is to change **the minimum**.

**How it is marked:** that `1` is written in **red text**. Nothing else. If the
sheet has any `1` in red, the program goes into touch-up mode on its own and
says so in big letters.

### What changes compared to a normal run

| | Normal | Touch-up |
|---|---|---|
| The `1`s in green | untouchable | **untouchable** |
| The unmarked `1`s | untouchable (hard 4) | movable, but **sticky** |
| A vetoed day | — | out of `avail`: that person cannot |
| Starting point | a random rota | **the rota that is already there** |
| What is minimised | fairness | **cells touched**, and then fairness |

Apart from the green ones, no `1` can be nailed down: if they all were, there
would be no room to rearrange and the touch-up would fail as soon as a chain was
needed. Instead, departing from the starting rota costs `CHANGE_PENALTY` (150)
per cell — above any possible improvement in fairness (which moves between 25 and
60) and below `TIGHT_PENALTY` (200), so that squeezing somebody is never worth
saving a change.

`State.changes` keeps the count incrementally: `previous_mask[i]` is the starting
rota in bits, and adding or removing a day adds or subtracts 1 depending on
whether it was there. It starts worth "all of the previous shifts" because
nothing has been placed yet, and comes down as each one goes back where it was.

**The trick at the start:** `initial_solution` passes `previous[i]` as the
*forced* days to `random_days`. Whoever the veto does not affect gets exactly
their usual days; the vetoed one gets theirs plus a new one. So the initial
solution is already one cell per veto away from the starting point, and the
annealing only has to square up the coverage.

### The gap is inherited

If the month was generated with the gap relaxed to 2, touching it up while
demanding 3 would force undoing shifts that had already been signed off. In
Agosto that was the difference between **8 cells and 2**. So `rota_gap()`
measures the smallest gap the sheet already contains — measured on what is
written, before filtering by colour — and the touch-up starts there.

It is only inherited when the gap is on `AUTOMATIC`. If it has been fixed by hand
(`MINIMUM GAP BETWEEN SHIFTS = 3` or `--gap 3`), that number wins and the
touch-up will undo whatever it has to: fixing it means exactly that. Before, only
the command-line argument was looked at, so the value set in `Options.txt` was
ignored without a word.

And the report tells the two cases apart (`Problem.gap_inherited`): inheriting
the gap from the starting rota does **not** mean the month had no solution at 3
days, which is what it used to read.

### What comes out

On screen and in the report, the list of what moves and whose: it is the only
thing that has to be communicated. In the workbook, the new shifts come out in
**blue and bold**, and the vetoed `1` has its value and its red removed, so that
a second run does not read it as a veto again.

With Agosto's two vetoes the result was 2 cells — one new day for each, 25
doctors untouched — which is **the provable minimum**: by brute force, there is
no valid solution with 0 or 1 cells, and with 2 cells there are exactly three, of
which the program picked the one with the best fairness.

When there is no such direct fix, it chains: one awkward veto came out as
"Surname17 takes the 6th, Surname11 moves from the 6th to the 7th, Surname27
from the 2nd to the 5th, Surname10 takes the 2nd". That chain is exactly what is
hard to find by hand.

---

## 4. The soft objectives

### Proportional fairness

For each doctor *i* and each block *b*:

```
target_ib = T_i × p_b
```

`T_i` is their running total (this month included) and `p_b` is the global
fraction of block *b*. The sum of `(actual − target)²` is minimised.

In plain terms: somebody doing 4 shifts a month accumulates more weekends than
somebody doing 2, but **the same percentage**. The report shows each person's
deviation in brackets.

### Green preferences

Every shift on a green cell subtracts `GREEN_BONUS` from the cost. `Options.txt`
exposes it as NONE/LOW/NORMAL/HIGH/MAXIMUM → 0 / 0.15 / 0.35 / 0.80 / 1.50.

With August's data: 24–27 of the 83 shifts land on green depending on the
variant. The theoretical maximum, ignoring every other constraint, is 46.

---

## 5. Watch out for this: weekend coverage

If the optimiser is left to share out the days of 2 and of 3 freely, it **puts 2
doctors on every weekend and 3 on weekdays**, without exception.

It is not a bug. Because a *variance* is being minimised, and the fewer shifts a
block has the less they can deviate, the optimiser finds it profitable to
**shrink the block that is hardest to share out** — which is precisely the
weekend, because that is when fewest people are free. It is a structural bias of
the objective, not of the code.

Since a hospital usually wants the opposite, it ships pinned at 3 in
`Options.txt`. That costs about 6 points of fairness and forces 10 weekdays to
sit at 2.

**A finer alternative:** if a `Should` row is added to the sheet (like the one in
Junio), its numbers override everything else and you control it day by day.

- **A number is exact.** It is how many doctors work that day, even outside
  `MIN_PER_DAY`–`MAX_PER_DAY`: Junio asks for 4 on its first five days, and 4 is
  what they get. A warning lists the days that are outside the usual range, so
  a typo does not go unnoticed. It used to be clamped into the range, so a 4
  became a 3 without a word, and `verify.py` clamped it the same way.
- **An empty cell leaves the day alone.** That day follows `Options.txt`, as if
  the row were not there. Julio fills in only some days, and that works.
- **Anything else stops the program.** Text such as `3 o 4`, a formula, a
  fraction, a negative number or `TRUE` gives an error naming the cell. A number
  typed as text (`'3`) is accepted. These cells used to be skipped without a
  word, and the day quietly fell back to `Options.txt`. Formulas are refused
  because the workbook is read without Excel's calculated values.
- A number larger than the number of doctors in the sheet is refused as well.

That precedence is useful but **invisible**, and it was a real trap: a sheet made
by duplicating Junio or Julio inherits the row without anybody noticing, and then
the program announced `weekends and holidays: 3 doctors` on screen, used
something else, and when the month did not work out blamed `Options.txt` for a
coverage the user had not asked for. Now, when the row exists:

- a warning says how many days it pins,
- the specific days on which it **contradicts** `Options.txt` are listed,
- and if the month has no solution, the diagnosis points at the row instead of at
  the options file.

`verify.py` checks it independently too: if the sheet has one, every day it
fills in must have exactly that number, and only the other days are held to
`--min`/`--max`. A cell that is not a whole number is reported as a failure.

---

## 6. How the search works

Pure Python, with no optimisation dependencies, so that the whole thing could be
tested before being handed over.

**The key idea:** each doctor's own constraints (exact quota, colours, fixed
ones, gap) are maintained as an invariant **at all times** — no move can break
them. The only thing that can be wrong during the search is the number of doctors
per day, which is penalised enormously.

1. **Initial solution.** Each doctor is given their days by a dynamic program
   that guarantees *exactly* the right number comes out. Random, biased towards
   the greens.
2. **Simulated annealing.** Two moves: *move* a shift to another day, or *swap*
   two doctors' days (the latter does not change the coverage; it is there to
   fine-tune at the end). Worsening moves are accepted with decreasing
   probability.
3. **A final polish** accepting only improvements.

Four attempts from different starting points, keeping the best. About 10 seconds.

**The performance trick:** evaluating fairness ought to cost 27 × 6 operations
per move. By expanding the square,

```
Σᵢ (C_ib − T_i·p_b)²  =  A_b − 2·p_b·B_b + p_b²·K
```

with `A_b = Σᵢ C_ib²`, `B_b = Σᵢ C_ib·T_i` and `K = Σᵢ T_i²` (constant, because
`T_i` does not depend on the rota). The three accumulators are updated in
constant time when a shift moves, so each move costs 6 operations instead of 162.
That is what makes 1,600,000 moves possible in pure Python in 10 seconds.

---

## 7. Parameters

The everyday ones are in `Options.txt`. The rest are at the top of `rota.py`, in
section `1. CONFIGURATION`:

| Parameter | What it does |
|---|---|
| `MIN_PER_DAY`, `MAX_PER_DAY` | 2 and 3 |
| `BLOCK_WEIGHT` | Raise one to make that block's share stricter |
| `FAIRNESS_NORMALISATION` | `"none"` (current) or `"per_doctor"`, which divides by `T_i` and favours whoever does few shifts |
| `MANUAL_HOLIDAYS`, `MANUAL_SHEET_DATE`, `LAST_DAY_IS_PRE_HOLIDAY` | Empty; `Options.txt` fills them |
| `GREEN_LEVELS`, `QUALITY_LEVELS` | What each word in `Options.txt` means |
| `SEED` | The base that `VARIANT` adds 7919 × n to |
| `IDEAL_GAP` | The normal gap: 3 days |
| `RELAX_GAP` | Drop it to 2 and to 1 on its own if the month does not work out |
| `TIGHT_PENALTY` | What each pair below the normal gap costs (200) |
| `CHANGE_PENALTY` | What each cell departing from the previous rota costs when touching up (150) |
| `OPTION_ALIASES`, `MONTHS_ES` | The Spanish names that are still accepted |

---

## 8. For next month

1. Duplicate the sheet, put in the letters `L M X J V S D` and the day numbers.
2. Paint the colours and fill in the quotas.
3. Paint the holidays red in the letter row.
4. **If the sheet you copied from had a `Should` row, decide what to do with
   it**: either adjust it to this month or delete it. If you leave it as it was,
   it wins over `Options.txt` (the program warns you, but it is better not to
   have to read it).
5. Check that the number of day columns matches the days the month has. Without a
   letter row, the month is worked out from the sheet name and a mismatch is
   detected and explained. With a letter row, the letters are checked against
   the calendar whenever the sheet name says the month and year (`Septiembre
   26`): letters left over from the sheet you copied are caught.
6. Change `MONTH` in `Options.txt`. If day 1 of the following month is a
   holiday, add this month to `MONTHS ENDING ON A PRE-HOLIDAY`.
7. Double-click `GENERATE ROTA.bat`.

The history chains itself: it takes every sheet before the one asked for,
skipping the ones that are not a month. The *SO FAR* columns for PRE-HOLIDAYS and
HOLIDAYS are already in the Agosto sheet and fill themselves in.

**With one sheet per file instead**, copy last month's sheet into the new file
and, besides the steps above, **empty the THIS MONTH table**. Its *SO FAR* then
holds each person's totals up to last month, which is exactly the history the
new month starts from (see *A sheet on its own* in section 2). If you forget,
the program stops and tells you. A sheet with no THIS MONTH table kept its
*SO FAR* as it was, without last month: type in it the totals from last
month's report instead.

And to put your mind at rest, the independent auditor on whatever came out:

```bash
python verify.py "Provisional - SEPTIEMBRE.xlsx" Septiembre
```

---

## 9. The web page

`web/` is a page where people, days off and rules are typed and painted on
screen, with no Excel and nothing to install. It can also open a workbook and
save one. The `.bat` and `Options.txt` have nothing to do with it.

It is published at <https://luisvl99.github.io/Rota-Calculator/>. To try a
change, from the root of the repository:

```bash
python tools/get_pyodide.py        # once: Python for the browser, into web/vendor/
python -m http.server 8730 --bind 127.0.0.1
```

and open <http://localhost:8730/web/>. Opening `index.html` as a file does not
work: browsers refuse to run `worker.js` that way.

| File | What it does |
|---|---|
| `index.html` | The page: the grid, the painting, the messages, the printing. No libraries |
| `worker.js` | Loads Pyodide, openpyxl and `rota.py` in a background thread and passes questions on |
| `vendor/` | Pyodide and openpyxl, about 5.6 MB to download on the first visit. Not in the repository: `tools/get_pyodide.py` fetches it |
| `bridge.py` | Turns the page's data into a month `rota.py` can read, and its answers into words for somebody without a workbook |

- **`rota.py` is used as it is.** `bridge.py` writes the month into a workbook in
  memory, with the same layout and colours as a real one, so what is checked,
  searched and verified is exactly what the `.bat` does.
- **Months.** "Add …" starts the next month with the same people and rules. Every
  earlier month with a rota counts towards a fair share, and the last one also
  for the rest between shifts. What was done before the first month can be typed
  in under "Shifts done before".
- **English and Spanish.** The button at the top right switches, and the browser
  remembers it. The first time, it is the browser's own language if it is one of
  the two. A file is saved in the language on screen, and either one opens in
  both. The Spanish is in three places: `ES` in `index.html` for its fixed text;
  next to the English, in `L(english, spanish)` and `_both(english, spanish)`,
  for what the page and `bridge.py` say; and `IN_SPANISH` in `bridge.py` for what
  `rota.py` says, under `rota.py`'s own sentences.
- **Keeping the work.** Every change is stored in the browser (`localStorage`),
  so closing the page loses nothing. Anybody who uses that browser can see it:
  "Forget this data" deletes it.
- **Save file** gives a normal `.xlsx` with a sheet per month, in the layout
  `rota.py` reads, so the `.bat` and `verify.py` take it too. Its last sheet,
  `Rules` (`Reglas`), holds what a month's sheet has no place for (people a day, rest);
  only the page reads it. It does not keep a department's own formatting.
- **Open file** reads those files and a department's own workbook. Tabs with no
  row of day numbers are skipped; a month that cannot be read is left out and
  the page says why. If the tab's name lacks the month or the year, they are
  worked out from the weekday letters, and the page says which ones it took. A
  'Should' row fills in the row "People needed". Formulas are read by the results
  Excel saved with them; if one that matters has none, the page says so.
- **The rota on screen is always judged, never believed.** The page runs
  `rota.verify` on it after every change, and on one that comes from a file, and
  says what it breaks. A change that breaks nothing needs nothing done.
- **Changing a finished rota.** Mark what is different (a day somebody can't
  work any more, another number of shifts, a new person) and press "Update
  rota". It is the touch-up the `.bat` does for 1s in red, so "Must work" days
  stay put and as few shifts as possible move. Those are ringed in the table and
  listed by person. "Try another" and "Make a new one" start from zero instead,
  with a random seed. "Previous rota" goes back one rota, and pressed again it
  returns. If more rest was asked for after making the rota, "Update rota" is
  offered too, and aims for it.
- **On a touch screen** a day is marked with a tap, never on first contact: it may
  be the start of a scroll.
- **How the shifts are shared** has the same numbers as the report's SHARE BY
  BLOCK: what each person has done, this month and before, next to their fair
  share.
- **Nothing typed leaves the computer.** The page's Content-Security-Policy
  forbids it from contacting anything; only the worker downloads, from the same
  site, and it sends nothing. The printout leaves out who cannot work.
- **Publishing.** `.github/workflows/pages.yml` publishes `web/` and `rota.py` on
  every push to `main` that passes the tests. The repository needs Settings >
  Pages > Source set to "GitHub Actions", once. The versions of Pyodide and
  openpyxl are pinned by their hash in `tools/get_pyodide.py`, and a download
  that does not match stops the publishing.
- **Changing a message in `rota.py`** means changing it in `IN_SPANISH` too. It
  can also leave a word that means nothing on the page ("doctors", "hand-written
  ones"), which `WORDS` in `bridge.py` replaces. `tests/test_web.py` fails if
  either slips through.
- **Rest is counted differently.** The page asks for days *off* between shifts;
  `rota.py` counts days from one shift to the next, which is one more.
- **Wishes count** and **Search** are PREFERENCE WEIGHT and QUALITY of
  `Options.txt`, with the same values (`GREEN_LEVELS`, `QUALITY_LEVELS`). Changing
  them does not touch the rota on screen, only the next one made.
- People per day can be any range there, one for weekdays and one for weekends
  and holidays, through the pairs `COVERAGE_BY_BLOCK` accepts.
- **One day can ask for its own number.** The row "People needed", under the
  people, shows each day's rule faintly; a number typed there is exactly how many
  work that day (0 too), whatever the rule says. `bridge.py` writes those numbers
  as the sheet's `Should` row (section 5), so `rota.py` pins them, a saved file
  keeps them, and the `.bat` and `verify.py` read them too. They stay with their
  month: "Add …" starts the next one without any.
