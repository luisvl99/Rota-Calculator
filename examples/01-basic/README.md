# Example 01: a plain month

Ten people, November 2026 and a few absences. Nothing else.

| File | What it is |
|---|---|
| `Rota.xlsx` | **The input.** Column A is how many shifts each person owes, column B the names, and each cell they cannot work is painted (any colour except green). |
| `Options.txt` | The settings: which sheet, which file, 3 people on weekends. |
| `Rota - NOVEMBER 26 (expected).xlsx` | **The output** `rota.py` wrote. When you run it yourself it writes `Rota - NOVEMBER 26.xlsx`; the copy kept here has another name so that your run does not overwrite it. `Rota.xlsx` is never modified. |
| `Report November 26.txt` | The report `rota.py` writes next to it. |
| `before.png`, `after.png` | The two sheets, drawn by `tools/render_sheet.py`. |

## Before

![The input sheet: names, shifts owed and painted absences](before.png)

## After

![The output sheet: the same, with the 1s written in](after.png)

## What to look at

- **Quotas.** Every row has exactly as many `1`s as column A says: Alba owes 7
  and gets 7, Bruno owes 8 and gets 8.
- **Absences.** No `1` lands on a painted cell. Alba's yellow week (9–15) and
  Irene's (1–8) stay empty.
- **Coverage.** The `TOTAL SHIFTS` row, which `rota.py` added, is 2 or 3 every
  day, and 3 on every Saturday and Sunday because `Options.txt` asks for it.
- **Rest.** Nobody works twice within 3 days. Bruno, for example, works on
  3, 6, 11, 15, 19, 22, 25 and 28.
- **Fairness.** The report counts each person's weekends, Thursdays and Fridays
  and compares them with their fair share, which is proportional to how many
  shifts they owe. The number in brackets is how far they are from it:

```text
DOCTOR               N days of month  |     M-T-W  Thursday    Friday       S-S Pre-holiday   Holiday |   TOT greens
Bruno Silva          8 3,6,11,15,19,22,25,28 |  3(+0.1)  1(-0.1)  1(+0.0)  3(+0.0)         .         . |     8   0/0
  total 72 shifts;  days with 3 doctors: 12;  with 2: 18
```

## Run it yourself

From this folder (the options say `EXCEL FILE = Rota.xlsx`, which is looked up
in the current folder):

```bash
cd examples/01-basic
python ../../rota.py
python ../../verify.py "Rota - NOVEMBER 26.xlsx" "November 26"
```

You get the same rota as `Rota - NOVEMBER 26 (expected).xlsx`, because
`VARIANT = 1` fixes the dice. Change it to 2 and you get a different rota that
is just as valid.
