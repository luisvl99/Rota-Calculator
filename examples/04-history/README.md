# Example 04: it remembers earlier months

A workbook with two sheets, `October 26` and `November 26`. October is already
worked. November is the one being made, and `rota.py` reads October as history
in two ways:

1. **Fairness carries over.** Whoever got fewer weekends in October gets more
   in November, until the running totals are even.
2. **The 3-day gap crosses the month boundary.** A shift on October 30 rules out
   November 1.

You do not have to set anything up for this: every sheet to the **left** of
the month being made is read as history. One sheet per month, in order.

| File | What it is |
|---|---|
| `Rota.xlsx` | **The input.** October, already filled in, and November, still empty. |
| `Options.txt` | `MONTH = November 26`: the sheet to fill. |
| `Rota - NOVEMBER 26 (expected).xlsx` | **The output.** October is untouched; November is filled in. Running `rota.py` yourself writes the same thing to `Rota - NOVEMBER 26.xlsx`. |
| `Report November 26.txt` | The report. Its totals run over **both** months. |
| `history.png` | The October sheet. |
| `fairness.png` | Weekend shifts per person, October + November. |
| `boundary.png` | The end of October next to the start of November. |
| `after.png` | The November sheet `rota.py` wrote. |

## October: the history

Hugo, Irene and Jon had a course every weekend in October (the purple cells),
so they could not do a single weekend shift. The other seven covered all of
them.

![The October sheet: three people painted purple on every weekend, the other seven doing all the weekend shifts](history.png)

## November: the weekends are paid back

The left chart is November made **on its own**, in a workbook with no October
sheet. It shares the weekends evenly this month, so Hugo, Irene and Jon stay far
behind everybody else.

The right chart is November made by `rota.py` **with October before it**. Hugo,
Irene and Jon get more than half of November's weekend shifts, and the totals
end up next to the fair share (the black tick). Only Hugo is left short, for a
reason explained below.

![Two bar charts of weekend shifts per person: on its own, three people end far short of their fair share; made by rota.py, every total ends at its fair share](fairness.png)

The fair share is proportional: each person's total shifts over the two months
times the fraction of all shifts that fall on a weekend. Somebody who owes more
shifts gets more weekends, but the same **proportion**. Thursdays, Fridays,
public holidays and the eves of public holidays are evened out the same way.

The report shows it. The numbers are the running totals for both months, and
the bracket is the distance from the fair share:

```text
DOCTOR               N days of month  |     M-T-W  Thursday    Friday       S-S Pre-holiday   Holiday |   TOT greens
Irene Paz            6 1,8,14,17,22,28 |  5(-0.0)  2(+0.0)  2(+0.1)  5(-0.1)         .         . |    14   0/0
Hugo Lenz            8 2,7,12,15,18,21,25,28 |  6(+0.6)  3(+0.9)  2(-0.0)  4(-1.5)         .         . |    15   0/0
```

Irene had 0 weekends in October and has 5 after November, right at her share.
Hugo is still 1.5 short, and that is the second thing the history does.

## The gap crosses the month boundary

![The last five days of October next to the first four of November; cells in November right after an October shift are hatched](boundary.png)

Nobody works twice within 3 days, and that includes the end of last month.
Bruno worked on October 31, so November 1 and 2 are ruled out for him. Hugo
worked on October 30, so November 1 is ruled out for him.

November 1 is a Sunday. Without it, Hugo has only four weekends left in
November (7–8, 14–15, 21–22, 28–29), and with the 3-day gap he can do one day
of each. He gets all four: that is the most any rota could give him.

## Run it yourself

```bash
cd examples/04-history
python ../../rota.py
python ../../verify.py "Rota - NOVEMBER 26.xlsx" "November 26"
```

`verify.py` checks the gap against October too: it reads the sheet to the left
of `November 26` on its own.
