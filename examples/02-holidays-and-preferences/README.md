# Example 02: a holiday, preferences and an agreed shift

December 2026, with three more things painted in than [example 01](../01-basic):

- **A public holiday.** The 25th is filled **red in the weekday row** (the
  `Mo Tu We …` row above the day numbers). The 24th becomes a pre-holiday by
  itself. Both count as blocks of their own for fairness, separate from
  Thursdays and Fridays.
- **Preferences.** Eight cells are filled **green**: "I would like to work
  this day". They are wishes, not rules.
- **An agreed shift.** Gala has a `1` on the 25th written in **green font**.
  It was arranged by hand, and `rota.py` never moves it.

## Before

![Input: a red holiday on the 25th, green wishes, and Gala's green 1](before.png)

## After

![Output: the rota around them](after.png)

## What to look at

- **The holiday.** Exactly 3 people on the 24th and the 25th: Gala's agreed
  shift plus two more.
- **Gala's green `1`** is still on the 25th, still green.
- **The greens.** Four of the eight wishes are granted (Elena on the 1st,
  Fabio on the 31st, Hugo on the 12th and 19th). The others gave way. With
  `PREFERENCE WEIGHT = NORMAL`, wishes are taken into account but fair sharing
  wins. Carla's two wishes, the 5th and the 6th, could never both be granted
  under the 3-day rest rule. `HIGH` or `MAXIMUM` trades some fairness for more
  wishes. The last column of the report counts them:

```text
Hugo Lenz            8 3,9,12,16,19,24,27,30 |  3(-0.1)  1(-0.1)  0(-0.6)  3(+0.4)  1(+0.7)         . |     8   2/2
  green preferences met: 4 shifts on green out of 75 shifts in total (there were 8 green cells)
```

## Run it yourself

```bash
cd examples/02-holidays-and-preferences
python ../../rota.py
python ../../verify.py "Rota - DECEMBER 26.xlsx" "December 26"
```

`Rota - DECEMBER 26 (expected).xlsx` is the same rota, kept under another name
so that your run does not overwrite it.
