# Example 03: touching up a finished rota

The rota of [example 01](../01-basic) has been published. Then Carla says she
can no longer do the 18th.

Recomputing the whole month would move shifts for everybody. Instead, open the
finished rota, **recolour her `1` on the 18th to red font**, and run again.
`rota.py` notices the red `1` and switches to touch-up mode: it starts from the
rota that is already there and changes as little as it can.

Here, `Rota.xlsx` is the output of example 01 with that single `1` turned red.

## Before

![The finished rota with Carla's 1 on the 18th in red](before.png)

## After

![Three cells changed, each new 1 in blue bold](after.png)

The orange boxes mark the vetoed cell and the three that changed because of it.
They are drawn on the picture only, not written in the workbook. In the
workbook itself, each `1` the program had to move is in **blue bold**.

## What to look at

Only two people are affected, and only three cells change:

```text
VETOES READ (the 1s written in RED): 1
  - Carla Nieto no longer does the shift on day 18

CHANGES FROM THE ROTA THAT WAS THERE: 3 cells, 2 doctors affected
  - Carla Nieto: takes 11
  - Dario Vidal: from day 6 to day 18
  (8 doctors stay exactly as they were)
```

Dario covers the 18th. To keep his total at 6 he gives up the 6th, which can
spare him because it had 3 people. Carla still owes 7 shifts, so she picks up
the 11th. All the rules still hold: quotas, absences, 2–3 people a day and
3 days of rest.

That list is what you send round to people, and it is also at the top of
`Report November 26.txt`.

## Run it yourself

```bash
cd examples/03-touch-up
python ../../rota.py
python ../../verify.py "Rota - NOVEMBER 26.xlsx" "November 26"
```

`Rota - NOVEMBER 26 (expected).xlsx` is the same touch-up, kept under another
name so that your run does not overwrite it.

In real use you would not copy the file. You put the generated workbook itself
in `EXCEL FILE`, and `rota.py` saves the touch-up over it after making a
`.backup-` copy.
