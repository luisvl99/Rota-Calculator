#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Draws the two pictures that show how rota.py takes earlier months into account
(examples/04-history):

  fairness.png   weekend shifts per person over two months, with the second
                 month made twice: once on its own, once by rota.py reading the
                 first month as history.
  boundary.png   the last days of one month next to the first days of the next,
                 with the cells the 3-day gap rules out because of a shift at
                 the end of the earlier month.

Development only, like render_sheet.py: it needs matplotlib.  The workbooks
are read with rota.py's own Sheet, so the weekdays and the shifts are exactly
the ones the generator sees.  examples/build_examples.py calls it.
"""
import os
import sys

import openpyxl

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt                 # noqa: E402
from matplotlib.patches import Rectangle        # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
for p in (ROOT, HERE):
    if p not in sys.path:
        sys.path.insert(0, p)

import rota as R                                # noqa: E402
import render_sheet as RS                       # noqa: E402

# --- the look (reference palette of the dataviz method, light mode) ----------
SURFACE = "#FFFFFF"
INK = "#0B0B0B"
INK_2 = "#52514E"
GRID = "#E4E3DF"
EARLIER = "#B5B3AD"      # the month already worked: context, so a neutral grey
THIS = "#2A78D6"         # the month being made: categorical slot 1
BLOCKED = "#E34948"      # hatching for cells ruled out by last month
FONT = 9.0


def shifts(path, sheet):
    """{name: (days with a 1, Sheet)} for one sheet, read as rota.py reads it."""
    s = R.Sheet(openpyxl.load_workbook(path), sheet)
    return {s.names[r]: s.fixed[r] for r in s.rows}, s


def weekend_count(days, sheet):
    return sum(1 for d in days if sheet.block(d) == "SS")


# --- fairness.png ------------------------------------------------------------

def fairness_chart(names, earlier, alone, remembered, share, out,
                   earlier_name, this_name):
    """Two panels, same scale: weekend shifts per person, earlier month (grey)
    plus this month (blue).  The black tick is each person's fair share of
    weekends over the two months.

    earlier, alone, remembered, share : {name: number}
    """
    rows = list(reversed(names))                  # first name at the top
    top = max(max(earlier[n] + alone[n], earlier[n] + remembered[n], share[n])
              for n in names)
    xmax = int(top) + 1.5
    fig, axes = plt.subplots(1, 2, sharey=True, figsize=(10.5, 4.9),
                             facecolor=SURFACE)
    fig.subplots_adjust(left=0.12, right=0.98, top=0.74, bottom=0.11,
                        wspace=0.08)
    panels = [
        (axes[0], alone,
         "%s made on its own" % this_name,
         "It does not know about %s: weekends are\nshared evenly this month, "
         "so the totals stay uneven." % earlier_name),
        (axes[1], remembered,
         "%s made by rota.py" % this_name,
         "It reads %s as history: whoever missed\nweekends there gets more "
         "now, and the totals even out." % earlier_name),
    ]
    for ax, this, title, sub in panels:
        ax.set_facecolor(SURFACE)
        for y, n in enumerate(rows):
            a, b = earlier[n], this[n]
            ax.barh(y, a, height=0.56, color=EARLIER, edgecolor=SURFACE,
                    linewidth=1.5)
            ax.barh(y, b, left=a, height=0.56, color=THIS, edgecolor=SURFACE,
                    linewidth=1.5)
            # the total sits at the end of the bar, or past the tick when the
            # tick is right there and would overlap it
            end = a + b
            if -0.1 <= share[n] - end <= 0.5:
                end = share[n]
            ax.text(end + 0.18, y, str(a + b), va="center", ha="left",
                    fontsize=FONT * 0.9, color=INK_2)
            ax.plot([share[n], share[n]], [y - 0.38, y + 0.38], color=INK,
                    linewidth=2, solid_capstyle="butt")
        ax.set_xlim(0, xmax)
        ax.set_ylim(-0.6, len(rows) - 0.4)
        ax.set_yticks(range(len(rows)))
        ax.set_yticklabels(rows, fontsize=FONT, color=INK)
        ax.xaxis.set_major_locator(plt.MultipleLocator(1))
        ax.tick_params(axis="x", labelsize=FONT * 0.85, colors=INK_2,
                       length=0)
        ax.tick_params(axis="y", length=0)
        ax.grid(axis="x", color=GRID, linewidth=0.8)
        ax.set_axisbelow(True)
        for side in ("top", "right", "left"):
            ax.spines[side].set_visible(False)
        ax.spines["bottom"].set_color(GRID)
        ax.set_xlabel("weekend shifts, %s + %s" % (earlier_name, this_name),
                      fontsize=FONT * 0.9, color=INK_2)
        ax.set_title(title, loc="left", fontsize=FONT * 1.2,
                     fontweight="bold", color=INK, pad=30)
        ax.text(0, 1.015, sub, transform=ax.transAxes, ha="left",
                va="bottom", fontsize=FONT * 0.9, color=INK_2)

    # Legend: always present for two series, plus the tick.
    handles = [
        Rectangle((0, 0), 1, 1, color=EARLIER),
        Rectangle((0, 0), 1, 1, color=THIS),
        plt.Line2D([0], [0], color=INK, linewidth=2),
    ]
    labels = ["%s (already worked)" % earlier_name,
              "%s (being made)" % this_name,
              "fair share of weekends for the two months"]
    fig.legend(handles, labels, loc="upper left", ncol=3, frameon=False,
               fontsize=FONT * 0.95, bbox_to_anchor=(0.115, 0.985),
               handlelength=1.4, columnspacing=1.8)
    fig.savefig(out, dpi=150, facecolor=SURFACE, metadata={"Software": None})
    plt.close(fig)


# --- boundary.png ------------------------------------------------------------

def boundary(path, earlier_sheet, this_sheet, out, last=5, first=4, gap=None):
    """The last `last` days of the earlier sheet and the first `first` days of
    this one, side by side, for everybody.  A cell of this month that is less
    than `gap` days after a shift of the earlier month is hatched: rota.py
    could not put anybody there."""
    gap = gap or R.IDEAL_GAP
    before, s0 = shifts(path, earlier_sheet)
    after, s1 = shifts(path, this_sheet)
    names = [s1.names[r] for r in s1.rows]
    days0 = list(range(s0.n_days - last + 1, s0.n_days + 1))
    days1 = list(range(1, first + 1))
    LETTERS = "MTWTFSS"

    name_w, cell_w, sep = 6.2, 1.0, 0.5
    top, head = 2.3, 2.0
    width = name_w + cell_w * (len(days0) + len(days1)) + sep + 0.3
    height = top + head + len(names) + 2.4
    fig, ax = RS._figure(width, height)
    ax.text(0.25, 1.0, "Where one month meets the next", ha="left",
            va="center", fontsize=RS.FONT * 1.45, fontweight="bold",
            color="#222222")

    def x_of(k, second):
        return name_w + cell_w * k + (sep + cell_w * len(days0) if second
                                      else 0)

    hatched = 0
    for second, (days, sheet, ones, label) in enumerate(
            [(days0, s0, before, earlier_sheet.strip()),
             (days1, s1, after, this_sheet.strip())]):
        x0 = x_of(0, second)
        ax.text(x0 + cell_w * len(days) / 2, top + 0.45, label, ha="center",
                va="center", fontsize=RS.FONT, fontweight="bold",
                color="#222222")
        for k, d in enumerate(days):
            x = x_of(k, second)
            for i, txt in enumerate((LETTERS[sheet.dow[d]], str(d))):
                RS._draw_cell(ax, x, top + 1 + i * 0.5, cell_w, 0.5,
                              {"text": txt, "fill": (242, 242, 242),
                               "ink": (118, 118, 118), "bold": False,
                               "align": "center", "span": (1, 1)})
            for i, n in enumerate(names):
                y = top + head + i
                one = d in ones.get(n, ())
                RS._draw_cell(ax, x, y, cell_w, 1,
                              {"text": "1" if one else "", "fill": None,
                               "ink": None, "bold": False, "align": "center",
                               "span": (1, 1)})
                if second and not one and any(
                        (s0.n_days - p) + d < gap for p in before.get(n, ())):
                    hatched += 1
                    ax.add_patch(Rectangle((x, y), cell_w, 1, facecolor="none",
                                           edgecolor=BLOCKED, hatch="////",
                                           linewidth=0, zorder=3))
    for i, n in enumerate(names):
        y = top + head + i
        RS._draw_cell(ax, 0.25, y, name_w - 0.25, 1,
                      {"text": n, "fill": None, "ink": None, "bold": False,
                       "align": "left", "span": (1, 1)})

    # the legend under the grid
    y = top + head + len(names) + 0.7
    ax.add_patch(Rectangle((0.25, y), cell_w, 1, facecolor="white",
                           edgecolor=RS.GRID, linewidth=0.6))
    ax.add_patch(Rectangle((0.25, y), cell_w, 1, facecolor="none",
                           edgecolor=BLOCKED, hatch="////", linewidth=0))
    ax.text(0.25 + cell_w + 0.3, y + 0.5,
            "Ruled out: less than %d days after that\nperson's last shift of "
            "%s." % (gap, earlier_sheet.strip()),
            ha="left", va="center", fontsize=RS.FONT, color="#222222",
            linespacing=1.3)
    RS._save(fig, out, 150)
    return hatched
