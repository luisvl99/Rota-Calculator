#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Draws the picture GitHub shows when the repository is linked somewhere
(1280 x 640): the name, a one-line pitch, and example 01 before and after.

    python tools/social_preview.py                  # -> docs/social-preview.png
    python tools/social_preview.py other.png

examples/build_examples.py calls it after rebuilding the examples, so it never
shows a rota the program would no longer write.  GitHub does not read the file
from the repository: it is uploaded by hand in Settings > General > Social
preview.

Development only; needs matplotlib, like tools/render_sheet.py, which draws the
two sheets.
"""
import io
import os
import sys

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt                 # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import render_sheet                             # noqa: E402

NAME = "Rota-Calculator"
PITCH = ("Paint who cannot work in your Excel sheet. "
         "Get back a fair rota that keeps every rule.")

EXAMPLE = os.path.join(ROOT, "examples", "01-basic")
BEFORE = os.path.join(EXAMPLE, "Rota.xlsx")
AFTER = os.path.join(EXAMPLE, "Rota - NOVEMBER 26 (expected).xlsx")
BEFORE_TITLE = "Before: who cannot work, painted in"
AFTER_TITLE = "After: the shifts, shared out fairly"
SHEET = "November 26"
CELLS = "A2:Q14"            # the first fortnight: big enough to read the 1s

OUT = os.path.join(ROOT, "docs", "social-preview.png")

W, H = 1280, 640            # pixels, as GitHub asks
MARGIN = 48
GAP = 64                    # between the two sheets, where the arrow goes
HEADER = 140                # the name and the pitch; the sheets go below
BACKGROUND = "#EEF1F5"
INK = "#1F2328"
SOFT_INK = "#57606A"
ARROW = render_sheet.HIGHLIGHT


def sheet_image(sheet, title, dpi):
    """One sheet drawn by render_sheet, as an image array."""
    buf = io.BytesIO()
    render_sheet.draw(*sheet, out=buf, title=title, dpi=dpi)
    buf.seek(0)
    return plt.imread(buf)


def draw(out=OUT):
    sheets = [(render_sheet.read_sheet(path, SHEET, CELLS), title)
              for path, title in ((BEFORE, BEFORE_TITLE), (AFTER, AFTER_TITLE))]
    # One scale for both, chosen so the wider one fills its half exactly: the
    # cells match, and the pixels are pasted as drawn, never resampled.
    width = (W - 2 * MARGIN - GAP) // 2
    widest = max(sheet_image(s, t, 100).shape[1] for s, t in sheets)
    images = [sheet_image(s, t, 100.0 * width / widest) for s, t in sheets]
    height = max(img.shape[0] for img in images)
    top = HEADER + (H - HEADER - height) // 2

    fig = plt.figure(figsize=(W / 100.0, H / 100.0), dpi=100)
    fig.text(MARGIN / W, 1 - 78.0 / H, NAME, fontsize=40, fontweight="bold",
             color=INK, ha="left", va="baseline")
    fig.text(MARGIN / W, 1 - 122.0 / H, PITCH, fontsize=17, color=SOFT_INK,
             ha="left", va="baseline")
    for k, img in enumerate(images):
        fig.figimage(img, xo=MARGIN + k * (width + GAP),
                     yo=H - top - img.shape[0], origin="upper")
    fig.text(0.5, 1 - (top + height / 2.0) / H, u"→", fontsize=40,
             fontweight="bold", color=ARROW, ha="center", va="center")

    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    # No "Software" entry, as in render_sheet: the bytes only change when the
    # picture does.
    fig.savefig(out, dpi=100, facecolor=BACKGROUND,
                metadata={"Software": None})
    plt.close(fig)


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    out = argv[0] if argv else OUT
    draw(out)
    print("written: %s" % out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
