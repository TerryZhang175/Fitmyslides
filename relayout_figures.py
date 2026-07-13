#!/usr/bin/env python3
"""
relayout_figures.py

Rescale and tile every picture on a slide so they fill the slide as fully as
possible, while preserving each picture's aspect ratio exactly.
No cropping, no distortion.

Method
------
Keep the pictures in their current reading order (top-to-bottom, left-to-right).
Enumerate every way of cutting that ordered list into consecutive ROWS
(2^(n-1) partitions). Within a row, all pictures share a common height, so the
row width is h * sum(aspect_i) + gaps; solve for the h that makes the row
exactly as wide as the usable area. If the resulting stack of rows is taller
than the usable height, shrink all rows by one uniform factor. Score each
partition by total picture area and keep the best.

Usage
-----
    pip install python-pptx

    # relayout slide 3, leave 1.0 inch at the top for the title
    python relayout_figures.py deck.pptx --slide 3 --top-reserve 1.0

    # relayout every slide that contains 2+ pictures
    python relayout_figures.py deck.pptx --all

    # write to a new file instead of overwriting
    python relayout_figures.py deck.pptx --slide 3 -o deck_tidy.pptx
"""

import argparse
import copy
from itertools import combinations
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu, Inches

EMU_PER_INCH = 914400


def row_partitions(n):
    """Every way of splitting an ordered list of n items into consecutive rows."""
    for k in range(1, n + 1):
        for cuts in combinations(range(1, n), k - 1):
            bounds = (0,) + cuts + (n,)
            yield [(bounds[i], bounds[i + 1]) for i in range(k)]


def solve_rows(aspects, rows, W, H, gap):
    """
    Fit `rows` into a W x H box with `gap` between neighbours.

    Returns (total_area, min_picture_area, row_heights) or None if infeasible.
    """
    k = len(rows)
    avail_h = H - (k - 1) * gap
    if avail_h <= 0:
        return None

    heights = []
    for start, end in rows:
        n_i = end - start
        avail_w = W - (n_i - 1) * gap
        if avail_w <= 0:
            return None
        heights.append(avail_w / sum(aspects[start:end]))

    # Rows are width-limited by construction. If the stack overflows vertically,
    # shrink everything by one uniform factor -- aspect ratios stay intact.
    sum_h = sum(heights)
    if sum_h > avail_h:
        f = avail_h / sum_h
        heights = [h * f for h in heights]

    area = 0.0
    min_area = float("inf")
    for (start, end), h in zip(rows, heights):
        for a in aspects[start:end]:
            pic_area = a * h * h
            area += pic_area
            min_area = min(min_area, pic_area)

    return area, min_area, heights


def place(pics, aspects, rows, heights, left0, top0, W, H, gap):
    """Write the solved geometry back onto the shapes. Centred both ways."""
    total_h = sum(heights) + (len(rows) - 1) * gap
    y = top0 + (H - total_h) / 2.0

    for (start, end), h in zip(rows, heights):
        widths = [aspects[i] * h for i in range(start, end)]
        row_w = sum(widths) + (end - start - 1) * gap
        x = left0 + (W - row_w) / 2.0

        for i, w in zip(range(start, end), widths):
            pic = pics[i]
            pic.left = Emu(int(round(x)))
            pic.top = Emu(int(round(y)))
            pic.width = Emu(int(round(w)))
            pic.height = Emu(int(round(h)))
            x += w + gap

        y += h + gap


def picture_aspect(pic, use_native):
    """Width / height. Native = from the embedded image, ignoring any distortion."""
    if use_native:
        px_w, px_h = pic.image.size
        return px_w / px_h
    return pic.width / pic.height


def relayout_slide(slide, slide_w, slide_h, margin, gap, top_reserve, use_native,
                   objective="balanced", manual_rows=None):
    pics = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    if len(pics) < 1:
        return 0

    # Reading order: current top, then current left.
    pics.sort(key=lambda s: (s.top, s.left))
    aspects = [picture_aspect(p, use_native) for p in pics]
    n = len(pics)

    left0 = margin
    top0 = margin + top_reserve
    W = slide_w - 2 * margin
    H = slide_h - 2 * margin - top_reserve
    if W <= 0 or H <= 0:
        raise ValueError("margin / top-reserve leave no usable area")

    if manual_rows:
        if sum(manual_rows) != n:
            raise ValueError(f"--rows sums to {sum(manual_rows)} but the slide has "
                             f"{n} pictures")
        rows, s = [], 0
        for c in manual_rows:
            rows.append((s, s + c))
            s += c
        got = solve_rows(aspects, rows, W, H, gap)
        if got is None:
            raise ValueError("that row split does not fit -- try a smaller --gap")
        area, min_area, heights = got
    else:
        best = None
        for cand in row_partitions(n):
            got = solve_rows(aspects, cand, W, H, gap)
            if got is None:
                continue
            a, m, hs = got
            score = a if objective == "area" else m
            if best is None or score > best[0]:
                best = (score, cand, hs, a)
        if best is None:
            raise ValueError("no feasible layout -- try a smaller --gap")
        _, rows, heights, area = best

    place(pics, aspects, rows, heights, left0, top0, W, H, gap)

    fill = area / (W * H)
    shape = "+".join(str(e - s) for s, e in rows)
    spread = max(heights) / min(heights)
    print(f"  {n} pictures -> rows [{shape}], area fill {fill:.1%}, "
          f"row-height spread {spread:.2f}x")
    return n


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx", type=Path)
    ap.add_argument("--slide", type=int, help="1-indexed slide number")
    ap.add_argument("--all", action="store_true",
                    help="process every slide with 2 or more pictures")
    ap.add_argument("-o", "--out", type=Path, help="output file (default: in place)")
    ap.add_argument("--margin", type=float, default=0.3,
                    help="slide margin, inches (default 0.3)")
    ap.add_argument("--gap", type=float, default=0.12,
                    help="spacing between pictures, inches (default 0.12)")
    ap.add_argument("--top-reserve", type=float, default=0.0,
                    help="inches kept clear at the top for a title (default 0)")
    ap.add_argument("--native-aspect", action="store_true",
                    help="use the embedded image's true aspect ratio, undoing any "
                         "distortion already applied on the slide")
    ap.add_argument("--objective", choices=["balanced", "area"], default="balanced",
                    help="balanced (default): maximise the SMALLEST picture, so every "
                         "figure ends up at a similar scale. area: maximise TOTAL "
                         "picture area, which packs more ink but can leave one row "
                         "much larger than another.")
    ap.add_argument("--rows", type=str,
                    help="force an exact row split, e.g. --rows 3,3,3 . Overrides "
                         "--objective. Must sum to the number of pictures.")
    args = ap.parse_args()

    if not args.slide and not args.all:
        ap.error("give --slide N or --all")

    manual_rows = None
    if args.rows:
        manual_rows = [int(v) for v in args.rows.replace(" ", ",").split(",") if v]

    prs = Presentation(str(args.pptx))
    sw, sh = prs.slide_width, prs.slide_height
    margin = int(args.margin * EMU_PER_INCH)
    gap = int(args.gap * EMU_PER_INCH)
    top_reserve = int(args.top_reserve * EMU_PER_INCH)

    if args.all:
        targets = list(enumerate(prs.slides, start=1))
    else:
        targets = [(args.slide, prs.slides[args.slide - 1])]

    for num, slide in targets:
        n_pics = sum(1 for s in slide.shapes
                     if s.shape_type == MSO_SHAPE_TYPE.PICTURE)
        if args.all and n_pics < 2:
            continue
        print(f"slide {num}:")
        relayout_slide(slide, sw, sh, margin, gap, top_reserve, args.native_aspect,
                       objective=args.objective, manual_rows=manual_rows)

    out = args.out or args.pptx
    prs.save(str(out))
    print(f"saved -> {out}")


if __name__ == "__main__":
    main()
