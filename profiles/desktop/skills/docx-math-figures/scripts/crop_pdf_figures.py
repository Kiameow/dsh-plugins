"""Crop figure panels out of a PDF, using the captions as anchors.

Works for single-column and two-column layouts: the caption's horizontal extent
decides which column the figure belongs to, and the whitespace gap above the
caption decides where the figure starts.

Usage::

    python crop_pdf_figures.py paper.pdf figs            # all 图N captions
    python crop_pdf_figures.py paper.pdf figs --only 3,7 # just those
    python crop_pdf_figures.py paper.pdf figs --contact  # + contact sheet

Prints one line per figure: number, page, column, clip rectangle, pixel size,
and the output path. Always open the contact sheet once before trusting the set.
"""

from __future__ import annotations

import argparse
import os
import re
import sys

try:
    import pymupdf
except ImportError:  # older wheels expose the same API as fitz
    import fitz as pymupdf  # type: ignore

DETECT_DPI = 150
OUT_DPI = 300
CAP_RE = re.compile(r"^\s*图\s*(\d+)\s*")
FULL = (46.0, 555.0)
LEFT = (46.0, 300.0)
RIGHT = (302.0, 556.0)


def find_captions(page):
    """Return [(number, caption_block)] for 图N blocks followed by a Fig. block."""
    blocks = page.get_text("blocks")
    caps = []
    for i, block in enumerate(blocks):
        text = block[4].strip().replace("\n", " ")
        match = CAP_RE.match(text)
        if not match:
            continue
        nxt = blocks[i + 1][4].strip() if i + 1 < len(blocks) else ""
        if nxt.startswith("Fig"):
            caps.append((int(match.group(1)), block))
    return caps


def column_of(caption_block) -> tuple[str, tuple[float, float]]:
    """Classify the caption as left column, right column, or full width."""
    if caption_block[0] >= 300:
        return "R", RIGHT
    if caption_block[2] <= 300:
        return "L", LEFT
    return "F", FULL


def rows_ink(page, x0, x1, ytop, ybot, dpi=DETECT_DPI):
    """Ink pixel count per text row inside a rectangle (grayscale)."""
    pix = page.get_pixmap(dpi=dpi, clip=pymupdf.Rect(x0, ytop, x1, ybot), colorspace=pymupdf.csGRAY)
    width, height, stride = pix.width, pix.height, pix.stride
    data = pix.samples
    counts = []
    for y in range(height):
        base = y * stride
        c = 0
        for x in range(width):
            if data[base + x] < 200:
                c += 1
        counts.append(c)
    return counts, dpi / 72.0


def ink_bbox(page, x0, x1, y0, y1, dpi=DETECT_DPI):
    """Pixel-tight bounding box of ink inside a rectangle, in PDF points."""
    pix = page.get_pixmap(dpi=dpi, clip=pymupdf.Rect(x0, y0, x1, y1), colorspace=pymupdf.csGRAY)
    width, height, stride = pix.width, pix.height, pix.stride
    data = pix.samples
    minx, maxx, miny, maxy = width, -1, height, -1
    for y in range(height):
        base = y * stride
        for x in range(width):
            if data[base + x] < 200:
                if x < minx:
                    minx = x
                if x > maxx:
                    maxx = x
                if y < miny:
                    miny = y
                if y > maxy:
                    maxy = y
    if maxx < 0:
        return None
    scale = 72.0 / dpi
    return (x0 + minx * scale, y0 + miny * scale, x0 + (maxx + 1) * scale, y0 + (maxy + 1) * scale)


def band_above(page, x0, x1, caption_top, header_bottom=78.0, max_gap_pt=9.0):
    """Return (band_top, band_bottom) holding only the figure above a caption.

    Scans rows upward from the caption and stops at the first whitespace gap
    wider than ``max_gap_pt``: inside a figure the gaps are small, between the
    figure and the surrounding prose they are not.
    """
    counts, scale = rows_ink(page, x0, x1, header_bottom, caption_top, DETECT_DPI)
    r = len(counts) - 1
    while r > 0 and counts[r] == 0:
        r -= 1
    bottom = header_bottom + (r + 1) / scale
    gap, top, i = 0, r, r
    limit = int(max_gap_pt * scale)
    while i > 0:
        if counts[i] > 0:
            top, gap = i, 0
        else:
            gap += 1
            if gap > limit:
                break
        i -= 1
    return header_bottom + top / scale, bottom


def crop_figures(pdf_path, out_dir, only=None, dpi=OUT_DPI, verbose=True):
    """Crop every captioned figure and return [(number, page, path, size)]."""
    doc = pymupdf.open(pdf_path)
    os.makedirs(out_dir, exist_ok=True)
    results = []
    for page_index in range(len(doc)):
        page = doc[page_index]
        for number, caption in find_captions(page):
            if only and number not in only:
                continue
            col, (x0, x1) = column_of(caption)
            top, bottom = band_above(page, x0, x1, caption[1])
            bbox = ink_bbox(page, x0, x1, max(60.0, top - 2), bottom + 2)
            if bbox is None:
                if verbose:
                    print(f"图{number} p{page_index + 1} col={col}: empty band, skipped")
                continue
            clip = pymupdf.Rect(x0, max(60.0, bbox[1] - 3), x1, min(bottom + 2, caption[1] - 1.5))
            path = os.path.join(out_dir, f"fig{number:02d}.png")
            pix = page.get_pixmap(dpi=dpi, clip=clip)
            pix.save(path)
            if verbose:
                print(
                    f"图{number} p{page_index + 1} col={col} "
                    f"clip=({clip.x0:.0f},{clip.y0:.1f},{clip.x1:.0f},{clip.y1:.1f}) "
                    f"px={pix.width}x{pix.height} -> {path}"
                )
            results.append((number, page_index + 1, path, (pix.width, pix.height)))
    return results


def contact_sheet(paths, out_path, cols=3, cell=(520, 400)):
    """Tile cropped figures into one image so a human can check them at a glance."""
    from PIL import Image, ImageDraw, ImageFont

    rows = (len(paths) + cols - 1) // cols
    cw, ch = cell
    sheet = Image.new("RGB", (cols * cw, rows * (ch + 24)), "white")
    draw = ImageDraw.Draw(sheet)
    font = None
    for candidate in (r"C:\Windows\Fonts\simhei.ttf", r"C:\Windows\Fonts\msyh.ttc"):
        if os.path.exists(candidate):
            try:
                font = ImageFont.truetype(candidate, 20)
                break
            except OSError:
                pass
    for k, path in enumerate(paths):
        im = Image.open(path).convert("RGB")
        im.thumbnail((cw - 10, ch - 10), Image.LANCZOS)
        cx, cy = (k % cols) * cw, (k // cols) * (ch + 24)
        sheet.paste(im, (cx + (cw - im.width) // 2, cy + (ch - im.height) // 2))
        if font:
            draw.text((cx + 6, cy + ch + 2), os.path.basename(path), fill="red", font=font)
        draw.rectangle([cx, cy, cx + cw - 1, cy + ch + 23], outline=(200, 200, 200))
    sheet.save(out_path)
    return out_path


def main(argv=None):
    ap = argparse.ArgumentParser(description="Crop figures out of a PDF by caption.")
    ap.add_argument("pdf")
    ap.add_argument("out_dir")
    ap.add_argument("--only", default="", help="comma separated figure numbers")
    ap.add_argument("--dpi", type=int, default=OUT_DPI)
    ap.add_argument("--contact", action="store_true", help="also write out_dir/contact.png")
    args = ap.parse_args(argv)
    only = {int(x) for x in args.only.split(",") if x.strip()} or None
    results = crop_figures(args.pdf, args.out_dir, only=only, dpi=args.dpi)
    if args.contact and results:
        target = contact_sheet([r[2] for r in results], os.path.join(args.out_dir, "contact.png"))
        print("contact sheet ->", target)
    print(f"cropped {len(results)} figure(s)")
    return 0 if results else 1


if __name__ == "__main__":
    sys.exit(main())
