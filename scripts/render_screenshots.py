"""Turn PDF exports of workbook sheets into PNG screenshots for the README and the report.

Export each sheet from Excel first (select the sheet, File > Save As > PDF, "selected sheet" only), for
example Dashboard.pdf and Assumptions.pdf. This script renders the first page of each PDF at 160 dpi,
trims the white margin and saves visuals/excel_<sheet>.png.

Usage: python scripts/render_screenshots.py Dashboard.pdf Assumptions.pdf [--dpi 160]
"""
import argparse
from pathlib import Path

import numpy as np
import pymupdf

import common as C

MARGIN_PX = 12  # white border kept around the trimmed content


def content_box(pix: pymupdf.Pixmap) -> pymupdf.IRect:
    """Bounding box of the non-white pixels of a rendered page (plus a small margin)."""
    img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    ys, xs = np.nonzero((img < 245).any(axis=2))
    if ys.size == 0:
        return pymupdf.IRect(0, 0, pix.width, pix.height)
    return pymupdf.IRect(max(int(xs.min()) - MARGIN_PX, 0), max(int(ys.min()) - MARGIN_PX, 0),
                         min(int(xs.max()) + MARGIN_PX, pix.width), min(int(ys.max()) + MARGIN_PX, pix.height))


def render(pdf: Path, dpi: int) -> Path:
    with pymupdf.open(pdf) as doc:
        page = doc[0]
        pix = page.get_pixmap(dpi=dpi, alpha=False, colorspace=pymupdf.csRGB)
        box = content_box(pix)
        scale = dpi / 72
        clip = pymupdf.Rect(box.x0 / scale, box.y0 / scale, box.x1 / scale, box.y1 / scale)
        out = C.VISUALS / f"excel_{pdf.stem.lower().replace(' ', '_')}.png"
        page.get_pixmap(dpi=dpi, alpha=False, clip=clip, colorspace=pymupdf.csRGB).save(out)
    return out


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("pdfs", nargs="+", type=Path)
    ap.add_argument("--dpi", type=int, default=160)
    args = ap.parse_args()
    C.VISUALS.mkdir(exist_ok=True)
    for pdf in args.pdfs:
        out = render(pdf, args.dpi)
        print(f"render_screenshots: {pdf.name} -> {out.relative_to(C.ROOT)}")


if __name__ == "__main__":
    main()
