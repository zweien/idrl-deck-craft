"""Stitch rendered slide PNG previews into a single labeled visual-audit Contact Sheet (Pillow).

Allows rapid whole-deck visual scanning for rhythm, density, contrast, and layout anomalies
before zooming into individual slides.

Usage:
    python scripts/make_contact_sheet.py --slides-dir ./previews --output ./contact-sheet.png [--cols 4]
"""

from __future__ import annotations

import argparse
import math
import re
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

SLIDE_RE = re.compile(r"slide-(\d+)\.png$", re.IGNORECASE)


def load_font(size: int):
    for candidate in (
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ):
        if Path(candidate).is_file():
            try:
                return ImageFont.truetype(candidate, size)
            except Exception:
                pass
    return ImageFont.load_default()


def build_contact_sheet(slides_dir: Path, output: Path, cols: int = 0, thumb_w: int = 440, title: str = "") -> Path:
    files = []
    for p in slides_dir.glob("slide-*.png"):
        m = SLIDE_RE.search(p.name)
        if m:
            files.append((int(m.group(1)), p))
    files.sort(key=lambda x: x[0])
    if not files:
        raise FileNotFoundError(f"No slide-*.png files found in {slides_dir}")

    n = len(files)
    if cols <= 0:
        cols = 2 if n <= 4 else (3 if n <= 9 else (4 if n <= 20 else 6))
    rows = math.ceil(n / cols)

    thumb_h = int(round(thumb_w * 9 / 16))
    pad = 18
    label_h = 28
    header_h = 56
    cell_w = thumb_w
    cell_h = thumb_h + label_h

    sheet_w = pad + cols * (cell_w + pad)
    sheet_h = header_h + pad + rows * (cell_h + pad)

    canvas = Image.new("RGB", (sheet_w, sheet_h), (245, 248, 252))
    draw = ImageDraw.Draw(canvas)

    # IDRL Navy top header bar
    draw.rectangle([0, 0, sheet_w, header_h], fill=(32, 54, 99))
    draw.rectangle([0, header_h - 4, sheet_w, header_h], fill=(86, 192, 229))
    f_head = load_font(20)
    f_lbl = load_font(14)
    banner = title or f"IDRL Deck Visual Audit Contact Sheet ({n} slides)"
    draw.text((pad, 14), banner, fill=(255, 255, 255), font=f_head)

    for idx, (slide_no, img_path) in enumerate(files):
        r, c = divmod(idx, cols)
        x = pad + c * (cell_w + pad)
        y = header_h + pad + r * (cell_h + pad)
        # Card frame
        draw.rectangle([x - 1, y - 1, x + cell_w + 1, y + cell_h + 1], fill=(255, 255, 255), outline=(220, 228, 239))
        with Image.open(img_path) as im:
            resized = im.convert("RGB").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
            canvas.paste(resized, (x, y))
        draw.rectangle([x, y + thumb_h, x + cell_w, y + cell_h], fill=(237, 243, 250))
        draw.text((x + 10, y + thumb_h + 5), f"P{slide_no:02d}", fill=(32, 54, 99), font=f_lbl)

    output.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(str(output), format="PNG", optimize=True)
    print(f"Built visual contact sheet ({n} slides, {cols}x{rows} grid, {sheet_w}x{sheet_h}): {output}")
    return output


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--slides-dir", required=True, type=Path, help="Folder containing slide-01.png .. slide-NN.png")
    parser.add_argument("--output", required=True, type=Path, help="Output contact-sheet PNG path")
    parser.add_argument("--cols", type=int, default=0, help="Number of columns (0 = auto)")
    parser.add_argument("--thumb-width", type=int, default=440, help="Thumbnail width in pixels (default 440)")
    parser.add_argument("--title", default="", help="Optional header title")
    args = parser.parse_args()
    build_contact_sheet(args.slides_dir, args.output, cols=args.cols, thumb_w=args.thumb_width, title=args.title)


if __name__ == "__main__":
    main()
