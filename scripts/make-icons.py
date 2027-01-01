#!/usr/bin/env python3
"""Rasterize the firm scales-of-justice mark into Office ribbon icons."""
from pathlib import Path

from PIL import Image, ImageDraw

NAVY = (0x1F, 0x2A, 0x44, 255)
GOLD = (0xC9, 0xA2, 0x27, 255)
WHITE = (255, 255, 255, 255)


def draw_scales(draw: ImageDraw.ImageDraw, size: int, color: tuple[int, int, int, int]) -> None:
    s = size / 100.0
    def xy(x: float, y: float) -> tuple[float, float]:
        return (x * s, (y - 2) * s)

    # Circle at top
    r = 5.5 * s
    cx, cy = xy(50, 9)
    draw.ellipse((cx - r, cy - r, cx + r, cy + r), fill=color)
    # Stem
    draw.rectangle([xy(47, 12), xy(53, 82)], fill=color)
    # Beam
    draw.rounded_rectangle([xy(12, 21), xy(88, 26.5)], radius=max(1, int(2.75 * s)), fill=color)
    for px in (17, 83):
        x, y = xy(px, 23.75)
        rr = 4 * s
        draw.ellipse((x - rr, y - rr, x + rr, y + rr), fill=color)
    # Chains
    width = max(1, int(3.2 * s))
    draw.line([xy(17, 26), xy(5.5, 59)], fill=color, width=width)
    draw.line([xy(17, 26), xy(28.5, 59)], fill=color, width=width)
    draw.line([xy(83, 26), xy(71.5, 59)], fill=color, width=width)
    draw.line([xy(83, 26), xy(94.5, 59)], fill=color, width=width)
    # Pans
    draw.pieslice([xy(3, 49), xy(31, 71)], 0, 180, fill=color)
    draw.pieslice([xy(69, 49), xy(97, 71)], 0, 180, fill=color)
    # Base
    draw.rounded_rectangle([xy(35, 82), xy(65, 87)], radius=max(1, int(s)), fill=color)
    draw.rounded_rectangle([xy(26, 89), xy(74, 95.5)], radius=max(1, int(1.2 * s)), fill=color)


def write_icon(path: Path, size: int) -> None:
    img = Image.new("RGBA", (size, size), NAVY)
    draw = ImageDraw.Draw(img)
    margin = max(1, size // 16)
    draw.rectangle((0, 0, size - 1, size - 1), outline=GOLD, width=margin)
    inner = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    inner_draw = ImageDraw.Draw(inner)
    draw_scales(inner_draw, size, GOLD)
    img = Image.alpha_composite(img, inner)
    img.save(path)


def main() -> None:
    root = Path(__file__).resolve().parents[1]
    out = root / "public" / "icons"
    out.mkdir(parents=True, exist_ok=True)
    for size in (16, 32, 64, 80, 128):
        write_icon(out / f"icon-{size}.png", size)
    fav = Image.open(out / "icon-32.png")
    fav.save(root / "public" / "favicon.ico")
    branding = root / "public" / "branding"
    branding.mkdir(parents=True, exist_ok=True)


if __name__ == "__main__":
    main()
