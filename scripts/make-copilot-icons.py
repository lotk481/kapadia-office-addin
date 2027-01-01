"""Create the Copilot package icons required by the Microsoft 365 app manifest."""

from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "copilot"


def scales(draw: ImageDraw.ImageDraw, box: tuple[int, int, int, int], color: tuple[int, int, int, int], width: int) -> None:
    left, top, right, bottom = box
    cx = (left + right) // 2
    beam_y = top + (bottom - top) // 5
    base_y = bottom - (bottom - top) // 8
    draw.ellipse((cx - width, top, cx + width, top + width * 2), fill=color)
    draw.rectangle((cx - width // 2, top + width, cx + width // 2, base_y), fill=color)
    draw.rectangle((left, beam_y, right, beam_y + width), fill=color)
    draw.line((left + width, beam_y, left + width, base_y - width * 3), fill=color, width=max(1, width // 2))
    draw.line((right - width, beam_y, right - width, base_y - width * 3), fill=color, width=max(1, width // 2))
    draw.pieslice((left, base_y - width * 6, left + width * 4, base_y), 0, 180, fill=color)
    draw.pieslice((right - width * 4, base_y - width * 6, right, base_y), 0, 180, fill=color)
    draw.rectangle((cx - width * 3, base_y, cx + width * 3, min(bottom, base_y + width)), fill=color)


def main() -> None:
    color = Image.new("RGBA", (192, 192), (31, 42, 68, 255))
    scales(ImageDraw.Draw(color), (36, 28, 156, 164), (201, 162, 39, 255), 8)
    color.save(OUT / "color.png")

    outline = Image.new("RGBA", (32, 32), (0, 0, 0, 0))
    scales(ImageDraw.Draw(outline), (4, 3, 28, 29), (255, 255, 255, 255), 2)
    outline.save(OUT / "outline.png")


if __name__ == "__main__":
    main()
