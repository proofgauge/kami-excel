"""Render a UTF-8 text file as a terminal-style PNG (developer helper)."""
import sys
import unicodedata

from PIL import Image, ImageDraw, ImageFont

FONTS = ["/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc"]


def main(src, dst):
    lines = open(src, encoding="utf-8").read().rstrip("\n").split("\n")
    font = next(ImageFont.truetype(f, 18) for f in FONTS if __import__("os").path.exists(f))
    cw, lh = 11, 26
    width = max(sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in ln) for ln in lines)
    img = Image.new("RGB", (width * cw + 40, len(lines) * lh + 40), (24, 26, 33))
    d = ImageDraw.Draw(img)
    for i, ln in enumerate(lines):
        x = 20
        for ch in ln:
            col = (235, 235, 235)
            if "NG" in ln and ch in "NG":
                col = (235, 235, 235)
            d.text((x, 20 + i * lh), ch, font=font, fill=col)
            x += cw * (2 if unicodedata.east_asian_width(ch) in "WF" else 1)
    img.save(dst)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
