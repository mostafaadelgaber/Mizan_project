# -*- coding: utf-8 -*-
"""Regenerates the Mizan logo: Icon.ico, assets/icon_*.png, assets/logo.png, assets/logo.svg."""

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
BLUE, WHITE, MINT, INK = "#467E9F", "#FFFFFF", "#9BD0B9", "#1E293B"


def mark(size: int) -> Image.Image:
    """A level balance on a rounded tile; thicker strokes at small sizes so it stays readable."""
    s = 1024
    image = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(image)
    w = 84 if size <= 32 else 56
    d.rounded_rectangle((16, 16, s - 16, s - 16), radius=240, fill=BLUE)
    d.line((512, 250, 512, 780), fill=WHITE, width=w)
    d.line((340, 790, 684, 790), fill=WHITE, width=w)
    d.line((214, 330, 810, 330), fill=WHITE, width=w)
    d.ellipse((456, 186, 568, 298), fill=MINT)
    for x in (244, 780):
        if size > 32:
            d.line((x - 112, 560, x, 340, x + 112, 560), fill=WHITE, width=28, joint="curve")
        d.pieslice((x - 140, 440, x + 140, 700), 0, 180, fill=MINT)
    return image.resize((size, size), Image.LANCZOS)


def main() -> None:
    assets = ROOT / "assets"
    assets.mkdir(exist_ok=True)
    sizes = [16, 20, 24, 32, 40, 48, 64, 128, 256]
    images = [mark(n) for n in sizes]
    images[-1].save(ROOT / "Icon.ico", format="ICO", sizes=[(n, n) for n in sizes], append_images=images[:-1])
    for n in (32, 64, 256):
        mark(n).save(assets / f"icon_{n}.png")
    logo = Image.new("RGBA", (900, 280), (0, 0, 0, 0))
    logo.paste(mark(240), (20, 20))
    draw = ImageDraw.Draw(logo)
    font = ImageFont.truetype(str(assets / "Cairo.ttf"), 170)
    font.set_variation_by_name("Bold")
    draw.text((300, 140), "Mizan", font=font, fill=INK, anchor="lm")
    logo.save(assets / "logo.png")
    (assets / "logo.svg").write_text(
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1024 1024"><rect x="16" y="16" width="992" height="992" rx="240" fill="{BLUE}"/>'
        f'<path d="M512 250V780M340 790H684M214 330H810" stroke="{WHITE}" stroke-width="56" fill="none"/>'
        f'<path d="M132 560L244 340L356 560M668 560L780 340L892 560" stroke="{WHITE}" stroke-width="28" fill="none"/>'
        f'<path d="M104 570a140 130 0 0 0 280 0zM640 570a140 130 0 0 0 280 0z" fill="{MINT}"/>'
        f'<circle cx="512" cy="242" r="56" fill="{MINT}"/></svg>', encoding="utf-8")


if __name__ == "__main__":
    main()
