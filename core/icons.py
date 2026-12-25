# -*- coding: utf-8 -*-
"""Small line icons drawn with Pillow, so they look the same on every Windows version."""

import customtkinter as ctk
from PIL import Image, ImageDraw

_S = 4  # supersampling; shapes are described on a 24x24 grid
_SHAPES = {
    "dashboard": [("r", 3, 3, 10, 12), ("r", 14, 3, 21, 8), ("r", 14, 12, 21, 21), ("r", 3, 16, 10, 21)],
    "diff": [("p", 6, 3, 14, 3, 19, 8, 19, 21, 6, 21, 6, 3), ("l", 12.5, 9, 12.5, 14), ("l", 12.5, 17.5, 12.5, 18)],
    "matched": [("p", 6, 3, 14, 3, 19, 8, 19, 21, 6, 21, 6, 3), ("l", 9, 14.5, 11.5, 17), ("l", 11.5, 17, 16, 11.5)],
    "monthly": [("l", 4, 3, 4, 21), ("l", 4, 21, 21, 21), ("l", 9, 17, 9, 12), ("l", 14, 17, 14, 7), ("l", 19, 17, 19, 10)],
    "log": [("l", 8, 6, 21, 6), ("l", 8, 12, 21, 12), ("l", 8, 18, 21, 18), ("l", 3, 6, 4, 6), ("l", 3, 12, 4, 12), ("l", 3, 18, 4, 18)],
    "matcher": [("l", 12, 4, 12, 20), ("l", 8, 20, 16, 20), ("l", 5, 7, 19, 7), ("p", 5, 7, 2, 14, 8, 14, 5, 7), ("p", 19, 7, 16, 14, 22, 14, 19, 7)],
    "renamer": [("p", 4, 20, 5, 15, 16, 4, 20, 8, 9, 19, 4, 20), ("l", 14, 6, 18, 10)],
    "sorter": [("r", 3, 4, 21, 20), ("l", 3, 10, 21, 10), ("l", 3, 15, 21, 15), ("l", 9, 4, 9, 20)],
    "theme": [("e", 4, 4, 20, 20), ("l", 12, 4, 12, 20), ("l", 15, 6, 15, 18), ("l", 18, 8.5, 18, 15.5)],
    "exit": [("l", 12, 3, 12, 11), ("a", 4, 5, 20, 21, -50, 230)],
}


def _draw(name: str, color: str) -> Image.Image:
    image = Image.new("RGBA", (24 * _S, 24 * _S), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    width = int(1.8 * _S)
    for shape, *v in _SHAPES[name]:
        v = [x * _S for x in v] if shape != "a" else [x * _S for x in v[:4]] + v[4:]
        if shape == "r":
            draw.rounded_rectangle(v, radius=2 * _S, outline=color, width=width)
        elif shape == "e":
            draw.ellipse(v, outline=color, width=width)
        elif shape == "a":
            draw.arc(v[:4], v[4], v[5], fill=color, width=width)
        else:
            draw.line(v, fill=color, width=width, joint="curve")
    return image


def icon(name: str, light: str = "#64748B", dark: str = "#B7C6D5", size: int = 20) -> ctk.CTkImage:
    return ctk.CTkImage(_draw(name, light), _draw(name, dark), size=(size, size))
