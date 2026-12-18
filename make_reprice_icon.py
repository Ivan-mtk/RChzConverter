# -*- coding: utf-8 -*-
"""Собирает .ico из логотипа Репрайсера (logo.png из проекта радар-селлер)."""
from pathlib import Path

from PIL import Image

SRC = next(Path(r"C:\Users\Professional\desktop-tutorial").glob("*/web/img/logo.png"))
OUT = Path(r"C:\Users\Professional\reprice_logo.ico")

im = Image.open(SRC).convert("RGBA")
sizes = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
im.save(OUT, format="ICO", sizes=sizes)
chk = Image.open(OUT)
print(f"src: {SRC} ({im.size[0]}x{im.size[1]})")
print(f"saved: {OUT} ({OUT.stat().st_size} bytes), sizes: {sorted(chk.info['sizes'])}")
