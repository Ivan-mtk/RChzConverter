# -*- coding: utf-8 -*-
"""Вставляет base64 логотипа Репрайсера в chz_csv_converter.py (иконка окна)."""
import base64
import re
from pathlib import Path

from PIL import Image

APP = Path(r"C:\Users\Professional\chz_csv_converter.py")
SRC = next(Path(r"C:\Users\Professional\desktop-tutorial").glob("*/web/img/logo.png"))

# уменьшаем до 64x64 — для иконки окна tk достаточно, файл остаётся компактным
im = Image.open(SRC).convert("RGBA").resize((64, 64), Image.LANCZOS)
buf = io_bytes = __import__("io").BytesIO()
im.save(buf, format="PNG")
b64 = base64.b64encode(buf.getvalue()).decode("ascii")
chunks = [b64[i:i + 76] for i in range(0, len(b64), 76)]
block = "_LOGO_B64 = (\n" + "\n".join(f'    b"{c}"' for c in chunks) + "\n)\n"

text = APP.read_text(encoding="utf-8")
new = re.sub(r"_LOGO_B64 = \(.*?\)\n", block, text, count=1, flags=re.S)
if new == text:
    raise SystemExit("маркер _LOGO_B64 не найден")
APP.write_text(new, encoding="utf-8")
print(f"вставлено: {len(b64)} символов b64 ({len(chunks)} строк), src={SRC.name}")
