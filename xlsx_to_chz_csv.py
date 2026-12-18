# -*- coding: utf-8 -*-
"""Акт приемки WB (xlsx) -> CSV для загрузки КИ в УПД (Честный Знак, ЭДО Лайт).

Формат (docs.crpt.ru, шаблон «Загрузка КИ в УПД из CSV»):
  1: № товарной позиции
  2: наименование (пусто)
  3: цена (пусто)
  4: количество
  5: ОКЕИ (796 = штуки)
  6: НДС (пусто)
  7: тип КИ («КИЗ»)
  8+: каждый КИЗ в отдельном поле; коды со спецсимволами " , ' < > &
      оборачиваются в двойные кавычки, внутренние " удваиваются.
Кодировка UTF-8 с BOM, разделитель запятая, перевод строки CRLF.

Использование:
  python xlsx_to_chz_csv.py <акт.xlsx> [выходной.csv]
"""
import io
import re
import sys
from pathlib import Path

import openpyxl

OKEI = "796"       # единица измерения, штуки (колонка 5)
KIZ_TYPE = "КИЗ"   # тип КИ (колонка 7)
SPECIALS = set('",\'<>&')


def read_kiz(xlsx_path: Path) -> tuple[list[str], int]:
    """Возвращает (список КИЗ, заявленное в акте количество)."""
    # read_only тут не используется: часть актов WB отдаёт битую dimension-информацию
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    # строка «Итого» есть не во всех актах
    total = None
    for r in rows:
        if r and r[0] == "Итого":
            total = int(r[8])
            break

    kiz = []
    qty = 0
    for r in rows:
        if r and isinstance(r[0], (int, float)) and r[6]:
            kiz.append(str(r[6]).strip())
            qty += int(r[8]) if isinstance(r[8], (int, float)) else 1

    if total is None:
        total = qty
    return kiz, total


def esc(code: str) -> str:
    """Экранирование КИЗ по правилу ЧЗ."""
    if any(c in SPECIALS for c in code):
        return '"' + code.replace('"', '""') + '"'
    return code


def main() -> None:
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    xlsx_path = Path(sys.argv[1])
    out_path = Path(sys.argv[2]) if len(sys.argv) > 2 else \
        xlsx_path.with_name("chz_upd_" + xlsx_path.stem.split("-")[-1] + ".csv")

    kiz, declared_total = read_kiz(xlsx_path)
    print(f"акт: {xlsx_path.name}")
    print(f"КИЗ: {len(kiz)}, уникальных: {len(set(kiz))}, «Итого»/сумма: {declared_total}")

    # --- проверки ---
    assert len(kiz) == declared_total, "количество КИЗ != «Итого» в акте"
    assert len(kiz) == len(set(kiz)), "есть дубликаты КИЗ"
    bad = [k for k in kiz if len(k) != 24 or not re.fullmatch(r"01\d{14}[!-~]{8}", k)]
    assert not bad, f"подозрительные КИЗ: {bad[:5]}"

    qty = str(declared_total)
    # экранирование вручную: csv.writer не квотирует ' < > &, а ЧЗ того требует
    parts = ["1", "", "", qty, OKEI, "", KIZ_TYPE] + [esc(c) for c in kiz]
    data = ",".join(parts) + "\r\n"

    out_path.write_bytes(b"\xef\xbb\xbf" + data.encode("utf-8"))
    print(f"записан: {out_path} ({out_path.stat().st_size} байт)")
    print("шапка:", ",".join(parts[:7]))


if __name__ == "__main__":
    main()
