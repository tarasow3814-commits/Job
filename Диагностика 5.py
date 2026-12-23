# -*- coding: utf-8 -*-
"""Полная диагностика заливки на второй вкладке."""

import openpyxl

INPUT_FILE = r"c:\Users\m.tarasov\Desktop\Инспектор Excel файлов\Файл\ВАЖНО!!! Матрица Николаевский к переговорам_05.08.xlsx"
SHEET_NAME = "Корректировка ПИ 03.08"

wb = openpyxl.load_workbook(INPUT_FILE)
ws = wb[SHEET_NAME]

print("=" * 100)
print(f"ПОЛНАЯ ДИАГНОСТИКА ВКЛАДКИ: {SHEET_NAME!r}")
print("=" * 100)

# Считаем по всей вкладке
fill_types = {}
rgb_colors = {}
none_count = 0
solid_count = 0

for r in range(1, ws.max_row + 1):
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=r, column=c)
        ft = cell.fill.fill_type if cell.fill else None
        fill_types[ft] = fill_types.get(ft, 0) + 1

        if ft == 'solid':
            solid_count += 1
            rgb = None
            if cell.fill.start_color is not None:
                rgb = cell.fill.start_color.rgb
            rgb_colors[rgb] = rgb_colors.get(rgb, 0) + 1
        else:
            none_count += 1

print(f"Всего ячеек: {ws.max_row * ws.max_column}")
print(f"fill_type: {fill_types}")
print(f"solid: {solid_count}, none: {none_count}")
print(f"RGB заливок: {rgb_colors}")
print()

# Теперь — по столбцам-магазинам: сколько ячеек залито
print("=" * 100)
print("ЗАЛИВКА ПО СТОЛБЦАМ-МАГАЗИНАМ (E..BB, т.е. 5..58)")
print("=" * 100)
header = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]

for c in range(5, min(15, ws.max_column)):
    red = yellow = none = 0
    for r in range(2, ws.max_row + 1):
        cell = ws.cell(row=r, column=c)
        if cell.fill.fill_type == 'solid':
            rgb = cell.fill.start_color.rgb
            if rgb == 'FFFF0000':
                red += 1
            elif rgb == 'FFFFFF00':
                yellow += 1
            else:
                none += 1
        else:
            none += 1
    print(f"  столбец {c} ({header[c-1]!r}): "
          f"красных={red}, жёлтых={yellow}, без_заливки={none}")

print()
print("=" * 100)
print("ВЫБОРОЧНО: ЯЧЕЙКИ СТРОКИ 8, 9, 13 — СТОЛБЦЫ 5..15")
print("=" * 100)
for r in [8, 9, 13, 2]:
    print(f"\n--- строка {r} ---")
    for c in range(5, 16):
        cell = ws.cell(row=r, column=c)
        ft = cell.fill.fill_type if cell.fill else None
        rgb = None
        if ft == 'solid' and cell.fill.start_color is not None:
            rgb = cell.fill.start_color.rgb
        print(f"  ({r},{c}) value={cell.value!r}  fill_type={ft!r}  rgb={rgb!r}")