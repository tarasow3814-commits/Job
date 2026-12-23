# -*- coding: utf-8 -*-
"""
Инспектор Excel: группировка столбцов.

Две вкладки обрабатываются РАЗНЫМИ правилами:
  1) 'Марица сеть 24.07'      — группировка ПО ЗНАЧЕНИЯМ (0/1).
  2) 'Корректировка ПИ 03.08' — группировка ПО ЭФФЕКТИВНЫМ ЗНАЧЕНИЯМ:
       красная/жёлтая заливка -> инверсия 0<->1
       без заливки            -> значение как есть

Внутри каждой вкладки столбцы группируются по полному совпадению
вектора значений. Группы сортируются по убыванию размера: 7, 6, 5, 4, ...

Дополнительно: ячейки данных каждой группы подсвечиваются
неброским (пастельным) цветом фона.

ВАЖНО: во вкладках с режимом 'effective' (там, где есть красная/жёлтая
заливка) исходное выделение НЕ перетирается — групповая подсветка
накладывается только на ячейки без красной/жёлтой заливки.
"""

import os
import sys
from collections import defaultdict

import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

# ============================ НАСТРОЙКИ ============================
INPUT_FILE = r"c:\Users\m.tarasov\Desktop\Инспектор Excel файлов\Файл\ВАЖНО!!! Матрица Николаевский к переговорам_05.08.xlsx"
OUTPUT_FILE = r"c:\Users\m.tarasov\Desktop\Инспектор Excel файлов\Файл\ВАЖНО!!! Матрица Николаевский к переговорам_05.08_СГРУППИРОВАНО.xlsx"

# Какие вкладки и по какой логике обрабатываем.
# mode = 'value'    -> по значениям ячеек
# mode = 'effective'-> по эффективным значениям (с инверсией по заливке)
SHEETS_CONFIG = {
    "Марица сеть 24.07":      "value",
    "Корректировка ПИ 03.08": "effective",
}

KEY_COLS_COUNT = 4
RED_RGB = 'FFFF0000'
YELLOW_RGB = 'FFFFFF00'

LOG_FILE = os.path.splitext(OUTPUT_FILE)[0] + "_log.txt"

# Неброские (пастельные) цвета для подсветки групп.
# Порядок цветов соответствует порядку групп (по убыванию размера).
GROUP_FILL_COLORS = [
    "FFF2F2F2",  # очень светло-серый
    "FFFDF2E0",  # светло-персиковый
    "FFEAF3E1",  # светло-салатовый
    "FFE3EEF7",  # светло-голубой
    "FFF3E8F5",  # светло-сиреневый
    "FFFBF0E3",  # светло-бежевый
    "FFE8F4F4",  # светло-бирюзовый
    "FFF7E9EC",  # светло-розовый
    "FFEDEDF7",  # светло-лавандовый
    "FFEFF6E6",  # светло-оливковый
    "FFF6F0E6",  # светло-песочный
    "FFE6F0EA",  # светло-мятный
]
# ==================================================================

_log_buffer = []


def log(msg=""):
    print(msg)
    _log_buffer.append(msg)


def _normalize_rgb(rgb):
    """Приводит RGB к виду 'RRGGBB' (без альфы), либо None."""
    if rgb is None:
        return None
    if isinstance(rgb, str):
        rgb = rgb.upper()
        if len(rgb) == 8:
            rgb = rgb[2:]
        return rgb
    return None


def get_solid_fill_rgb(cell):
    """Возвращает 'RRGGBB' сплошной заливки ячейки или None."""
    fill = cell.fill
    if fill is None or fill.fill_type != 'solid':
        return None

    rgb = None
    if fill.start_color is not None and fill.start_color.rgb is not None:
        rgb = fill.start_color.rgb
    elif fill.fgColor is not None and fill.fgColor.rgb is not None:
        rgb = fill.fgColor.rgb

    return _normalize_rgb(rgb)


def is_colored(cell):
    """True, если ячейка залита красным или жёлтым."""
    rgb = get_solid_fill_rgb(cell)
    if rgb is None:
        return False

    red = _normalize_rgb(RED_RGB)
    yellow = _normalize_rgb(YELLOW_RGB)
    return rgb in (red, yellow)


def value_only(cell):
    """Значение ячейки как 0/1/None (для вкладки 'Марица сеть 24.07')."""
    v = cell.value
    if v is None:
        return None
    try:
        iv = int(v)
    except (ValueError, TypeError):
        return None
    if iv in (0, 1):
        return iv
    return None


def effective_value(cell):
    """Эффективное значение (для вкладки 'Корректировка ПИ 03.08')."""
    v = cell.value
    if v is None:
        return None
    try:
        iv = int(v)
    except (ValueError, TypeError):
        return None
    if iv not in (0, 1):
        return None

    if is_colored(cell):
        return 1 - iv
    return iv


def column_signature(ws, col_idx, first_data_row, last_data_row, mode):
    """Сигнатура столбца в зависимости от режима вкладки."""
    sig = []
    for row in range(first_data_row, last_data_row + 1):
        cell = ws.cell(row=row, column=col_idx)
        if mode == 'effective':
            sig.append(effective_value(cell))
        else:
            sig.append(value_only(cell))
    return tuple(sig)


def copy_cell_style(src_cell, dst_cell):
    if src_cell.has_style:
        dst_cell.font = src_cell.font.copy()
        dst_cell.border = src_cell.border.copy()
        dst_cell.fill = src_cell.fill.copy()
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = src_cell.protection.copy()
        dst_cell.alignment = src_cell.alignment.copy()


def get_group_fill(group_index):
    """Возвращает PatternFill для группы по её индексу (циклично)."""
    color = GROUP_FILL_COLORS[group_index % len(GROUP_FILL_COLORS)]
    return PatternFill(fill_type='solid', start_color=color, end_color=color)


def process_sheet(ws, sheet_name, mode):
    """Обрабатывает одну вкладку. Возвращает (new_order, groups)."""
    mode_str = {
        'value':     'по ЗНАЧЕНИЯМ (0/1)',
        'effective': 'по ЭФФЕКТИВНЫМ ЗНАЧЕНИЯМ (инверсия при заливке)',
    }.get(mode, mode)

    log("")
    log("#" * 100)
    log(f"# ВКЛАДКА: {sheet_name!r}")
    log(f"# РЕЖИМ:   {mode_str}")
    log("#" * 100)
    log(f"  Размер: {ws.max_row} строк × {ws.max_column} столбцов")

    max_row = ws.max_row
    max_col = ws.max_column
    first_data_row = 2
    last_data_row = max_row
    first_shop_col = KEY_COLS_COUNT + 1
    last_shop_col = max_col - 1

    log(f"  Ключевые столбцы:  1..{KEY_COLS_COUNT}")
    log(f"  Столбцы-магазины:  {first_shop_col}..{last_shop_col} "
        f"({last_shop_col - first_shop_col + 1} шт.)")
    log(f"  Итоговый столбец:  {max_col}")
    log()

    header = [ws.cell(row=1, column=c).value for c in range(1, max_col + 1)]

    log("  Расчёт сигнатур столбцов...")
    signatures = {}
    for col in range(first_shop_col, last_shop_col + 1):
        signatures[col] = column_signature(
            ws, col, first_data_row, last_data_row, mode
        )

    if mode == 'effective':
        total_colored = 0
        for c in range(first_shop_col, last_shop_col + 1):
            for r in range(first_data_row, last_data_row + 1):
                if is_colored(ws.cell(row=r, column=c)):
                    total_colored += 1
        log(f"  Закрашенных ячеек (инвертируется): {total_colored}")
        log()

    log("  Группировка столбцов...")
    groups_dict = defaultdict(list)
    for col, sig in signatures.items():
        groups_dict[sig].append(col)

    groups = list(groups_dict.items())
    groups.sort(key=lambda kv: (
        -len(kv[1]),
        -sum(1 for v in kv[0] if v == 1),
        -sum(1 for v in kv[0] if v == 0),
    ))
    log()

    # --- Распределение ---
    log("-" * 100)
    log(f"  РАСПРЕДЕЛЕНИЕ ГРУПП ПО КОЛИЧЕСТВУ СОВПАДАЮЩИХ СТОЛБЦОВ")
    log(f"  ВКЛАДКА: {sheet_name!r}")
    log("-" * 100)
    size_counter = {}
    for _, cols in groups:
        size_counter[len(cols)] = size_counter.get(len(cols), 0) + 1
    for size in sorted(size_counter.keys(), reverse=True):
        log(f"    {size} одинаковых столбцов — {size_counter[size]} групп")
    log()

    # --- Детальный список ---
    log("-" * 100)
    log(f"  ДЕТАЛЬНЫЙ СПИСОК ГРУПП (по убыванию размера)")
    log(f"  ВКЛАДКА: {sheet_name!r}")
    log("-" * 100)
    for i, (sig, cols) in enumerate(groups, start=1):
        n_red = sum(1 for v in sig if v == 1)
        n_yellow = sum(1 for v in sig if v == 0)
        n_none = sum(1 for v in sig if v is None)
        log(f"\n  ГРУППА {i} (вкладка: {sheet_name!r}) — "
            f"сгруппировано столбцов: {len(cols)} "
            f"(1={n_red}, 0={n_yellow}, пустых={n_none})")
        for c in cols:
            log(f"      [{c}] (вкладка: {sheet_name!r}) {header[c - 1]}")
    log()

    new_shop_order = []
    for _, cols in groups:
        new_shop_order.extend(sorted(cols))

    new_order = (
        list(range(1, KEY_COLS_COUNT + 1))
        + new_shop_order
        + [max_col]
    )

    log("-" * 100)
    log(f"  НОВЫЙ ПОРЯДОК СТОЛБЦОВ (индексы в исходном файле)")
    log(f"  ВКЛАДКА: {sheet_name!r}")
    log("-" * 100)
    log(f"  {new_order}")
    log()

    return new_order, groups


def main():
    log("=" * 100)
    log("ИНСПЕКТОР EXCEL: ГРУППИРОВКА СТОЛБЦОВ")
    log("=" * 100)
    log(f"Входной файл:  {INPUT_FILE}")
    log(f"Выходной файл: {OUTPUT_FILE}")
    log(f"Лог-файл:      {LOG_FILE}")
    log()
    log("Настройки вкладок:")
    for name, mode in SHEETS_CONFIG.items():
        log(f"  {name!r} -> режим {mode!r}")
    log(f"Красный {RED_RGB} -> инверсия")
    log(f"Жёлтый  {YELLOW_RGB} -> инверсия")
    log(f"Цветов для подсветки групп: {len(GROUP_FILL_COLORS)}")
    log()

    if not os.path.exists(INPUT_FILE):
        log(f"ОШИБКА: файл не найден: {INPUT_FILE}")
        sys.exit(1)

    wb = openpyxl.load_workbook(INPUT_FILE)
    log(f"Листы в книге: {wb.sheetnames}")
    log()

    # --- Обработка вкладок ---
    grouped_orders = {}
    grouped_summaries = {}
    for sheet_name in wb.sheetnames:
        if sheet_name in SHEETS_CONFIG:
            ws = wb[sheet_name]
            mode = SHEETS_CONFIG[sheet_name]
            new_order, groups = process_sheet(ws, sheet_name, mode)
            grouped_orders[sheet_name] = new_order
            grouped_summaries[sheet_name] = groups
        else:
            log(f"Вкладка {sheet_name!r}: нет в настройках, "
                f"будет скопирована без изменений.")
            log()

    # --- Итоговая сводка ---
    log("=" * 100)
    log("ИТОГОВАЯ СВОДКА ПО ВКЛАДКАМ")
    log("=" * 100)
    for sheet_name in wb.sheetnames:
        if sheet_name not in grouped_summaries:
            continue
        groups = grouped_summaries[sheet_name]
        log(f"\n  ВКЛАДКА: {sheet_name!r}")
        log(f"    Всего групп: {len(groups)}")
        size_counter = {}
        for _, cols in groups:
            size_counter[len(cols)] = size_counter.get(len(cols), 0) + 1
        for size in sorted(size_counter.keys(), reverse=True):
            log(f"      {size} одинаковых столбцов — {size_counter[size]} групп")
    log()

    # --- Сборка новой книги ---
    log("=" * 100)
    log("СОЗДАНИЕ НОВОЙ КНИГИ")
    log("=" * 100)
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)

    for sheet_name in wb.sheetnames:
        ws_src = wb[sheet_name]
        ws_dst = wb_out.create_sheet(title=sheet_name)

        if sheet_name in grouped_orders:
            new_order = grouped_orders[sheet_name]
            groups = grouped_summaries[sheet_name]
            mode = SHEETS_CONFIG[sheet_name]

            # Карта: исходный индекс столбца -> индекс группы
            col_to_group = {}
            for g_idx, (_, cols) in enumerate(groups):
                for c in cols:
                    col_to_group[c] = g_idx

            log(f"  Вкладка '{sheet_name}': перегруппировка столбцов "
                f"с подсветкой групп (режим {mode!r})...")

            for r in range(1, ws_src.max_row + 1):
                for new_idx, old_idx in enumerate(new_order, start=1):
                    src_cell = ws_src.cell(row=r, column=old_idx)
                    dst_cell = ws_dst.cell(row=r, column=new_idx)
                    dst_cell.value = src_cell.value
                    copy_cell_style(src_cell, dst_cell)

                    # Подсветка ячеек данных группы (не заголовок)
                    if r >= 2 and old_idx in col_to_group:
                        # В режиме 'effective' сохраняем исходную
                        # красную/жёлтую заливку без изменений.
                        if mode == 'effective' and is_colored(src_cell):
                            continue  # оставляем как есть
                        g_idx = col_to_group[old_idx]
                        dst_cell.fill = get_group_fill(g_idx)

            for new_idx, old_idx in enumerate(new_order, start=1):
                old_letter = get_column_letter(old_idx)
                new_letter = get_column_letter(new_idx)
                if old_letter in ws_src.column_dimensions:
                    ws_dst.column_dimensions[new_letter].width = \
                        ws_src.column_dimensions[old_letter].width
        else:
            log(f"  Вкладка '{sheet_name}': копирование как есть...")
            for r in range(1, ws_src.max_row + 1):
                for c in range(1, ws_src.max_column + 1):
                    src_cell = ws_src.cell(row=r, column=c)
                    dst_cell = ws_dst.cell(row=r, column=c)
                    dst_cell.value = src_cell.value
                    copy_cell_style(src_cell, dst_cell)

            for c in range(1, ws_src.max_column + 1):
                letter = get_column_letter(c)
                if letter in ws_src.column_dimensions:
                    ws_dst.column_dimensions[letter].width = \
                        ws_src.column_dimensions[letter].width

    log()
    log(f"  Сохранение Excel в '{OUTPUT_FILE}'...")
    wb_out.save(OUTPUT_FILE)

    log(f"  Сохранение лога в '{LOG_FILE}'...")
    with open(LOG_FILE, 'w', encoding='utf-8') as f:
        f.write("\n".join(_log_buffer))

    log()
    log("=" * 100)
    log("ГОТОВО!")
    log("=" * 100)
    log(f"Excel: {OUTPUT_FILE}")
    log(f"Лог:   {LOG_FILE}")


if __name__ == "__main__":
    main()