# генерация_справочника_sku_v2.py
# -*- coding: utf-8 -*-
# Назначение: прочитать Справочник_Номенклатура.xlsx (306 пар),
#             сгенерировать Python-справочник с двумя словарями:
#             SKU_MAP (sales→onec) и SKU_MAP_REVERSE (onec→[sales]).
#             + Функции sku_to_onec / onec_to_sku.
#             + Валидация против источников.
# Вход:  C:\Users\m.tarasov\Desktop\Инспектор Excel файлов\Файл\Справочник_Номенклатура.xlsx
#        sales_all.parquet, 1c_all.parquet
# Выход: ...\Логи\генерация_справочника_sku_v2.log
#        y:\Тарасов М.А\Справочные данные\Справочник_SKU_для_Python.py
# Запуск:
#   python "# генерация_справочника_sku_v2.py"

import os
import sys
import time
import importlib.util
from datetime import datetime

import pandas as pd

RUN_START = time.time()
RUN_TIME = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
RUN_FILE = os.path.abspath(__file__)

CONFIG_PATH  = r"y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\Код\config.py"
INPUT_XLSX   = r"c:\Users\m.tarasov\Desktop\Инспектор Excel файлов\Файл\Справочник_Номенклатура.xlsx"
SPR_OUT      = r"y:\Тарасов М.А\Справочные данные\Справочник_SKU_для_Python.py"
LOG_DIR = r"c:\Users\m.tarasov\Documents\Рабочие документы\2026-10 Октябрь\2026-10-01\Логи"
LOG_PATH           = os.path.join(LOG_DIR, "генерация_справочника_sku_v2.log")
CSV_PROBLEMS       = os.path.join(LOG_DIR, "справочник_SKU_проблемные.csv")

YEAR = "2026"
PERIODS = ["1","2","3","4","5","6","7","8","9"]


class Tee:
    def __init__(self, path):
        os.makedirs(os.path.dirname(path), exist_ok=True)
        self.f = open(path, "w", encoding="utf-8")
    def write(self, s):
        self.f.write(s); sys.__stdout__.write(s)
    def flush(self):
        self.f.flush(); sys.__stdout__.flush()

sys.stdout = Tee(LOG_PATH)


def sep(t):
    print("\n" + "=" * 130); print(t); print("=" * 130)


def safe_str(v):
    if v is None: return ""
    s = str(v).strip()
    return "" if s.lower() in ("nan", "none") else s


def esc_py(s):
    if s is None: return ""
    s = str(s)
    s = s.replace("\\", "\\\\")
    s = s.replace('"', '\\"')
    s = s.replace("\n", "\\n").replace("\r", "\\r")
    return s


DASH_VALUES = {"", "-", "—", "nan", "none", "нет", "n/a", "na", "?"}


def main():
    print("#" * 130)
    print("# ГЕНЕРАЦИЯ Справочник_SKU_для_Python.py")
    print(f"# Файл:  {RUN_FILE}")
    print(f"# Время: {RUN_TIME}")
    print("#" * 130)

    sep("1. Чтение Excel")
    if not os.path.exists(INPUT_XLSX):
        print(f"НЕ НАЙДЕН: {INPUT_XLSX}")
        return 1
    df = pd.read_excel(INPUT_XLSX, sheet_name="Sheet1")
    print(f"Строк: {len(df)}, колонок: {len(df.columns)}")
    print(f"Колонки: {list(df.columns)}")

    if "product_name_ru" not in df.columns or "Номенклатура" not in df.columns:
        print("ОШИБКА: нет колонок 'product_name_ru' / 'Номенклатура'")
        return 2

    sep("2. Нормализация")
    df["_sales"] = df["product_name_ru"].apply(safe_str)
    df["_onec"]  = df["Номенклатура"].apply(safe_str)
    df["_sales_ok"] = ~df["_sales"].str.lower().isin(DASH_VALUES)
    df["_onec_ok"]  = ~df["_onec"].str.lower().isin(DASH_VALUES)

    n_total = len(df)
    n_ok = int((df["_sales_ok"] & df["_onec_ok"]).sum())
    n_skip = n_total - n_ok
    print(f"Всего строк:    {n_total}")
    print(f"Пар валидных:   {n_ok}")
    print(f"Пропущено:      {n_skip}")

    df_ok = df[df["_sales_ok"] & df["_onec_ok"]].copy()

    sep("3. Дубли по Sales (недопустимо)")
    dup_s = df_ok[df_ok.duplicated("_sales", keep=False)]
    if len(dup_s) > 0:
        print(f"ВНИМАНИЕ: дубли по product_name_ru: {len(dup_s)}")
        for k, g in dup_s.groupby("_sales"):
            print(f"  '{k}' →")
            for _, r in g.iterrows():
                print(f"     {r['_onec']}")
        # Оставляем первый
        df_ok = df_ok.drop_duplicates("_sales", keep="first")
        print(f"  Оставлен первый. Итого строк: {len(df_ok)}")
    else:
        print("Дублей по Sales нет.")

    sep("4. Дубли по 1С (нормально)")
    dup_o = df_ok[df_ok.duplicated("_onec", keep=False)]
    if len(dup_o) > 0:
        print(f"1С с несколькими Sales: {dup_o['_onec'].nunique()} значений, {len(dup_o)} строк")
        for k, g in dup_o.groupby("_onec"):
            print(f"  '{k}'  ← {len(g)} Sales:")
            for _, r in g.iterrows():
                print(f"     - {r['_sales']}")
    else:
        print("Дублей по 1С нет.")

    sep("5. Валидация против источников")
    _spec = importlib.util.spec_from_file_location("config", CONFIG_PATH)
    config = importlib.util.module_from_spec(_spec)
    _spec.loader.exec_module(config)

    s = pd.read_parquet(config.PARQUET_SALES,
                        columns=["product_name_ru", "mars_year", "mars_period"])
    s["_year"] = s["mars_year"].astype(str).str.strip()
    s["_per"] = s["mars_period"].astype(str).str.strip()
    s26 = s[(s["_year"] == YEAR) & (s["_per"].isin(PERIODS))]
    sales_set = {safe_str(x) for x in s26["product_name_ru"].dropna()}
    print(f"Sales unique: {len(sales_set)}")

    o = pd.read_parquet(config.PARQUET_1C, columns=["Номенклатура", "ПериодМарс"])
    o["_per"] = o["ПериодМарс"].astype(str).str.strip()
    o26 = o[o["_per"].isin(PERIODS)]
    onec_set = {safe_str(x) for x in o26["Номенклатура"].dropna()}
    print(f"1С unique:    {len(onec_set)}")

    problems = []
    sales_missing = []
    onec_missing = []
    for _, r in df_ok.iterrows():
        if r["_sales"] not in sales_set:
            sales_missing.append(r["_sales"])
            problems.append({"sales": r["_sales"], "onec": r["_onec"],
                             "проблема": "нет в Sales 2026"})
        if r["_onec"] not in onec_set:
            onec_missing.append(r["_onec"])
            problems.append({"sales": r["_sales"], "onec": r["_onec"],
                             "проблема": "нет в 1С 2026"})

    if sales_missing:
        print(f"\nSales не найдены в источнике: {len(set(sales_missing))}")
        for v in sorted(set(sales_missing)):
            print(f"  '{v}'")
    if onec_missing:
        print(f"\n1С не найдены в источнике: {len(set(onec_missing))}")
        for v in sorted(set(onec_missing)):
            print(f"  '{v}'")
    if problems:
        pd.DataFrame(problems).to_csv(CSV_PROBLEMS, index=False, encoding="utf-8-sig")
        print(f"\nCSV проблем: {CSV_PROBLEMS}")

    sep("6. Сборка словарей")

    sku_map = {}
    skipped = 0
    for _, r in df_ok.iterrows():
        sales_val = r["_sales"]
        onec_val = r["_onec"]
        if sales_val not in sales_set or onec_val not in onec_set:
            skipped += 1
            continue
        sku_map[sales_val] = onec_val

    print(f"SKU_MAP: {len(sku_map)} пар (пропущено {skipped})")

    sku_map_reverse = {}
    for sku, onec in sku_map.items():
        sku_map_reverse.setdefault(onec, []).append(sku)
    for onec in sku_map_reverse:
        sku_map_reverse[onec].sort()
    print(f"SKU_MAP_REVERSE: {len(sku_map_reverse)} значений 1С")

    # Сводка по кратности
    distribution = {}
    for onec, lst in sku_map_reverse.items():
        n = len(lst)
        distribution[n] = distribution.get(n, 0) + 1
    print("Распределение по кратности:")
    for n in sorted(distribution):
        print(f"  {n} Sales ↔ 1 одна 1С: {distribution[n]} значений")

    sep("7. Генерация python-файла")

    lines = []
    lines.append('# Справочник_SKU_для_Python.py')
    lines.append('# -*- coding: utf-8 -*-')
    lines.append('"""')
    lines.append('Справочник SKU: сопоставление названий товаров между источниками.')
    lines.append('')
    lines.append('Sales / Дашборд (product_name_ru) ↔ 1С (Номенклатура).')
    lines.append('')
    lines.append(f'Дата генерации: {RUN_TIME}')
    lines.append(f'Всего пар: {len(sku_map)}')
    lines.append(f'Уникальных 1С: {len(sku_map_reverse)}')
    lines.append('Источник: Справочник_Номенклатура.xlsx (заполнен вручную)')
    lines.append('')
    lines.append('Структуры:')
    lines.append('  SKU_MAP         — {product_name_ru: Номенклатура}')
    lines.append('  SKU_MAP_REVERSE — {Номенклатура: [product_name_ru, ...]}')
    lines.append('')
    lines.append('Помощники:')
    lines.append('  sku_to_onec(product_name_ru)  — вернуть Номенклатуру 1С (или None)')
    lines.append('  onec_to_sku(nomenklatura)     — вернуть список product_name_ru')
    lines.append('"""')
    lines.append('')
    lines.append('')
    lines.append('SKU_MAP = {')
    for k in sorted(sku_map.keys(), key=lambda x: x.lower()):
        lines.append(f'    "{esc_py(k)}":')
        lines.append(f'        "{esc_py(sku_map[k])}",')
    lines.append('}')
    lines.append('')
    lines.append('')
    lines.append('SKU_MAP_REVERSE = {')
    for onec in sorted(sku_map_reverse.keys(), key=lambda x: x.lower()):
        lst = sku_map_reverse[onec]
        if len(lst) == 1:
            lines.append(f'    "{esc_py(onec)}": ["{esc_py(lst[0])}"],')
        else:
            lines.append(f'    "{esc_py(onec)}": [')
            for sku in lst:
                lines.append(f'        "{esc_py(sku)}",')
            lines.append(f'    ],')
    lines.append('}')
    lines.append('')
    lines.append('')
    lines.append('def sku_to_onec(product_name_ru):')
    lines.append('    """Вернуть Номенклатуру 1С по названию товара из Sales."""')
    lines.append('    if not isinstance(product_name_ru, str):')
    lines.append('        return None')
    lines.append('    return SKU_MAP.get(product_name_ru.strip())')
    lines.append('')
    lines.append('')
    lines.append('def onec_to_sku(nomenklatura):')
    lines.append('    """Вернуть список product_name_ru из Sales по Номенклатуре 1С."""')
    lines.append('    if not isinstance(nomenklatura, str):')
    lines.append('        return []')
    lines.append('    return list(SKU_MAP_REVERSE.get(nomenklatura.strip(), []))')
    lines.append('')
    lines.append('')
    lines.append('if __name__ == "__main__":')
    lines.append('    print(f"SKU_MAP: {len(SKU_MAP)} пар")')
    lines.append('    print(f"SKU_MAP_REVERSE: {len(SKU_MAP_REVERSE)} значений 1С")')
    lines.append('    print()')
    lines.append('    print("Примеры:")')
    lines.append('    for i, (sku, onec) in enumerate(SKU_MAP.items()):')
    lines.append('        if i >= 5: break')
    lines.append('        back = onec_to_sku(onec)')
    lines.append('        print(f"  {sku!r}")')
    lines.append('        print(f"    → {onec!r}")')
    lines.append('        print(f"    ← {back}")')

    with open(SPR_OUT, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print(f"Записан: {SPR_OUT}")

    sep("8. Проверка")
    with open(SPR_OUT, "r", encoding="utf-8") as f:
        text = f.read()
    try:
        compile(text, SPR_OUT, "exec")
        print("Синтаксис OK.")
    except SyntaxError as e:
        print(f"ОШИБКА СИНТАКСИСА: {e}")
        return 3

    _spec2 = importlib.util.spec_from_file_location("spr_sku", SPR_OUT)
    spr = importlib.util.module_from_spec(_spec2)
    _spec2.loader.exec_module(spr)
    print(f"SKU_MAP: {len(spr.SKU_MAP)}")
    print(f"SKU_MAP_REVERSE: {len(spr.SKU_MAP_REVERSE)}")

    print("\nПримеры туда-обратно (первые 5):")
    for i, (sku, onec) in enumerate(spr.SKU_MAP.items()):
        if i >= 5: break
        back = spr.onec_to_sku(onec)
        ok = sku in back
        print(f"  '{sku}'")
        print(f"    → '{onec}'")
        print(f"    ← {back}  {'OK' if ok else 'СБОЙ'}")

    sep("9. Кратные 1С (несколько Sales)")
    for onec, lst in sorted(spr.SKU_MAP_REVERSE.items(), key=lambda x: -len(x[1])):
        if len(lst) > 1:
            print(f"  '{onec}'  ← {len(lst)} Sales:")
            for sku in lst:
                print(f"     - '{sku}'")

    sep("ИТОГ")
    print(f"  Строк в Excel:      {n_total}")
    print(f"  Финальных пар:      {len(spr.SKU_MAP)}")
    print(f"  Уникальных 1С:      {len(spr.SKU_MAP_REVERSE)}")
    print(f"  Проблем:            {len(problems)}")
    print(f"  Справочник: {SPR_OUT}")
    return 0


if __name__ == "__main__":
    try:
        rc = main()
    except Exception as e:
        print(f"\n!! ФАТАЛЬНАЯ ОШИБКА: {e}")
        import traceback
        traceback.print_exc()
        rc = 99
    finally:
        elapsed = time.time() - RUN_START
        print()
        print("#" * 130)
        print(f"# ВЫПОЛНЕНО за {elapsed:.2f} сек")
        print("#" * 130)
        sys.stdout.flush()
    sys.exit(rc or 0)