# сборка_мегабазы_корма_v2.py
# -*- coding: utf-8 -*-
# Назначение: собрать единую базу данных Корма (Sales + 1С) за все годы:
#             full outer join по (Chicago, дата, Номенклатура_норм).
#             + присоединить каталог Mars по EAN (cat_*).
#             + колонки связки: Контрагент (Chicago↔КТ), Сеть_норм (NET_MAP).
#             + статус сопоставления: both / sales_only / onec_only.
#             Промо — отдельным этапом (пока не включаем).
#
# КЛЮЧЕВОЕ ОТЛИЧИЕ ОТ v1:
#   Join идёт по Номенклатура_норм, а не по сырому имени 1С.
#   - Дашборд: _onec_norm = SKU_MAP[product_name_ru]
#   - 1С:      _nom_norm  = clean_onec(Номенклатура)
#   1С-строки НЕ размножаются через SKU_MAP_REVERSE (в v1 это давало +155 852).
#
# Вход:  sales_all.parquet, 1c_all.parquet,
#        справочники ТТ/Сети/SKU (новый, с clean_onec), каталог Марс
# Выход: y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\База\
#        База_данных_Python_Корма_v2.parquet
#        + ...\Логи\сборка_мегабазы_корма_v2.log
# Запуск:
#   python "сборка_мегабазы_корма_v2.py"

import os
import re
import sys
import time
import importlib.util
from datetime import datetime

import numpy as np
import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq

RUN_START = time.time()
RUN_TIME = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
RUN_FILE = os.path.abspath(__file__)

CONFIG_PATH     = r"y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\Код\config.py"
SPR_TT_PATH     = r"y:\Тарасов М.А\Справочные данные\Справочник_ТТ_для_Python.py"
SPR_NET_PATH    = r"y:\Тарасов М.А\Справочные данные\Справочник Сети для Python.py"
SPR_SKU_PATH    = r"y:\Тарасов М.А\Справочные данные\Справочник_SKU_для_Python.py"
CATALOG_DIR     = r"y:\Тарасов М.А\Справочные данные\Марс корма каталог"
OUT_PARQUET     = r"y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\База\База_данных_Python_Корма_v2.parquet"
LOG_DIR = r"c:\Users\m.tarasov\Documents\Рабочие документы\2026-10 Октябрь\2026-10-02\Логи"
LOG_PATH = os.path.join(LOG_DIR, "сборка_мегабазы_корма_v2.log")

# 12 cat-колонок из каталога
CAT_COLS = {
    "EAN":            "cat_ean",
    "Cat/Dog":        "cat_catdog",
    "Subrange":       "cat_subrange",
    "Variety":        "cat_variety",
    "Variety Group":  "cat_variety_group",
    "Texture":        "cat_texture",
    "Age group":      "cat_age_group",
    "Brand":          "cat_brand",
    "Brand/Tech":     "cat_brand_tech",
    "Format (g)":     "cat_format_g",
    "Technology":     "cat_technology",
    "Type of pack":   "cat_type_pack",
}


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


def to_float(x):
    if x is None: return 0.0
    try:
        return float(str(x).replace("\xa0", "").replace(" ", "").replace(",", "."))
    except (ValueError, TypeError):
        return 0.0


def load_py(path, name):
    _spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(_spec)
    _spec.loader.exec_module(mod)
    return mod


def norm_chicago(v):
    """Нормализация Chicago: удалить пробелы, float→int→str."""
    if v is None: return ""
    s = str(v).strip().replace(" ", "")
    if s == "": return ""
    try:
        f = float(s)
        if f == int(f): return str(int(f))
    except (TypeError, ValueError):
        pass
    return s


def norm_ean(v):
    """EAN → строка без .0."""
    if v is None: return ""
    s = str(v).strip()
    if s == "" or s.lower() in ("nan", "none"): return ""
    try:
        f = float(s)
        if f == int(f): return str(int(f))
    except (TypeError, ValueError):
        pass
    return s


def to_iso_date(s):
    """Дата → YYYY-MM-DD."""
    if s is None: return ""
    s = str(s).strip()
    if len(s) >= 10 and s[4] == "-" and s[7] == "-": return s[:10]
    if len(s) >= 10 and s[2] == "." and s[5] == ".":
        return f"{s[6:10]}-{s[3:5]}-{s[0:2]}"
    return ""


def main():
    print("#" * 130)
    print("# СБОРКА МЕГАБАЗЫ КОРМА v2 (Sales + 1С, все годы)")
    print(f"# Файл:  {RUN_FILE}")
    print(f"# Время: {RUN_TIME}")
    print(f"# Выход: {OUT_PARQUET}")
    print("#" * 130)

    # ============================================================
    # 1. Справочники
    # ============================================================
    sep("1. Справочники")
    _spec = importlib.util.spec_from_file_location("config", CONFIG_PATH)
    config = importlib.util.module_from_spec(_spec)
    _spec.loader.exec_module(config)

    spr_tt = load_py(SPR_TT_PATH, "spr_tt")
    TT_MAP = spr_tt.TT_MAP
    BY_CONTRAGENT = spr_tt.BY_CONTRAGENT

    spr_net = load_py(SPR_NET_PATH, "spr_net")
    NET_MAP = spr_net.NET_MAP

    spr_sku = load_py(SPR_SKU_PATH, "spr_sku")
    SKU_MAP = spr_sku.SKU_MAP              # product_name_ru -> Номенклатура_норм
    SKU_MAP_REVERSE = spr_sku.SKU_MAP_REVERSE   # Номенклатура_норм -> [product_name_ru]
    clean_onec = spr_sku.clean_onec        # общая функция нормализации 1С

    print(f"TT_MAP:            {len(TT_MAP)}")
    print(f"BY_CONTRAGENT:     {len(BY_CONTRAGENT)}")
    print(f"NET_MAP:           {len(NET_MAP)}")
    print(f"SKU_MAP:           {len(SKU_MAP)}")
    print(f"SKU_MAP_REVERSE:   {len(SKU_MAP_REVERSE)}")
    # проверка, что SKU_MAP действительно ведёт к норм-ключу
    _sample = list(SKU_MAP.items())[:3]
    print(f"  пример SKU_MAP: {_sample}")

    # TT_MAP с норм-Chicago
    TT_MAP_NORM = {}
    for ch, rec in TT_MAP.items():
        ch_n = norm_chicago(ch)
        if not ch_n: continue
        TT_MAP_NORM[ch_n] = rec
    print(f"TT_MAP_NORM:       {len(TT_MAP_NORM)}")

    # lsv_raw -> net_name
    lsv_raw_to_net = {}
    for net_name, rec in NET_MAP.items():
        if safe_str(net_name) == "Без сети": continue
        for v in (rec.get("lsv") or []):
            v_s = safe_str(v)
            if v_s: lsv_raw_to_net.setdefault(v_s, net_name)
    print(f"lsv_raw_to_net:    {len(lsv_raw_to_net)}")

    # onec_Сеть -> net_name
    onec_net_raw_to_net = {}
    for net_name, rec in NET_MAP.items():
        if safe_str(net_name) == "Без сети": continue
        for v in (rec.get("onec") or []):
            v_s = safe_str(v)
            if v_s: onec_net_raw_to_net.setdefault(v_s, net_name)
    print(f"onec_net_raw_to_net:{len(onec_net_raw_to_net)}")

    # ============================================================
    # 2. Каталог Марс
    # ============================================================
    sep("2. Каталог Марс")
    if not os.path.exists(CATALOG_DIR):
        print(f"НЕ НАЙДЕНА папка: {CATALOG_DIR}")
        return 1
    xlsx_files = [f for f in sorted(os.listdir(CATALOG_DIR))
                  if f.lower().endswith(".xlsx") and not f.startswith("~$")]
    if not xlsx_files:
        print("Нет xlsx")
        return 1
    latest = xlsx_files[-1]
    print(f"Файл: {latest}")
    cat = pd.read_excel(os.path.join(CATALOG_DIR, latest), sheet_name="Sheet1")
    print(f"Строк: {len(cat)}, колонок: {len(cat.columns)}")

    keep_src = [c for c in CAT_COLS if c in cat.columns]
    cat = cat[keep_src].copy()
    cat = cat.rename(columns=CAT_COLS)
    cat["cat_ean"] = cat["cat_ean"].apply(norm_ean)
    cat = cat[cat["cat_ean"] != ""]
    cat = cat.drop_duplicates(subset=["cat_ean"], keep="first")
    print(f"Каталог после нормализации: {len(cat)}")
    print(f"  cat-колонки: {list(cat.columns)}")

    # ============================================================
    # 3. Sales — все годы
    # ============================================================
    sep("3. Sales — загрузка")
    sales = pd.read_parquet(config.PARQUET_SALES)
    print(f"Строк: {len(sales):,}")
    print(f"Колонок: {len(sales.columns)}")

    print("Нормализация Sales...")
    sales["_ch"] = sales["pos_chicago_code"].apply(norm_chicago)
    sales["_ean"] = sales["ean"].apply(norm_ean)
    sales["_date"] = sales["original_date"].apply(to_iso_date)
    sales["_year"] = sales["mars_year"].astype(str).str.strip()
    sales["_per"] = sales["mars_period"].astype(str).str.strip()
    sales["_sku"] = sales["product_name_ru"].astype(str).str.strip()
    sales["_lsv"] = sales["DistributorSalesOutLSV"].apply(to_float)
    sales["_qty"] = sales["SalesQuantity"].apply(to_float)

    years_set = {"2023", "2024", "2025", "2026"}
    sales = sales[sales["_year"].isin(years_set)].copy()
    print(f"После отсева по годам: {len(sales):,}")

    # ---- ГЛАВНОЕ: _onec_norm из SKU_MAP (одно значение на строку) ----
    print("Присоединяю _onec_norm через SKU_MAP...")
    sales["_onec_norm"] = sales["_sku"].map(SKU_MAP)
    n_ok = sales["_onec_norm"].notna().sum()
    print(f"  _onec_norm заполнено: {n_ok:,} из {len(sales):,} ({n_ok/len(sales)*100:.1f}%)")

    # Присоединяем каталог по EAN
    print("Присоединяем каталог Марс...")
    sales = sales.merge(cat, left_on="_ean", right_on="cat_ean", how="left")
    print(f"После присоединения каталога: {len(sales):,}")
    if "cat_catdog" in sales.columns:
        n_with_cat = sales["cat_catdog"].notna().sum()
        print(f"  с cat-данными: {n_with_cat:,} ({n_with_cat/len(sales)*100:.1f}%)")

    # ============================================================
    # 4. 1С — все годы
    # ============================================================
    sep("4. 1С — загрузка")
    onec = pd.read_parquet(config.PARQUET_1C)
    print(f"Строк: {len(onec):,}")
    print(f"Колонок: {len(onec.columns)}")

    print("Нормализация 1С...")
    onec["_kt"] = onec["Контрагент"].astype(str).str.strip()
    onec["_nom"] = onec["Номенклатура"].astype(str).str.strip()
    onec["_date"] = onec["ПериодДень"].apply(to_iso_date)
    onec["_per"] = onec["ПериодМарс"].astype(str).str.strip()
    onec["_sebest"] = onec["Себестоимость БЕЗ НДС"].apply(to_float)
    if "Количество" in onec.columns:
        onec["_qty"] = onec["Количество"].apply(to_float)
    else:
        onec["_qty"] = 0.0
    if "Сеть" in onec.columns:
        onec["_net_raw"] = onec["Сеть"].astype(str).str.strip()
    else:
        onec["_net_raw"] = ""

    # ---- ГЛАВНОЕ: _nom_norm = clean_onec(Номенклатура). ОДНО значение, без размножения.
    print("Нормализую Номенклатура через clean_onec...")
    onec["_nom_norm"] = onec["_nom"].apply(clean_onec)
    n_norm = (onec["_nom_norm"] != "").sum()
    print(f"  _nom_norm заполнено: {n_norm:,} из {len(onec):,}")

    print(f"После нормализации: {len(onec):,}  (без изменений — размножения нет)")

    # Chicago через BY_CONTRAGENT (размножение по КТ → Chicago допустимо, у одного КТ обычно 1 Chicago)
    print("Присоединяю Chicago через BY_CONTRAGENT...")
    kt_to_ch = {}
    for kt, rec in BY_CONTRAGENT.items():
        kt_s = safe_str(kt)
        if not kt_s: continue
        chs = rec.get("Chicago") or rec.get("pos_chicago_code") or []
        ch_list = [norm_chicago(x) for x in chs if norm_chicago(x)]
        if ch_list:
            kt_to_ch[kt_s] = ch_list
    print(f"  КТ с Chicago: {len(kt_to_ch)}")

    kt_ch_rows = []
    for kt, chs in kt_to_ch.items():
        for ch in chs:
            kt_ch_rows.append({"kt": kt, "chicago_from_onec": ch})
    kt_ch_df = pd.DataFrame(kt_ch_rows)
    print(f"  kt_ch_df: {len(kt_ch_df)}")

    n_before = len(onec)
    onec = onec.merge(kt_ch_df, left_on="_kt", right_on="kt", how="left")
    print(f"  после merge с Chicago: {len(onec):,} (было {n_before:,}, размножение по Chicago)")

    # ============================================================
    # 5. Подготовка ключей
    # ============================================================
    sep("5. Подготовка ключей")

    sales["_join_ch"]   = sales["_ch"]
    sales["_join_date"] = sales["_date"]
    sales["_join_norm"] = sales["_onec_norm"].fillna("")

    onec["_join_ch"]   = onec["chicago_from_onec"].fillna("")
    onec["_join_date"] = onec["_date"]
    onec["_join_norm"] = onec["_nom_norm"].fillna("")

    n_sales_no_ch   = (sales["_join_ch"] == "").sum()
    n_sales_no_norm = (sales["_join_norm"] == "").sum()
    n_onec_no_ch    = (onec["_join_ch"] == "").sum()
    n_onec_no_norm  = (onec["_join_norm"] == "").sum()

    print(f"Sales без Chicago:          {n_sales_no_ch:,}")
    print(f"Sales без _onec_norm:       {n_sales_no_norm:,}")
    print(f"1С без Chicago:             {n_onec_no_ch:,}")
    print(f"1С без _nom_norm:           {n_onec_no_norm:,}")
    print(f"1С с Chicago:               {len(onec) - n_onec_no_ch:,}")

    # ============================================================
    # 6. FULL OUTER JOIN по (Chicago, дата, Номенклатура_норм)
    # ============================================================
    sep("6. FULL OUTER JOIN по (Chicago, дата, Номенклатура_норм)")

    onec_rename = {}
    for c in onec.columns:
        if c in ("_join_ch", "_join_date", "_join_norm"):
            continue
        onec_rename[c] = f"onec_{c}"
    onec_for_join = onec.rename(columns=onec_rename)

    print("Собираю merge...")
    t0 = time.time()
    merged = sales.merge(
        onec_for_join,
        left_on=["_join_ch", "_join_date", "_join_norm"],
        right_on=["_join_ch", "_join_date", "_join_norm"],
        how="outer",
        indicator="Статус_сопоставления",
    )
    print(f"  Готово за {time.time() - t0:.1f} сек")
    print(f"  Строк в объединённой таблице: {len(merged):,}")

    merged["Статус_сопоставления"] = merged["Статус_сопоставления"].map({
        "both": "both",
        "left_only": "sales_only",
        "right_only": "onec_only",
    })
    print("  Статусы:")
    for status, cnt in merged["Статус_сопоставления"].value_counts().items():
        print(f"    {status}: {cnt:,}")

    # ============================================================
    # 7. Производные колонки
    # ============================================================
    sep("7. Производные колонки")

    print("Вычисляю Сеть_норм...")
    if "retailer_name" in merged.columns:
        merged["Сеть_норм"] = merged["retailer_name"].apply(
            lambda x: lsv_raw_to_net.get(safe_str(x), "Не сеть") if safe_str(x) else ""
        )
    else:
        merged["Сеть_норм"] = ""

    # для onec_only строк, где нет retailer_name — берём onec__net_raw
    net_raw_col = "onec__net_raw"
    if net_raw_col in merged.columns:
        mask = (merged["Статус_сопоставления"] == "onec_only") & (merged["Сеть_норм"].fillna("") == "")
        if mask.any():
            merged.loc[mask, "Сеть_норм"] = merged.loc[mask, net_raw_col].apply(
                lambda x: onec_net_raw_to_net.get(safe_str(x), "Не сеть")
            )
    merged["Сеть_норм"] = merged["Сеть_норм"].fillna("")

    print("Вычисляю n_kt...")
    ch_to_nkt = {}
    for ch_n, rec in TT_MAP_NORM.items():
        kts = rec.get("Контрагенты") or []
        ch_to_nkt[ch_n] = len(kts)
    merged["n_kt"] = merged["_join_ch"].apply(lambda x: ch_to_nkt.get(x, 0))

    print("Готово.")

    # ============================================================
    # 8. Финальные колонки
    # ============================================================
    sep("8. Финальные колонки")
    sales_cols = list(sales.columns)
    keep_cols = []
    for c in sales_cols:
        if c in merged.columns and c not in keep_cols:
            keep_cols.append(c)
    for c in cat.columns:
        if c in merged.columns and c not in keep_cols:
            keep_cols.append(c)
    for c in onec_for_join.columns:
        if c in merged.columns and c not in keep_cols:
            keep_cols.append(c)
    for c in ["Сеть_норм", "n_kt", "Статус_сопоставления"]:
        if c in merged.columns and c not in keep_cols:
            keep_cols.append(c)

    merged_out = merged[keep_cols].copy()
    print(f"Колонок в финале: {len(keep_cols)}")

    # ============================================================
    # 9. Запись parquet
    # ============================================================
    sep("9. Запись parquet")
    os.makedirs(os.path.dirname(OUT_PARQUET), exist_ok=True)
    print(f"Пишу: {OUT_PARQUET}")
    t0 = time.time()
    merged_out.to_parquet(OUT_PARQUET, index=False, compression="snappy")
    size_mb = os.path.getsize(OUT_PARQUET) / 1024 / 1024
    print(f"Готово за {time.time() - t0:.1f} сек")
    print(f"Размер: {size_mb:,.1f} МБ")
    print(f"Строк: {len(merged_out):,}")
    print(f"Колонок: {len(merged_out.columns)}")

    sep("ИТОГ")
    print(f"  Sales-строк всего:      {len(sales):,}")
    print(f"  1С-строк всего:         {len(onec):,} (после merge с Chicago)")
    print(f"  Объединённых строк:     {len(merged_out):,}")
    print(f"  both:                   {(merged_out['Статус_сопоставления'] == 'both').sum():,}")
    print(f"  sales_only:             {(merged_out['Статус_сопоставления'] == 'sales_only').sum():,}")
    print(f"  onec_only:              {(merged_out['Статус_сопоставления'] == 'onec_only').sum():,}")
    print(f"  Файл: {OUT_PARQUET}")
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