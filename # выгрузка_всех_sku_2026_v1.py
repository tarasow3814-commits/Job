# выгрузка_всех_sku_2026_v1.py
# -*- coding: utf-8 -*-
# Назначение: выгрузить в 2 Excel ВСЕ уникальные SKU за 2026:
#             - SKU_дашборд_все_2026.xlsx — все Sales (по product_name_ru)
#             - SKU_1С_все_2026.xlsx — все 1С (по Номенклатура)
#             С ключами (brand, grams, type, taste, aud, subline, mix, суммы).
#             Колонка "Пара" — для ручного заполнения.
# Вход:  sales_all.parquet, 1c_all.parquet, справочники
# Выход: ...\Логи\выгрузка_всех_sku_2026_v1.log
#        ...\Логи\SKU_дашборд_все_2026.xlsx
#        ...\Логи\SKU_1С_все_2026.xlsx
# Запуск:
#   python "# выгрузка_всех_sku_2026_v1.py"

import os
import re
import sys
import time
import importlib.util
from datetime import datetime

import pandas as pd

RUN_START = time.time()
RUN_TIME = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
RUN_FILE = os.path.abspath(__file__)

CONFIG_PATH  = r"y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\Код\config.py"
SPRAV_DIR    = r"y:\Тарасов М.А\Справочные данные"
BRAND_PATH   = os.path.join(SPRAV_DIR, "Справочник Бренд для Python.py")
WEIGHT_PATH  = os.path.join(SPRAV_DIR, "Справочник Вес для Python.py")
LOG_DIR = r"c:\Users\m.tarasov\Documents\Рабочие документы\2026-10 Октябрь\2026-10-01\Логи"
LOG_PATH = os.path.join(LOG_DIR, "выгрузка_всех_sku_2026_v1.log")
XLSX_SALES = os.path.join(LOG_DIR, "SKU_дашборд_все_2026.xlsx")
XLSX_ONEC  = os.path.join(LOG_DIR, "SKU_1С_все_2026.xlsx")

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


SUFFIX_PATTERNS = [
    re.compile(r"\s+LAR\s*$", re.IGNORECASE),
    re.compile(r"\s+CEAB\s*$", re.IGNORECASE),
    re.compile(r"\s+mask\s*$", re.IGNORECASE),
    re.compile(r"\s*\*\*\s*$"),
    re.compile(r"\s*\(\*помечен на удаление\)\s*$", re.IGNORECASE),
    re.compile(r"\s*\(помечен на удаление\)\s*$", re.IGNORECASE),
    re.compile(r"\s*\*помечен на удаление\s*$", re.IGNORECASE),
    re.compile(r"\s*#\s*$"),
    re.compile(r"\s+не испо\w*\s*$", re.IGNORECASE),
    re.compile(r"\s+не исп\w*\s*$", re.IGNORECASE),
]


def clean_name(s):
    if not isinstance(s, str): return ""
    s = s.strip()
    for pat in SUFFIX_PATTERNS:
        s = pat.sub("", s).strip()
    s = re.sub(r"\s+", " ", s).strip()
    return s


TASTE_PATTERNS = {
    "куриц":  [r"\bкуриц", r"\bкурочк", r"\bкур\b", r"\bchicken"],
    "говяд":  [r"\bговяд", r"\bгов\b", r"\bговя\b", r"\bbeef"],
    "индейк": [r"\bиндейк", r"\bинд\b", r"\bиндюш", r"\bturkey"],
    "ягнен":  [r"\bягнен", r"\bягн\b", r"\blamb"],
    "кролик": [r"\bкролик", r"\bкрол\b", r"\brabbit"],
    "тел":    [r"\bтелятин", r"\bтелят", r"\bтел\b", r"\bveal"],
    "утк":    [r"\bутк", r"\bутка\b", r"\bутки\b", r"\bduck"],
    "печен":  [r"\bпечен", r"\bпеченк", r"\bпеч\b", r"\bliver"],
    "лосос":  [r"\bлосос", r"\bлос\b", r"\bsalmon"],
    "форель": [r"\bфорел", r"\btrout"],
    "треск":  [r"\bтреск", r"\bcod"],
    "рыб":    [r"\bрыб", r"\bfish"],
    "птиц":   [r"\bптиц", r"\bpoultry", r"дом птиц", r"\bптн\b"],
    "кревет": [r"\bкревет", r"\bкрв\b", r"\bshrimp"],
    "язык":   [r"\bязык", r"\bяз\b"],
    "сыр":    [r"\bсыр"],
    "молок":  [r"\bмолок", r"\bmilk", r"молочн"],
    "мят":    [r"\bмят", r"\bmint"],
    "ябл":    [r"\bябл", r"\bapple"],
    "овощ":   [r"\bовощ", r"\bовщ\b", r"\bvegetab"],
    "морк":   [r"\bморк", r"\bcarrot"],
    "горох":  [r"\bгорох", r"\bpea"],
    "лён":    [r"\bлён", r"\bлен\b"],
    "голуб":  [r"\bголуб", r"\bblueberr"],
    "шпинат": [r"\bшпинат", r"\bшпин", r"\bspinach"],
    "паприк": [r"\bпаприк", r"\bпапр", r"\bpaprik"],
    "клюкв":  [r"\bклюкв", r"\bcranberr"],
    "спирул": [r"\bспирул", r"\bспир\b", r"\bspirul"],
    "стейк":  [r"\bстейк", r"\bsteak"],
    "неж":    [r"\bнеж", r"\bнежн"],
}

TYPE_PATTERNS = {
    "пауч":   [r"\bпауч", r"\bpouch"],
    "желе":   [r"\bжеле", r"\bjelly"],
    "паштет": [r"\bпаштет", r"\bпашет", r"\bпшт", r"\bпашт", r"\bpate"],
    "соус":   [r"\bсоус", r"\bsauce", r"\bsous"],
    "рагу":   [r"\bрагу", r"\bragout", r"\bragu"],
    "суп":    [r"\bсуп", r"\bsoup"],
    "ломт":   [r"\bломт", r"\bломтик", r"\bслайс"],
    "жаркое": [r"\bжаркое", r"\bжарк"],
    "влаж":   [r"\bвлаж"],
    "сух":    [r"\bсух"],
}

AUDIENCE_PATTERNS = {
    "котят":  [r"\bдля котят", r"\bд\.кот", r"\bд/кот", r"\bкотят", r"\bkitten", r"\bjunior"],
    "щенят":  [r"\bдля щенят", r"\bщенят", r"\bщенк", r"\bpuppy"],
    "взр":    [r"\bвзр", r"\bвзросл", r"\badult"],
    "стер":   [r"\bстер", r"\bстерилиз", r"\bстерл", r"\bsterile"],
    "пожил":  [r"\bпожил", r"\bsenior", r"\b7\+", r"\b7л", r"\b7лет", r"\bст\.7", r"\bст 7", r"\bстар"],
    "домкош": [r"\bдом\.кош", r"\bд\.кош", r"\bд/кош", r"\bдом\. кош"],
    "домсоб": [r"\bдом\.соб", r"\bд\.соб", r"\bд/соб", r"\bдом\. соб"],
    "кастр":  [r"\bкастр", r"\bкастрат"],
}

SUBLINE_PATTERNS = {
    "иммунитет":  [r"\bиммунитет", r"\bimmunity"],
    "зд_почек":   [r"\bпочек", r"\bkidney", r"\bз\.поч", r"\bз\. поч"],
    "зд_сустав":  [r"\bсуст", r"\bjoint"],
    "зд_полости": [r"\bп/рта", r"\bп\.рта", r"\bп рта", r"\bрта\b", r"\boral"],
    "кожа_шерсть":[r"\bкож", r"\bшерст", r"\bшер\.", r"\bhair", r"\bskin"],
    "чувствит":   [r"\bчувст", r"\bчув\.", r"\bsensitive"],
    "контроль_веса":[r"\bконтр вес", r"\bweight control"],
    "кастрир":    [r"\bкастрир", r"\bкастр"],
    "улов":       [r"\bулов", r"\bрыбак"],
    "мясной_пир": [r"\bмясной пир", r"\bмясн пир"],
    "телятинка":  [r"\bтелятинка", r"\bтелят аппет", r"\bтелятинка аппет"],
    "курочка":    [r"\bкурочк"],
    "мини":       [r"\bмини", r"\bmini", r"\bмин\.п", r"\bмал\.п", r"\bмал\b"],
    "круп":       [r"\bкруп", r"\blarge", r"\bбольш", r"\bкр\.п", r"\bср\.п", r"\bср/кр"],
    "средн":      [r"\bсредн", r"\bmedium"],
    "все_породы": [r"\bвс\.п", r"\bвсе породы", r"\bвсех пород"],
    "мал_породы": [r"\bмал\.п", r"\bмал пород", r"\bмел\.п", r"\bмелк", r"\bмал/мин", r"\bмин\.п"],
    "дом":        [r"\bдом\.кош", r"\bд\.кош", r"\bдом\. соб", r"\bд\.соб", r"\bпо-домашн", r"\bпо дом"],
    "крафт":      [r"\bкрафт", r"\bcraft"],
    "натур":      [r"\bнатурал", r"\bnatures", r"\bнатур", r"\bнейчерал"],
    "натуркол":   [r"\bнатуркол"],
    "здоровье":   [r"\bздоров"],
    "особ_уд":    [r"\bособ\.уд", r"\bособ удовл", r"\bspecial pleasure"],
    "коллекц":    [r"\bколлекц", r"\bcollection"],
    "рыбная_кол": [r"\bрыбная кол", r"\bрыбная\b"],
    "стейк_меню": [r"\bстейк меню", r"\bстейк"],
    "неж":        [r"\bнеж"],
}

MIX_PATTERNS = [r"\bмикс", r"\bmix\b", r"\bmiх\b"]

WEIGHT_RE = re.compile(r"(\d+[.,]?\d*)\s*(кг|kg|г|g)", re.IGNORECASE)
MULTIPACK_RE = re.compile(r"(\d+)\s*\*\s*(\d+[.,]?\d*)\s*(кг|kg|г|g)", re.IGNORECASE)


def extract_grams_m(text, WN, SW, LM, MM):
    if not isinstance(text, str): return set()
    s = text.lower().replace("ё", "е")
    grams = set()
    for m in MULTIPACK_RE.finditer(s):
        val = float(m.group(2).replace(",", "."))
        unit = m.group(3).lower()
        g = val * 1000 if unit in ("кг", "kg") else val
        g = int(round(g))
        g = WN.get(g, g); grams.add(g)
    for m in WEIGHT_RE.finditer(s):
        val = float(m.group(1).replace(",", "."))
        unit = m.group(2).lower()
        g = int(round(val * 1000)) if unit in ("кг", "kg") else int(round(val))
        g = WN.get(g, g); grams.add(g)
    for marker, g in LM.items():
        if marker in s:
            g = WN.get(g, g); grams.add(g)
    for marker, g in MM.items():
        if marker in s:
            g = WN.get(g, g); grams.add(g)
    return grams


def extract_grams_nm(text, WN, SW, LM, MM):
    if not isinstance(text, str): return set()
    s = text.lower().replace("ё", "е")
    out = set()
    for m in MULTIPACK_RE.finditer(s):
        n = int(m.group(1))
        val = float(m.group(2).replace(",", "."))
        unit = m.group(3).lower()
        g = val * 1000 if unit in ("кг", "kg") else val
        g = int(round(g))
        g = WN.get(g, g)
        out.add((n, g))
    return out


def parse_onec_grams_m(w, WN):
    s = safe_str(w).replace(",", ".")
    if not s: return set()
    try:
        g = int(round(float(s) * 1000))
    except (ValueError, TypeError):
        return set()
    return {WN.get(g, g)}


def extract_brand_lsv(text, BRAND_LSV):
    if not isinstance(text, str): return ""
    s_up = text.upper()
    for b in BRAND_LSV.keys():
        if b.upper() in s_up: return b
    return ""


def extract_brand_onec(text, BRAND_ONEC):
    if not isinstance(text, str): return ""
    s = text.lower().replace("ё", "е")
    for brand, rods in BRAND_ONEC.items():
        for r in rods:
            if r.lower().replace("ё", "е") in s: return brand
    return ""


def extract_set_regex(text, patterns):
    if not isinstance(text, str): return set()
    s = text.lower().replace("ё", "е")
    out = set()
    for canon, plist in patterns.items():
        for p in plist:
            try:
                if re.search(p, s):
                    out.add(canon); break
            except re.error:
                if p in s:
                    out.add(canon); break
    return out


def extract_mix(text, patterns):
    if not isinstance(text, str): return set()
    s = text.lower().replace("ё", "е")
    for p in patterns:
        try:
            if re.search(p, s):
                return {"mix"}
        except re.error:
            if p in s:
                return {"mix"}
    return set()


def main():
    print("#" * 130)
    print("# ВЫГРУЗКА ВСЕХ SKU 2026 В EXCEL (для ручного сопоставления)")
    print(f"# Файл:  {RUN_FILE}")
    print(f"# Время: {RUN_TIME}")
    print("#" * 130)

    sep("1. Справочники")
    b = load_py(BRAND_PATH, "spr_brand")
    w = load_py(WEIGHT_PATH, "spr_weight")
    BRAND_LSV = b.BRAND_LSV; BRAND_ONEC = b.BRAND_ONEC
    WN = w.WEIGHT_NORMALIZE; SW = w.SPECIAL_WEIGHT
    LM = w.LIQUID_MARKERS; MM = w.MULTYPACK_MARKERS

    _spec = importlib.util.spec_from_file_location("config", CONFIG_PATH)
    config = importlib.util.module_from_spec(_spec)
    _spec.loader.exec_module(config)

    # ============================================================
    # 2. SALES — все уникальные за 2026
    # ============================================================
    sep("2. Sales 2026 — все уникальные")
    sales = pd.read_parquet(config.PARQUET_SALES,
                            columns=["product_name_ru", "ean", "zrep", "brand",
                                     "sku_size", "mars_year", "mars_period",
                                     "DistributorSalesOutLSV", "SalesQuantity"])
    sales["_year"] = sales["mars_year"].astype(str).str.strip()
    sales["_per"] = sales["mars_period"].astype(str).str.strip()
    sales["_sum"] = sales["DistributorSalesOutLSV"].map(to_float)
    sales["_qty"] = sales["SalesQuantity"].map(to_float)
    s26 = sales[(sales["_year"] == YEAR) & (sales["_per"].isin(PERIODS))].copy()
    print(f"Строк Sales 2026: {len(s26):,}")

    # Аггрегация по product_name_ru — LSV, qty, EAN
    sku_s = (s26.groupby("product_name_ru")
             .agg(
                 EAN=("ean", lambda s: safe_str(s.dropna().iloc[0] if len(s.dropna()) else "").split(".")[0]),
                 zrep=("zrep", lambda s: safe_str(s.dropna().iloc[0] if len(s.dropna()) else "").split(".")[0]),
                 brand_raw=("brand", "first"),
                 sku_size=("sku_size", "first"),
                 LSV_2026=("_sum", "sum"),
                 Qty_2026=("_qty", "sum"),
                 n_rows=("_sum", "size"))
             .reset_index()
             .sort_values("LSV_2026", ascending=False)
             .reset_index(drop=True))
    print(f"Sales SKU (product_name_ru): {len(sku_s)}")

    # Ключи
    sku_s["_name_clean"] = sku_s["product_name_ru"].apply(lambda s: clean_name(safe_str(s)))
    sku_s["_brand"] = sku_s.apply(
        lambda r: extract_brand_lsv(safe_str(r["_name_clean"]), BRAND_LSV)
                  or safe_str(r["brand_raw"]).upper(), axis=1)
    sku_s["_grams_m"] = sku_s.apply(
        lambda r: extract_grams_m(safe_str(r["sku_size"]), WN, SW, LM, MM) or
                  extract_grams_m(safe_str(r["_name_clean"]), WN, SW, LM, MM), axis=1)
    sku_s["_type"] = sku_s["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), TYPE_PATTERNS))
    sku_s["_taste"] = sku_s["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), TASTE_PATTERNS))
    sku_s["_aud"] = sku_s["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), AUDIENCE_PATTERNS))
    sku_s["_subline"] = sku_s["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), SUBLINE_PATTERNS))
    sku_s["_mix"] = sku_s["_name_clean"].apply(lambda s: extract_mix(safe_str(s), MIX_PATTERNS))

    # ============================================================
    # 3. 1С — все уникальные за 2026
    # ============================================================
    sep("3. 1С 2026 — все уникальные")
    onec = pd.read_parquet(config.PARQUET_1C,
                           columns=["Номенклатура", "Родитель", "Вес", "ПериодМарс",
                                    "Себестоимость БЕЗ НДС", "Количество"])
    onec["_per"] = onec["ПериодМарс"].astype(str).str.strip()
    onec["_sebest"] = onec["Себестоимость БЕЗ НДС"].map(to_float)
    onec["_qty"] = onec["Количество"].map(to_float)
    o26 = onec[onec["_per"].isin(PERIODS)].copy()
    print(f"Строк 1С 2026: {len(o26):,}")

    sku_o = (o26.groupby("Номенклатура")
             .agg(
                 Родитель=("Родитель", "first"),
                 Вес=("Вес", "first"),
                 Себест_2026=("_sebest", "sum"),
                 Qty_2026=("_qty", "sum"),
                 n_rows=("_sebest", "size"))
             .reset_index()
             .sort_values("Себест_2026", ascending=False)
             .reset_index(drop=True))
    print(f"1С SKU (Номенклатура): {len(sku_o)}")

    sku_o["_name_clean"] = sku_o["Номенклатура"].apply(lambda s: clean_name(safe_str(s)))
    sku_o["_brand"] = sku_o.apply(
        lambda r: extract_brand_onec(safe_str(r["_name_clean"]), BRAND_ONEC)
                  or extract_brand_onec(safe_str(r["Родитель"]), BRAND_ONEC), axis=1)
    sku_o["_grams_m"] = sku_o.apply(
        lambda r: parse_onec_grams_m(r["Вес"], WN) or
                  extract_grams_m(safe_str(r["_name_clean"]), WN, SW, LM, MM), axis=1)
    sku_o["_type"] = sku_o["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), TYPE_PATTERNS))
    sku_o["_taste"] = sku_o["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), TASTE_PATTERNS))
    sku_o["_aud"] = sku_o["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), AUDIENCE_PATTERNS))
    sku_o["_subline"] = sku_o["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), SUBLINE_PATTERNS))
    sku_o["_mix"] = sku_o["_name_clean"].apply(lambda s: extract_mix(safe_str(s), MIX_PATTERNS))

    # ============================================================
    # 4. ВЫГРУЗКА EXCEL
    # ============================================================
    sep("4. Выгрузка Excel")

    # --- Sales ---
    df_s = pd.DataFrame({
        "№": range(1, len(sku_s) + 1),
        "product_name_ru": sku_s["product_name_ru"].apply(safe_str),
        "EAN": sku_s["EAN"],
        "zrep": sku_s["zrep"],
        "brand_норм": sku_s["_brand"],
        "grams": sku_s["_grams_m"].apply(lambda x: ",".join(str(i) for i in sorted(x))),
        "type": sku_s["_type"].apply(lambda x: ",".join(sorted(x))),
        "taste": sku_s["_taste"].apply(lambda x: ",".join(sorted(x))),
        "aud": sku_s["_aud"].apply(lambda x: ",".join(sorted(x))),
        "subline": sku_s["_subline"].apply(lambda x: ",".join(sorted(x))),
        "mix": sku_s["_mix"].apply(lambda x: ",".join(sorted(x))),
        "LSV_2026": sku_s["LSV_2026"].round(2),
        "Qty_2026": sku_s["Qty_2026"].round(2),
        "n_rows": sku_s["n_rows"],
        "Пара_1С": "",   # ← для ручного заполнения (Номенклатура из 1С)
    })
    df_s.to_excel(XLSX_SALES, index=False)
    print(f"  Sales: {XLSX_SALES}")
    print(f"         {len(df_s)} строк × {len(df_s.columns)} колонок")

    # --- 1С ---
    df_o = pd.DataFrame({
        "№": range(1, len(sku_o) + 1),
        "Номенклатура": sku_o["Номенклатура"].apply(safe_str),
        "Родитель": sku_o["Родитель"].apply(safe_str),
        "Вес": sku_o["Вес"].apply(safe_str),
        "brand_норм": sku_o["_brand"],
        "grams": sku_o["_grams_m"].apply(lambda x: ",".join(str(i) for i in sorted(x))),
        "type": sku_o["_type"].apply(lambda x: ",".join(sorted(x))),
        "taste": sku_o["_taste"].apply(lambda x: ",".join(sorted(x))),
        "aud": sku_o["_aud"].apply(lambda x: ",".join(sorted(x))),
        "subline": sku_o["_subline"].apply(lambda x: ",".join(sorted(x))),
        "mix": sku_o["_mix"].apply(lambda x: ",".join(sorted(x))),
        "Себест_2026": sku_o["Себест_2026"].round(2),
        "Qty_2026": sku_o["Qty_2026"].round(2),
        "n_rows": sku_o["n_rows"],
        "Пара_Дашборд": "",   # ← для ручного заполнения (product_name_ru из Sales)
    })
    df_o.to_excel(XLSX_ONEC, index=False)
    print(f"  1С:    {XLSX_ONEC}")
    print(f"         {len(df_o)} строк × {len(df_o.columns)} колонок")

    sep("ИТОГ")
    print(f"  Sales SKU:  {len(sku_s)}")
    print(f"  1С SKU:     {len(sku_o)}")
    print(f"  Excel Sales: {XLSX_SALES}")
    print(f"  Excel 1С:    {XLSX_ONEC}")
    print()
    print("  КАК РАБОТАТЬ:")
    print("  1. Открыть SKU_дашборд_все_2026.xlsx")
    print("  2. В колонке 'Пара_1С' написать для каждой строки Номенклатуру из 1С (если есть).")
    print("  3. Открыть SKU_1С_все_2026.xlsx")
    print("  4. В колонке 'Пара_Дашборд' написать product_name_ru из Sales (если есть).")
    print("  5. Прислать оба файла — сгенерирую Справочник_SKU_для_Python.py.")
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