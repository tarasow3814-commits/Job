# проверка_трёх_вариантов_v1.py
# -*- coding: utf-8 -*-
# Назначение: сравнить три варианта сопоставления SKU↔Номенклатура:
#             A) как в v8 (306 Sales, 1:1)
#             B) схлопнуть дубли Sales по EAN, потом 1:1
#             C) 1С без пары отдать нескольким Sales (1:N)
#             Считаем пары / без пары / уникальные EAN.
# Вход:  sales_all.parquet, 1c_all.parquet, справочники, каталог Mars
# Выход: ...\Логи\проверка_трёх_вариантов_v1.log
# Запуск:
#   python "# проверка_трёх_вариантов_v1.py"

import os
import re
import sys
import time
import importlib.util
from collections import defaultdict
from datetime import datetime

import pandas as pd

RUN_START = time.time()
RUN_TIME = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
RUN_FILE = os.path.abspath(__file__)

CONFIG_PATH  = r"y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\Код\config.py"
SPRAV_DIR    = r"y:\Тарасов М.А\Справочные данные"
BRAND_PATH   = os.path.join(SPRAV_DIR, "Справочник Бренд для Python.py")
WEIGHT_PATH  = os.path.join(SPRAV_DIR, "Справочник Вес для Python.py")
LOG_DIR = r"c:\Users\m.tarasov\Documents\Рабочие документы\2026-09 Сентябрь\2026-09-30\Логи"
LOG_PATH = os.path.join(LOG_DIR, "проверка_трёх_вариантов_v1.log")

YEAR = "2026"
PERIODS = ["1","2","3","4","5","6","7","8","9"]


class Tee:
    def __init__(self, path):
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


def score_pair(s, o):
    sc = 0; keys = []
    if s["_brand"] and o["_brand"] and s["_brand"] == o["_brand"]:
        sc += 1; keys.append("brand")
    if s["_grams_m"] and o["_grams_m"] and (s["_grams_m"] & o["_grams_m"]):
        sc += 1; keys.append("grams")
    if s["_type"] == o["_type"]:
        sc += 1; keys.append("type")
    if s["_taste"] == o["_taste"]:
        sc += 1; keys.append("taste")
    if s["_aud"] == o["_aud"]:
        sc += 1; keys.append("aud")
    if s["_subline"] == o["_subline"]:
        sc += 1; keys.append("subline")
    if s["_mix"] == o["_mix"]:
        sc += 1; keys.append("mix")
    nm_match = bool(s["_grams_nm"] and o["_grams_nm"] and (s["_grams_nm"] & o["_grams_nm"]))
    return sc, (sc + 1 if nm_match else sc), keys


def match_simple(sku_s, sku_o):
    """1:1 жадный — для вариантов A и B. Возвращает (matched, used_s, used_o)."""
    used_s = set(); used_o = set()
    matched = []
    # strict
    pairs = []
    for si, s in sku_s.iterrows():
        for oi, o in sku_o.iterrows():
            sc_base, sc_total, keys = score_pair(s, o)
            if sc_base == 7 and sc_total == 8:
                pairs.append((8, si, oi, keys, "strict"))
    pairs.sort(key=lambda x: (-x[0], x[1], x[2]))
    for sc, si, oi, keys, mode in pairs:
        if si in used_s or oi in used_o: continue
        used_s.add(si); used_o.add(oi)
        matched.append((si, oi, sc, keys, mode))
    # loose
    pairs2 = []
    for si, s in sku_s.iterrows():
        if si in used_s: continue
        for oi, o in sku_o.iterrows():
            if oi in used_o: continue
            sc_base, sc_total, keys = score_pair(s, o)
            if sc_base == 7:
                pairs2.append((7, si, oi, keys, "loose"))
    pairs2.sort(key=lambda x: (-x[0], x[1], x[2]))
    for sc, si, oi, keys, mode in pairs2:
        if si in used_s or oi in used_o: continue
        used_s.add(si); used_o.add(oi)
        matched.append((si, oi, sc, keys, mode))
    return matched, used_s, used_o


def main():
    print("#" * 130)
    print("# ПРОВЕРКА ТРЁХ ВАРИАНТОВ (A / B / C)")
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

    sep("2. Sales 2026 — загрузка и подготовка")
    sales = pd.read_parquet(config.PARQUET_SALES,
                            columns=["product_name_ru", "ean", "zrep", "brand",
                                     "sku_size", "mars_year", "mars_period"])
    sales["_year"] = sales["mars_year"].astype(str).str.strip()
    sales["_per"] = sales["mars_period"].astype(str).str.strip()
    s26 = sales[(sales["_year"] == YEAR) & (sales["_per"].isin(PERIODS))]

    def build_sku_s(df, name_col="product_name_ru"):
        sku = df.drop_duplicates(name_col)[
            [name_col, "ean", "zrep", "brand", "sku_size"]].copy().reset_index(drop=True)
        sku["_name_clean"] = sku[name_col].apply(lambda s: clean_name(safe_str(s)))
        sku["_ean"] = sku["ean"].apply(lambda x: safe_str(x).split(".")[0])
        sku["_brand"] = sku.apply(
            lambda r: extract_brand_lsv(safe_str(r["_name_clean"]), BRAND_LSV)
                      or safe_str(r["brand"]).upper(), axis=1)
        sku["_grams_m"] = sku.apply(
            lambda r: extract_grams_m(safe_str(r["sku_size"]), WN, SW, LM, MM) or
                      extract_grams_m(safe_str(r["_name_clean"]), WN, SW, LM, MM),
            axis=1)
        sku["_grams_nm"] = sku.apply(
            lambda r: extract_grams_nm(safe_str(r["sku_size"]), WN, SW, LM, MM) or
                      extract_grams_nm(safe_str(r["_name_clean"]), WN, SW, LM, MM),
            axis=1)
        sku["_type"] = sku["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), TYPE_PATTERNS))
        sku["_taste"] = sku["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), TASTE_PATTERNS))
        sku["_aud"] = sku["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), AUDIENCE_PATTERNS))
        sku["_subline"] = sku["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), SUBLINE_PATTERNS))
        sku["_mix"] = sku["_name_clean"].apply(lambda s: extract_mix(safe_str(s), MIX_PATTERNS))
        return sku

    sku_s_full = build_sku_s(s26)
    print(f"Sales SKU (полный): {len(sku_s_full)}")

    # Схлопывание по EAN — вариант B
    # Группируем по EAN, оставляем первый product_name_ru
    sku_s_ean = (s26.dropna(subset=["ean"])
                 .drop_duplicates("ean")
                 [["product_name_ru", "ean", "zrep", "brand", "sku_size"]]
                 .copy().reset_index(drop=True))
    # Пересчитываем
    sku_s_ean = build_sku_s(sku_s_ean)
    print(f"Sales SKU (по EAN): {len(sku_s_ean)}")

    sep("3. 1С 2026 — загрузка и подготовка")
    onec = pd.read_parquet(config.PARQUET_1C,
                           columns=["Номенклатура", "Родитель", "Вес", "ПериодМарс"])
    onec["_per"] = onec["ПериодМарс"].astype(str).str.strip()
    o26 = onec[onec["_per"].isin(PERIODS)]
    sku_o = o26.drop_duplicates("Номенклатура")[
        ["Номенклатура", "Родитель", "Вес"]].copy().reset_index(drop=True)

    sku_o["_name_clean"] = sku_o["Номенклатура"].apply(lambda s: clean_name(safe_str(s)))
    sku_o["_brand"] = sku_o.apply(
        lambda r: extract_brand_onec(safe_str(r["_name_clean"]), BRAND_ONEC)
                  or extract_brand_onec(safe_str(r["Родитель"]), BRAND_ONEC), axis=1)
    sku_o["_grams_m"] = sku_o.apply(
        lambda r: parse_onec_grams_m(r["Вес"], WN) or
                  extract_grams_m(safe_str(r["_name_clean"]), WN, SW, LM, MM),
        axis=1)
    sku_o["_grams_nm"] = sku_o["_name_clean"].apply(
        lambda s: extract_grams_nm(safe_str(s), WN, SW, LM, MM))
    sku_o["_type"] = sku_o["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), TYPE_PATTERNS))
    sku_o["_taste"] = sku_o["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), TASTE_PATTERNS))
    sku_o["_aud"] = sku_o["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), AUDIENCE_PATTERNS))
    sku_o["_subline"] = sku_o["_name_clean"].apply(lambda s: extract_set_regex(safe_str(s), SUBLINE_PATTERNS))
    sku_o["_mix"] = sku_o["_name_clean"].apply(lambda s: extract_mix(safe_str(s), MIX_PATTERNS))
    print(f"1С SKU: {len(sku_o)}")

    # ============================================================
    # ВАРИАНТ A
    # ============================================================
    sep("4. ВАРИАНТ A (как v8, 306 Sales, 1:1)")
    matched_a, used_s_a, used_o_a = match_simple(sku_s_full, sku_o)
    unmatched_s_a = [i for i in sku_s_full.index if i not in used_s_a]
    unmatched_o_a = [i for i in sku_o.index if i not in used_o_a]
    ean_a = {sku_s_full.loc[i]["_ean"] for i in unmatched_s_a if sku_s_full.loc[i]["_ean"]}
    print(f"  Строгих:                 {sum(1 for m in matched_a if m[4]=='strict')}")
    print(f"  Мягких:                  {sum(1 for m in matched_a if m[4]=='loose')}")
    print(f"  Итого пар:               {len(matched_a)}")
    print(f"  Sales без пары (SKU):    {len(unmatched_s_a)}")
    print(f"  Sales без пары (EAN):    {len(ean_a)}")
    print(f"  1С без пары:             {len(unmatched_o_a)}")

    # ============================================================
    # ВАРИАНТ B
    # ============================================================
    sep("5. ВАРИАНТ B (схлопнуть Sales по EAN)")
    matched_b, used_s_b, used_o_b = match_simple(sku_s_ean, sku_o)
    unmatched_s_b = [i for i in sku_s_ean.index if i not in used_s_b]
    unmatched_o_b = [i for i in sku_o.index if i not in used_o_b]
    ean_b = {sku_s_ean.loc[i]["_ean"] for i in unmatched_s_b if sku_s_ean.loc[i]["_ean"]}
    print(f"  Строгих:                 {sum(1 for m in matched_b if m[4]=='strict')}")
    print(f"  Мягких:                  {sum(1 for m in matched_b if m[4]=='loose')}")
    print(f"  Итого пар:               {len(matched_b)}")
    print(f"  Sales без пары (SKU):    {len(unmatched_s_b)}")
    print(f"  Sales без пары (EAN):    {len(ean_b)}")
    print(f"  1С без пары:             {len(unmatched_o_b)}")

    # ============================================================
    # ВАРИАНТ C (на базе A) — 1:N
    # ============================================================
    sep("6. ВАРИАНТ C (на базе A: 1С без пары → несколько Sales)")
    # Берём результат A. Для каждого 1С без пары — ищем ВСЕ Sales с score 7.
    used_o_after_a = set(oi for _, oi, _, _, _ in matched_a)
    used_s_after_a = set(si for si, _, _, _, _ in matched_a)
    extra_pairs = []  # (si, oi, sc, keys)
    # Соберём все 1С без пары
    unmatched_o_after_a = [i for i in sku_o.index if i not in used_o_after_a]
    # Для каждого — ищем всех Sales с sc_base == 7
    cand_by_o = defaultdict(list)
    for oi in unmatched_o_after_a:
        o = sku_o.loc[oi]
        for si, s in sku_s_full.iterrows():
            sc_base, sc_total, keys = score_pair(s, o)
            if sc_base == 7:
                cand_by_o[oi].append((si, sc_base, keys))
    # Раздаём: каждый 1С отдаём ВСЕМ подходящим Sales (в т.ч. занятым)
    for oi, cands in cand_by_o.items():
        for si, sc, keys in cands:
            extra_pairs.append((si, oi, sc, keys))

    print(f"  Пар после A:             {len(matched_a)}")
    print(f"  Дополнительных пар (1:N): {len(extra_pairs)}")
    print(f"  Итого пар (A+C):         {len(matched_a) + len(extra_pairs)}")
    # Какие Sales получили пару через 1:N
    sales_from_extra = {si for si, _, _, _ in extra_pairs}
    new_sales_covered = sales_from_extra - used_s_after_a
    print(f"  Из них Sales, ранее без пары: {len(new_sales_covered)}")
    # Сколько Sales сматчилось хотя бы один раз
    used_s_final = used_s_after_a | sales_from_extra
    unmatched_s_final = [i for i in sku_s_full.index if i not in used_s_final]
    print(f"  Sales без пары после A+C: {len(unmatched_s_final)}")
    print(f"  Sales без пары (EAN):     {len({sku_s_full.loc[i]['_ean'] for i in unmatched_s_final if sku_s_full.loc[i]['_ean']})}")

    # ============================================================
    # Сравнение
    # ============================================================
    sep("7. СРАВНЕНИЕ")
    print(f"  {'Показатель':<40s}  {'A':>10s}  {'B':>10s}  {'C (A+1:N)':>12s}")
    print(f"  {'-'*40}  {'-'*10}  {'-'*10}  {'-'*12}")
    print(f"  {'Строгих пар':<40s}  {sum(1 for m in matched_a if m[4]=='strict'):>10d}  {sum(1 for m in matched_b if m[4]=='strict'):>10d}  {sum(1 for m in matched_a if m[4]=='strict'):>12d}")
    print(f"  {'Мягких пар':<40s}  {sum(1 for m in matched_a if m[4]=='loose'):>10d}  {sum(1 for m in matched_b if m[4]=='loose'):>10d}  {sum(1 for m in matched_a if m[4]=='loose'):>12d}")
    print(f"  {'Итого пар':<40s}  {len(matched_a):>10d}  {len(matched_b):>10d}  {len(matched_a)+len(extra_pairs):>12d}")
    print(f"  {'Sales без пары (SKU)':<40s}  {len(unmatched_s_a):>10d}  {len(unmatched_s_b):>10d}  {len(unmatched_s_final):>12d}")
    print(f"  {'Sales без пары (EAN)':<40s}  {len(ean_a):>10d}  {len(ean_b):>10d}  {len({sku_s_full.loc[i]['_ean'] for i in unmatched_s_final if sku_s_full.loc[i]['_ean']}):>12d}")
    print(f"  {'1С без пары':<40s}  {len(unmatched_o_a):>10d}  {len(unmatched_o_b):>10d}  {len(unmatched_o_a):>12d}")

    # ============================================================
    # Примеры Sales без пары в каждом варианте
    # ============================================================
    sep("8. ПРИМЕРЫ Sales без пары — вариант B (по EAN)")
    for i, idx in enumerate(unmatched_s_b[:30], 1):
        print(f"  [{i:3d}] EAN={sku_s_ean.loc[idx]['_ean']:>15s}  '{safe_str(sku_s_ean.loc[idx]['product_name_ru'])}'")

    sep("9. ПРИМЕРЫ Sales без пары — вариант C (после 1:N)")
    for i, idx in enumerate(unmatched_s_final[:30], 1):
        print(f"  [{i:3d}] EAN={sku_s_full.loc[idx]['_ean']:>15s}  '{safe_str(sku_s_full.loc[idx]['product_name_ru'])}'")

    sep("ИТОГ")
    print(f"  Лог: {LOG_PATH}")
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