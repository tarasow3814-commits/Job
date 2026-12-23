# сводная_все_сети_суммы_p1_p9_v2.py
# -*- coding: utf-8 -*-
# ============================================================
# Файл: сводная_все_сети_суммы_p1_p9_v2.py
# Назначение:
#   Сводная по ВСЕМ сетям за P1..P9 2026 — источник ОБЪЕДИНЁННАЯ мегабаза v2.
#   LSV берём из строк Sales (both|sales_only), себестоимость — из строк 1С
#   (both|onec_only). Сеть — готовая колонка Сеть_норм.
#
#   Логика та же, что в сводная_все_сети_суммы_p1_p9_v1.py, но без чтения
#   двух отдельных parquet: всё уже в мегабазе.
#
# Запуск:
#   python "сводная_все_сети_суммы_p1_p9_v2.py"
# ============================================================

import os
import time
import importlib.util
import traceback
from datetime import datetime

import pandas as pd


# ============================================================
# ПАРАМЕТРЫ
# ============================================================
LOG_DIR = r"c:\Users\m.tarasov\Documents\Рабочие документы\2026-10 Октябрь\2026-10-02\Логи"
LOG_FILE_NAME = "сводная_все_сети_суммы_p1_p9_v2.log"

MEGABASE_PATH = r"y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\База\База_данных_Python_Корма_v2.parquet"
CONFIG_PATH   = r"y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\Код\config.py"
SPR_TT_PATH   = r"y:\Тарасов М.А\Справочные данные\Справочник_ТТ_для_Python.py"

YEAR = "2026"
PERIODS = ["1", "2", "3", "4", "5", "6", "7", "8", "9"]

W_NET = 26


# ============================================================
# ЛОГ
# ============================================================
os.makedirs(LOG_DIR, exist_ok=True)
LOG_FILE = os.path.join(LOG_DIR, LOG_FILE_NAME)

RUN_START = time.time()
RUN_FILE = os.path.abspath(__file__)
RUN_TIME = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

_log_fh = open(LOG_FILE, "w", encoding="utf-8")


def log(*args):
    msg = " ".join(str(a) for a in args)
    print(msg)
    _log_fh.write(msg + "\n")
    _log_fh.flush()


def sep(title):
    log("")
    log("=" * 130)
    log(title)
    log("=" * 130)


def to_float(x):
    if x is None:
        return 0.0
    try:
        return float(str(x).replace(",", "."))
    except Exception:
        return 0.0


def fmt_money(x):
    try:
        return "{:,.2f}".format(float(x))
    except Exception:
        return "0.00"


def fmt_int(x):
    try:
        return "{:,}".format(int(x))
    except Exception:
        return str(x)


def norm_ch(v):
    if v is None:
        return ""
    s = str(v).strip()
    if s == "":
        return ""
    s = s.replace(" ", "")
    try:
        f = float(s)
        if f == int(f):
            return str(int(f))
    except (TypeError, ValueError):
        pass
    return s


def safe_str(v):
    if v is None:
        return ""
    s = str(v).strip()
    if s.lower() in ("nan", "none"):
        return ""
    return s


# ============================================================
# MAIN
# ============================================================
def main():

    log("#" * 130)
    log("# СВОДНАЯ: ВСЕ СЕТИ — P1..P9 2026 (из объединённой мегабазы v2)")
    log("# Файл:    " + RUN_FILE)
    log("# Время:   " + RUN_TIME)
    log("# Мегабаза: " + MEGABASE_PATH)
    log("#" * 130)

    # ----------------------------------------------------------
    # 1. Справочники
    # ----------------------------------------------------------
    sep("1. Справочники")

    _spec = importlib.util.spec_from_file_location("config", CONFIG_PATH)
    config = importlib.util.module_from_spec(_spec)
    _spec.loader.exec_module(config)

    _spec = importlib.util.spec_from_file_location("spr_tt", SPR_TT_PATH)
    spr_tt = importlib.util.module_from_spec(_spec)
    _spec.loader.exec_module(spr_tt)
    TT_MAP = spr_tt.TT_MAP
    BY_CONTRAGENT = spr_tt.BY_CONTRAGENT

    log("TT_MAP:        " + str(len(TT_MAP)))
    log("BY_CONTRAGENT: " + str(len(BY_CONTRAGENT)))

    # ----------------------------------------------------------
    # 2. Мегабаза v2 — загрузка нужных колонок
    # ----------------------------------------------------------
    sep("2. Мегабаза v2 — загрузка")

    # Точные имена колонок из разведки.
    COLS = [
        # Sales-часть
        "_ch", "_date", "_year", "_per", "_lsv",
        "pos_chicago_code",
        # ключи join (единые для обеих сторон)
        "_join_ch", "_join_date", "_join_norm",
        # 1С-часть (с префиксом onec_)
        "onec_Контрагент",
        "onec_ПериодМарс",
        "onec_Себестоимость БЕЗ НДС",
        "onec_Номенклатура",
        "onec_Сеть",
        "onec_Категория марс корма",
        # Норм (для контроля)
        "_onec_norm",
        "onec__nom_norm",
        # Готовые производные
        "Сеть_норм",
        "n_kt",
        "Статус_сопоставления",
    ]

    # читаем только эти колонки — экономия памяти и времени
    df_schema = pd.read_parquet(MEGABASE_PATH, columns=COLS)
    log("Прочитано строк: " + "{:,}".format(len(df_schema)))
    log("Колонок:         " + str(len(df_schema.columns)))

    mb = df_schema

    # ----------------------------------------------------------
    # 3. Фильтр по периодам
    # ----------------------------------------------------------
    sep("3. Фильтр P1..P9 2026")

    mb["_year_s"] = mb["_year"].astype(str).str.strip()
    mb["_per_s"]  = mb["_per"].astype(str).str.strip()
    mb["_per_o"]  = mb["onec_ПериодМарс"].astype(str).str.strip()

    mask_sales = (mb["_year_s"] == YEAR) & (mb["_per_s"].isin(PERIODS))
    mask_onec  = mb["_per_o"].isin(PERIODS)

    # строка попадает в выборку, если хотя бы одна её часть в P1..P9 2026
    mb = mb[mask_sales | mask_onec].copy()

    log("После фильтра: " + "{:,}".format(len(mb)))
    log("  строк с Sales-частью (P1..P9 2026): " + "{:,}".format(int(mask_sales.sum())))
    log("  строк с 1С-частью (P1..P9):         " + "{:,}".format(int(mask_onec.sum())))

    # ----------------------------------------------------------
    # 4. Суммы
    # ----------------------------------------------------------
    sep("4. Суммы")

    mb["_lsv_f"] = mb["_lsv"].map(to_float)
    mb["_seb_f"] = mb["onec_Себестоимость БЕЗ НДС"].map(to_float)

    is_sales = mb["Статус_сопоставления"].isin(["both", "sales_only"])
    is_onec  = mb["Статус_сопоставления"].isin(["both", "onec_only"])

    mb.loc[~is_sales, "_lsv_f"] = 0.0
    mb.loc[~is_onec,  "_seb_f"] = 0.0

    log("LSV суммарно (все Sales-строки):      " + fmt_money(mb["_lsv_f"].sum()))
    log("Себестоимость суммарно (все 1С-строки): " + fmt_money(mb["_seb_f"].sum()))
    log("LSV - Себест:                          " + fmt_money(mb["_lsv_f"].sum() - mb["_seb_f"].sum()))

    # ----------------------------------------------------------
    # 5. Сеть — готовая колонка Сеть_норм
    # ----------------------------------------------------------
    sep("5. Сеть_норм")

    mb["_net"] = mb["Сеть_норм"].astype(str).str.strip().replace("", "Не сеть").fillna("Не сеть")

    log("Строк 'Не сеть': " + "{:,}".format(int((mb["_net"] == "Не сеть").sum())))

    # ----------------------------------------------------------
    # 6. Индексы справочника
    # ----------------------------------------------------------
    ch_has_kt = {}
    kt_from_ttmap = set()
    for ch, rec in TT_MAP.items():
        ch_n = norm_ch(ch)
        if not ch_n:
            continue
        kts = rec.get("Контрагенты") or []
        kt_list = [safe_str(x) for x in kts if safe_str(x)]
        ch_has_kt[ch_n] = (len(kt_list) > 0)
        for k in kt_list:
            kt_from_ttmap.add(k)

    kt_has_ch = {}
    for kt, rec in BY_CONTRAGENT.items():
        kt_s = safe_str(kt)
        if not kt_s:
            continue
        chs = rec.get("pos_chicago_code") or rec.get("Chicago") or []
        ch_list = [norm_ch(x) for x in chs if norm_ch(x)]
        kt_has_ch[kt_s] = (len(ch_list) > 0)

    # ----------------------------------------------------------
    # 7. Агрегация по сетям
    # ----------------------------------------------------------
    sep("7. Агрегация по сетям")

    mb["_ch_n"] = mb["_ch"].astype(str).str.strip().apply(norm_ch)
    mb["_kt_n"] = mb["onec_Контрагент"].astype(str).str.strip()

    rows = []
    for net, g in mb.groupby("_net", dropna=False):
        net_s = safe_str(net) or "Не сеть"

        lsv = float(g["_lsv_f"].sum())
        seb = float(g["_seb_f"].sum())

        # ТТ дашборда — уникальные Chicago из Sales-строк
        is_sales_g = g["Статус_сопоставления"].isin(["both", "sales_only"])
        ch_set = set(g.loc[is_sales_g, "_ch_n"])
        ch_set = {c for c in ch_set if c}

        # ТТ 1С — уникальные Контрагенты из 1С-строк
        is_onec_g = g["Статус_сопоставления"].isin(["both", "onec_only"])
        kt_set = set(g.loc[is_onec_g, "_kt_n"])
        kt_set = {k for k in kt_set if k and k.lower() not in ("nan", "none")}

        tt_dash = len(ch_set)
        tt_1c   = len(kt_set)

        tt_norm = 0
        tt_no_kt = 0
        for ch in ch_set:
            if ch_has_kt.get(ch, False):
                tt_norm += 1
            else:
                tt_no_kt += 1

        tt_kt_no_ch = 0
        for kt in kt_set:
            in_bc = kt_has_ch.get(kt, False)
            in_tt = kt in kt_from_ttmap
            if (not in_bc) and (not in_tt):
                tt_kt_no_ch += 1

        n_both       = int((g["Статус_сопоставления"] == "both").sum())
        n_sales_only = int((g["Статус_сопоставления"] == "sales_only").sum())
        n_onec_only  = int((g["Статус_сопоставления"] == "onec_only").sum())

        rows.append({
            "Сеть": net_s,
            "LSV": lsv,
            "ТТ Дашборда": tt_dash,
            "Себестоимость": seb,
            "ТТ 1С": tt_1c,
            "ТТ норм": tt_norm,
            "ТТ дашборд без контрагента": tt_no_kt,
            "ТТ контрагент без кода": tt_kt_no_ch,
            "LSV-Себест": lsv - seb,
            "both": n_both,
            "sales_only": n_sales_only,
            "onec_only": n_onec_only,
        })

    df = pd.DataFrame(rows)
    df = df.sort_values("LSV", ascending=False).reset_index(drop=True)

    # ----------------------------------------------------------
    # 8. Печать
    # ----------------------------------------------------------
    sep("8. ВСЕ СЕТИ — P1..P9 2026 (мегабаза v2)")

    hdr = ("  {:<{wn}}  {:>18s}  {:>9s}  {:>18s}  {:>7s}  {:>8s}  {:>8s}  {:>8s}  {:>15s}  {:>9s}  {:>11s}  {:>10s}".format(
        "Сеть", "LSV", "ТТ Дашб.", "Себестоимость", "ТТ 1С",
        "ТТ норм", "ТТ д.-КТ", "ТТ КТ-к.", "LSV-Себест",
        "both", "sales_only", "onec_only",
        wn=W_NET))
    log("")
    log(hdr)
    log("  " + "-" * W_NET + "  " + "-" * 18 + "  " + "-" * 9 + "  " + "-" * 18 + "  "
        + "-" * 7 + "  " + "-" * 8 + "  " + "-" * 8 + "  " + "-" * 8 + "  " + "-" * 15
        + "  " + "-" * 9 + "  " + "-" * 11 + "  " + "-" * 10)

    for _, r in df.iterrows():
        log("  {:<{wn}}  {:>18s}  {:>9s}  {:>18s}  {:>7s}  {:>8s}  {:>8s}  {:>8s}  {:>15s}  {:>9s}  {:>11s}  {:>10s}".format(
            str(r["Сеть"])[:W_NET],
            fmt_money(r["LSV"]),
            fmt_int(r["ТТ Дашборда"]),
            fmt_money(r["Себестоимость"]),
            fmt_int(r["ТТ 1С"]),
            fmt_int(r["ТТ норм"]),
            fmt_int(r["ТТ дашборд без контрагента"]),
            fmt_int(r["ТТ контрагент без кода"]),
            fmt_money(r["LSV-Себест"]),
            fmt_int(r["both"]),
            fmt_int(r["sales_only"]),
            fmt_int(r["onec_only"]),
            wn=W_NET))

    log("  " + "-" * W_NET + "  " + "-" * 18 + "  " + "-" * 9 + "  " + "-" * 18 + "  "
        + "-" * 7 + "  " + "-" * 8 + "  " + "-" * 8 + "  " + "-" * 8 + "  " + "-" * 15
        + "  " + "-" * 9 + "  " + "-" * 11 + "  " + "-" * 10)
    log("  {:<{wn}}  {:>18s}  {:>9s}  {:>18s}  {:>7s}  {:>8s}  {:>8s}  {:>8s}  {:>15s}  {:>9s}  {:>11s}  {:>10s}".format(
        "ИТОГО (все)",
        fmt_money(df["LSV"].sum()),
        fmt_int(df["ТТ Дашборда"].sum()),
        fmt_money(df["Себестоимость"].sum()),
        fmt_int(df["ТТ 1С"].sum()),
        fmt_int(df["ТТ норм"].sum()),
        fmt_int(df["ТТ дашборд без контрагента"].sum()),
        fmt_int(df["ТТ контрагент без кода"].sum()),
        fmt_money(df["LSV"].sum() - df["Себестоимость"].sum()),
        fmt_int(df["both"].sum()),
        fmt_int(df["sales_only"].sum()),
        fmt_int(df["onec_only"].sum()),
        wn=W_NET))

    # ----------------------------------------------------------
    # 9. Контрольные сверки
    # ----------------------------------------------------------
    sep("9. КОНТРОЛЬНЫЕ СВЕРКИ")

    log("Строк всего в выборке: " + "{:,}".format(len(mb)))
    log("  both:       " + "{:,}".format(int((mb["Статус_сопоставления"] == "both").sum())))
    log("  sales_only: " + "{:,}".format(int((mb["Статус_сопоставления"] == "sales_only").sum())))
    log("  onec_only:  " + "{:,}".format(int((mb["Статус_сопоставления"] == "onec_only").sum())))
    log("")
    log("Суммы по выборке:")
    log("  LSV:                 " + fmt_money(mb["_lsv_f"].sum()))
    log("  Себестоимость:       " + fmt_money(mb["_seb_f"].sum()))
    log("  LSV - Себест:        " + fmt_money(mb["_lsv_f"].sum() - mb["_seb_f"].sum()))
    log("")
    log("Эти суммы должны совпасть с прошлым логом сводная_все_сети_суммы_p1_p9_v1.log.")
    log("Если разошлись — искать причину (скорее всего onec_filter в NET_MAP).")

    # ----------------------------------------------------------
    # 10. ИТОГ
    # ----------------------------------------------------------
    sep("10. ИТОГ")
    log("Сетей: " + str(len(df)))
    log("Лог:   " + LOG_FILE)


# ============================================================
# ТОЧКА ВХОДА
# ============================================================
if __name__ == "__main__":
    try:
        main()
    except Exception:
        log("!! ФАТАЛЬНАЯ ОШИБКА:\n" + traceback.format_exc())
    finally:
        elapsed = time.time() - RUN_START
        log("")
        log("#" * 130)
        log("# ВЫПОЛНЕНО за {:.2f} сек".format(elapsed))
        log("#" * 130)
        _log_fh.close()