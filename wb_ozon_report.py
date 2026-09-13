#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Конвертер отчётов Ozon / Wildberries → финотчёт.
"""

import json
import re
import sys
import time
import warnings
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

warnings.filterwarnings("ignore", message="Workbook contains no default style")


if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).parent
else:
    BASE_DIR = Path(__file__).parent
CONFIG_FILE = str(BASE_DIR / "config.json")

FMT_INT   = "0"
FMT_MONEY = "#,##0.00"
FMT_PCT   = '0.00" %"'


# ================================================================
#                       ВВОД ФАЙЛОВ
# ================================================================

def ask_input_files() -> list:
    paths = []
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk(); root.withdraw()
        selected = filedialog.askopenfilenames(
            title="Выберите один или несколько (зажать Ctrl) отчётов Ozon/WB",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
        )
        root.destroy()
        if selected:
            paths = list(selected)
    except Exception as e:
        print(f"(Окно выбора недоступно: {e})")

    if not paths:
        print("Введите пути к файлам отчётов (по одному в строке; пустая строка — конец):")
        while True:
            line = input("> ").strip().strip('"').strip("'")
            if not line:
                break
            paths.append(line)

    result = []
    for p in paths:
        pp = Path(p)
        if not pp.exists():
            print(f"  Пропущен (не найден): {pp}")
            continue
        result.append(str(pp))

    if not result:
        print("Ни одного файла не выбрано.")
        sys.exit(1)
    return result


# ================================================================
#                       КОНФИГ
# ================================================================

def interactive_setup(articles: pd.DataFrame) -> dict:
    print()
    print("=== Первичная настройка ===")
    print("config.json не найден — создаём. Пропустить любой пункт — просто Enter.")
    print()

    raw = input("Ставка налога, % [по умолчанию 6]: ").strip()
    try:
        tax_rate = float(raw) if raw else 6.0
    except ValueError:
        print("  Не число, ставлю 6.")
        tax_rate = 6.0

    arts = sorted(set(
        str(a).strip() for a in articles["Артикул"].tolist()
        if str(a).strip() and str(a) != "Без привязки к SKU"
    ))

    unit_cost = {}
    if arts:
        print()
        print("Себестоимость по артикулам (Enter или пробел — пропустить):")
        for art in arts:
            v = input(f"  {art}: ").strip()
            if not v:
                continue
            try:
                num = float(v)
                if num > 0:
                    unit_cost[art] = num
                else:
                    print("    <= 0, пропускаем")
            except ValueError:
                print("    не число, пропускаем")

    cfg = {"tax_rate": tax_rate, "unit_cost": unit_cost}
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

    print()
    print(f"Сохранено в {CONFIG_FILE}")
    return cfg


def load_config() -> dict:
    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    raw = cfg.get("unit_cost", {}) or {}
    clean = {}
    for k, v in raw.items():
        try:
            num = float(v)
        except (TypeError, ValueError):
            continue
        if num > 0:
            clean[str(k).strip()] = num
    cfg["unit_cost"] = clean
    cfg.setdefault("tax_rate", 6.0)
    return cfg


# ================================================================
#                       БЕЗОПАСНОЕ СОХРАНЕНИЕ
# ================================================================

def safe_save(wb, path: Path, retries: int = 3, delay: float = 2.0) -> Path:
    path = Path(path); original = path
    for attempt in range(1, retries + 1):
        try:
            wb.save(path); return path
        except PermissionError:
            print(f"  Файл занят: {path.name}")
            if attempt < retries:
                print(f"  Ждём {delay} сек и пробуем снова...")
                time.sleep(delay)
            else:
                base = original.with_suffix(""); ext = original.suffix or ".xlsx"
                for n in range(1, 100):
                    candidate = Path(f"{base}_{n}{ext}")
                    if not candidate.exists():
                        try:
                            wb.save(candidate)
                            print(f"  Сохранено под другим именем: {candidate.name}")
                            return candidate
                        except PermissionError:
                            continue
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                candidate = Path(f"{base}_{ts}{ext}")
                wb.save(candidate)
                print(f"  Сохранено с таймштампом: {candidate.name}")
                return candidate
    return path


def is_open_in_excel(path: Path) -> bool:
    return path.with_name("~$" + path.name).exists()


# ================================================================
#               ОПРЕДЕЛЕНИЕ ТИПА ОТЧЁТА
# ================================================================

def detect_report_type(path: str):
    try:
        xls = pd.ExcelFile(path)
    except Exception:
        return None

    if "Начисления" in xls.sheet_names:
        return "ozon"

    for sh in xls.sheet_names:
        try:
            df = pd.read_excel(path, sheet_name=sh, header=0, nrows=1)
            cols = [str(c).strip() for c in df.columns]
            if "Номер поставки" in cols and "Обоснование для оплаты" in cols:
                return "wb"
        except Exception:
            continue
    return None


# ================================================================
#                       OZON: чтение
# ================================================================

def read_accruals(path: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name="Начисления", header=1)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def read_ozon_all(paths) -> pd.DataFrame:
    frames = []
    for i, p in enumerate(paths):
        try:
            df = read_accruals(p)
            df["_source"]     = Path(p).name
            df["_file_order"] = i
            frames.append(df)
            print(f"  {Path(p).name} [ozon]: {len(df)} строк")
        except Exception as e:
            print(f"  {Path(p).name}: ошибка — {e}")

    if not frames:
        print("Не удалось прочитать ни один файл.")
        sys.exit(1)

    merged = pd.concat(frames, ignore_index=True)

    if len(frames) > 1:
        dedup_cols = [c for c in merged.columns if not c.startswith("_")]
        merged["_row_key"] = merged[dedup_cols].fillna("").astype(str).agg("|".join, axis=1)
        nunique_files = merged.groupby("_row_key")["_file_order"].transform("nunique")
        min_order     = merged.groupby("_row_key")["_file_order"].transform("min")
        single_file   = nunique_files == 1
        from_min      = (nunique_files > 1) & (merged["_file_order"] == min_order)
        before = len(merged)
        merged = merged[single_file | from_min].copy()
        removed = before - len(merged)
        if removed:
            print(f"  Удалено дублей из пересечения файлов: {removed}")
        merged = merged.drop(columns=["_row_key"])

    if "Дата начисления" in merged.columns:
        merged["Дата начисления"] = pd.to_datetime(merged["Дата начисления"], errors="coerce")
        merged = merged.sort_values("Дата начисления", na_position="last").reset_index(drop=True)

    merged = merged.drop(columns=["_source", "_file_order"])
    return merged


def period_from_ozon(df: pd.DataFrame) -> str:
    if "Дата начисления" not in df.columns:
        return "период_не_определён"
    dates = pd.to_datetime(df["Дата начисления"], errors="coerce").dropna()
    if dates.empty:
        return "период_не_определён"
    return f"{dates.min():%d.%m.%Y}-{dates.max():%d.%m.%Y}"


# ================================================================
#                       OZON: разметка
# ================================================================

def categorize(row) -> str:
    group = str(row.get("Группа услуг") or "").strip()
    typ   = str(row.get("Тип начисления") or "").strip()

    if group == "Продажи" and typ == "Выручка":          return "Выручка"
    if group == "Возвраты" and typ == "Возврат выручки": return "Выручка"
    if typ == "Программы партнёров":                     return "Программы партнёров"
    if typ == "Баллы за скидки":                         return "Баллы за скидки"
    if group == "Вознаграждение Ozon":                   return "Вознаграждение Ozon"
    if group == "Услуги доставки":                       return "Услуги доставки"
    if group == "Услуги партнёров":                      return "Услуги партнёров"
    if group == "Услуги FBO":                            return "Услуги FBO"
    if group == "Продвижение и реклама":
        if typ == "Оплата за клик":                 return "Реклама: клик"
        if typ == "Продвижение с оплатой за заказ": return "Реклама: заказ"
        if typ == "Ускоренный сбор отзывов":        return "Реклама: отзывы"
        return "Реклама: прочее"
    if group == "Другие услуги и штрафы":                return "Другие услуги и штрафы"
    if group == "Компенсации и декомпенсации":           return "Компенсации и декомпенсации"
    return "Прочее"


def normalize_ozon(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for c in ("Группа услуг", "Тип начисления", "Артикул"):
        if c in df.columns:
            df[c] = df[c].fillna("").astype(str).str.strip()

    if "SKU" in df.columns:
        def _sku(x):
            if pd.isna(x):
                return ""
            s = str(x).strip()
            return s[:-2] if s.endswith(".0") else s
        df["SKU"] = df["SKU"].apply(_sku)

    df["Количество"]        = pd.to_numeric(df.get("Количество"), errors="coerce").fillna(0)
    df["Сумма итого, руб."] = pd.to_numeric(df.get("Сумма итого, руб."), errors="coerce").fillna(0)
    df["Статья"]            = df.apply(categorize, axis=1)
    return df


def build_ozon_articles(df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for (sku, art), g in df.groupby(["SKU", "Артикул"], dropna=False):
        def total(cat):
            return float(g.loc[g["Статья"] == cat, "Сумма итого, руб."].sum())

        prod_qty = float(g.loc[
            (g["Группа услуг"] == "Продажи") & (g["Тип начисления"] == "Выручка"),
            "Количество"].sum())
        ship_qty = float(g.loc[g["Тип начисления"] == "Логистика", "Количество"].sum())
        ret_qty  = float(g.loc[
            (g["Группа услуг"] == "Возвраты") & (g["Тип начисления"] == "Возврат выручки"),
            "Количество"].sum())

        revenue = total("Выручка")
        partner = total("Программы партнёров")
        points  = total("Баллы за скидки")
        total_sales = revenue + partner + points

        reward   = total("Вознаграждение Ozon")
        fbo      = total("Услуги FBO")
        delivery = total("Услуги доставки")
        partners = total("Услуги партнёров")
        other    = total("Другие услуги и штрафы")
        comp     = total("Компенсации и декомпенсации")

        ads_click   = total("Реклама: клик")
        ads_order   = total("Реклама: заказ")
        ads_reviews = total("Реклама: отзывы")
        ads_other   = total("Реклама: прочее")

        accruals = (reward + ads_click + ads_order + ads_reviews + ads_other
                    + fbo + delivery + partners + other + comp)
        payout   = total_sales + accruals

        rows.append({
            "SKU": sku or "—",
            "Артикул": art or "Без привязки к SKU",
            "Продажи, шт": prod_qty,
            "Доставки, шт": ship_qty,
            "Возвраты, шт": ret_qty,
            "Выручка": revenue,
            "Программы партнёров": partner,
            "Баллы за скидки": points,
            "Итого продажи": total_sales,
            "Вознаграждение Ozon": reward,
            "Реклама: оплата за клик":  ads_click,
            "Реклама: оплата за заказ": ads_order,
            "Реклама: отзывы":          ads_reviews + ads_other,
            "Услуги FBO": fbo,
            "Услуги доставки": delivery,
            "Услуги партнёров": partners,
            "Другие услуги и штрафы": other,
            "Компенсации и декомпенсации": comp,
            "Итого начисления": accruals,
            "ИТОГО к выплате": payout,
        })

    res = pd.DataFrame(rows)
    if res.empty:
        return res
    res["SKU"]     = res["SKU"].fillna("—").astype(str)
    res["Артикул"] = res["Артикул"].fillna("Без привязки к SKU").astype(str)
    res["_na"] = (res["SKU"] == "—").astype(int)
    res = res.sort_values(["_na", "Выручка"], ascending=[True, False]).drop(columns="_na")
    return res.reset_index(drop=True)


# ================================================================
#                       WB: чтение и агрегация
# ================================================================

def read_wb_raw(path: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=0, header=0)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def read_wb_all(paths) -> pd.DataFrame:
    frames = []
    for i, p in enumerate(paths):
        try:
            df = read_wb_raw(p)
            df["_source"]     = Path(p).name
            df["_file_order"] = i
            frames.append(df)
            print(f"  {Path(p).name} [wb]: {len(df)} строк")
        except Exception as e:
            print(f"  {Path(p).name}: ошибка — {e}")

    if not frames:
        print("Не удалось прочитать ни один файл.")
        sys.exit(1)

    merged = pd.concat(frames, ignore_index=True)

    if len(frames) > 1:
        dedup_cols = [c for c in merged.columns if not c.startswith("_")]
        merged["_row_key"] = merged[dedup_cols].fillna("").astype(str).agg("|".join, axis=1)
        nunique_files = merged.groupby("_row_key")["_file_order"].transform("nunique")
        min_order     = merged.groupby("_row_key")["_file_order"].transform("min")
        single_file   = nunique_files == 1
        from_min      = (nunique_files > 1) & (merged["_file_order"] == min_order)
        before = len(merged)
        merged = merged[single_file | from_min].copy()
        removed = before - len(merged)
        if removed:
            print(f"  Удалено дублей из пересечения файлов: {removed}")
        merged = merged.drop(columns=["_row_key"])

    if "Дата продажи" in merged.columns:
        merged["Дата продажи"] = pd.to_datetime(merged["Дата продажи"], errors="coerce")
        merged = merged.sort_values("Дата продажи", na_position="last").reset_index(drop=True)

    merged = merged.drop(columns=["_source", "_file_order"])
    return merged


def period_from_wb(df: pd.DataFrame) -> str:
    for col in ("Дата продажи", "Дата заказа покупателем"):
        if col in df.columns:
            dates = pd.to_datetime(df[col], errors="coerce").dropna()
            if not dates.empty:
                return f"{dates.min():%d.%m.%Y}-{dates.max():%d.%m.%Y}"
    return "период_не_определён"


def _num(v) -> float:
    try:
        if pd.isna(v):
            return 0.0
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _s(v) -> str:
    if pd.isna(v):
        return ""
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s


def build_wb_articles(df: pd.DataFrame) -> pd.DataFrame:
    """Агрегирует WB-отчёт по (Код номенклатуры, Артикул поставщика)."""
    rows = []

    obosn_all = df.get("Обоснование для оплаты", pd.Series([""] * len(df))).fillna("").astype(str)
    tip_all   = df.get("Тип документа", pd.Series([""] * len(df))).fillna("").astype(str)

    is_storage = (obosn_all == "Хранение") | (tip_all == "Хранение")
    is_ads     = (obosn_all == "Удержание") | (tip_all == "Удержание")

    storage_total = 0.0
    if "Хранение" in df.columns:
        storage_total = float(pd.to_numeric(
            df.loc[is_storage, "Хранение"], errors="coerce").fillna(0).sum())

    ads_total = 0.0
    if "Удержания" in df.columns:
        ads_total = float(pd.to_numeric(
            df.loc[is_ads, "Удержания"], errors="coerce").fillna(0).sum())

    for (code, art, predmet), g in df.groupby(
            ["Код номенклатуры", "Артикул поставщика", "Предмет"],
            dropna=False):

        obosn = g.get("Обоснование для оплаты", pd.Series([""] * len(g))).fillna("").astype(str)
        tip   = g.get("Тип документа", pd.Series([""] * len(g))).fillna("").astype(str)
        is_sale   = (obosn == "Продажа") | (tip == "Продажа")
        is_return = (obosn == "Возврат") | (tip == "Возврат")

        qty_col = g.get("Кол-во", pd.Series([0] * len(g))).apply(_num)
        sales_total = float(qty_col[is_sale].sum()) - float(qty_col[is_return].sum())
        sales_gross = float(qty_col[is_sale].sum())

        sklad = g.get("Склад", pd.Series([""] * len(g))).fillna("").astype(str)
        is_fbs = sklad.str.contains("Склад поставщика", case=False, na=False)

        sales_fbs = (float(qty_col[is_sale & is_fbs].sum())
                     - float(qty_col[is_return & is_fbs].sum()))
        sales_fbo = sales_total - sales_fbs

        ships   = float(g.get("Количество доставок", pd.Series([0] * len(g))).apply(_num).sum())
        returns = float(g.get("Количество возврата", pd.Series([0] * len(g))).apply(_num).sum())

        def _sum_col(col_name):
            s = g.get(col_name, pd.Series([0] * len(g))).apply(_num)
            return float(s.sum())

        def _net_col(col_name):
            s = g.get(col_name, pd.Series([0] * len(g))).apply(_num)
            return float(s[is_sale].sum()) - float(s[is_return].sum())

        def _sale_col(col_name):
            s = g.get(col_name, pd.Series([0] * len(g))).apply(_num)
            return float(s[is_sale].sum())

        pr_realized  = _net_col("Вайлдберриз реализовал Товар (Пр)")
        to_seller    = _net_col("К перечислению Продавцу за реализованный Товар")
        delivery     = _sum_col("Услуги по доставке товара покупателю")
        penalties    = _sum_col("Общая сумма штрафов")
        acceptance   = _sum_col("Операции на приемке")

        storage      = 0.0
        ads          = 0.0
        loyal_comp   = 0.0
        loyal_points = 0.0

        payout = (to_seller
                  - delivery
                  - penalties
                  - acceptance
                  - storage
                  - ads
                  - loyal_comp
                  - loyal_points)

        sale_rows = g[is_sale]

        def avg(col):
            if col not in sale_rows.columns or sale_rows.empty:
                return 0.0
            return float(pd.to_numeric(sale_rows[col], errors="coerce").fillna(0).mean())

        commission_pct_raw = avg("Размер кВВ, %")
        commission_pct = commission_pct_raw * 100 if 0 < commission_pct_raw < 2 else commission_pct_raw

        retail = pd.to_numeric(g.get("Цена розничная", pd.Series([0] * len(g))),
                               errors="coerce").fillna(0)
        qty_for_spp = pd.to_numeric(g.get("Кол-во", pd.Series([0] * len(g))),
                                    errors="coerce").fillna(0)
        pr_for_spp = pd.to_numeric(
            g.get("Вайлдберриз реализовал Товар (Пр)", pd.Series([0] * len(g))),
            errors="coerce").fillna(0)
        pr_sale     = float(pr_for_spp[is_sale].sum())
        retail_sale = float((retail * qty_for_spp)[is_sale].sum())
        spp = 1 - (pr_sale / retail_sale) if retail_sale else 0.0

        vv_sum = 0.0
        if "Вознаграждение Вайлдберриз (ВВ), без НДС" in g.columns:
            vv_sum += _net_col("Вознаграждение Вайлдберриз (ВВ), без НДС")
        if "НДС с Вознаграждения Вайлдберриз" in g.columns:
            vv_sum += _net_col("НДС с Вознаграждения Вайлдберриз")
        vv_per_unit = vv_sum / sales_total if sales_total else 0.0

        acq_name = "Компенсация платёжных услуг/Комиссия за интеграцию платёжных сервисов"
        acq_sum = _sale_col(acq_name) if acq_name in g.columns else 0.0

        deliv_to   = 0.0
        deliv_from = 0.0
        deliv_cnt_to   = 0
        deliv_cnt_from = 0
        for _, row in g.iterrows():
            raz = str(row.get("Обоснование для оплаты") or "")
            tp  = str(row.get("Тип документа") or "")
            if "Доставка" not in raz and "Доставка" not in tp:
                continue
            ak = _num(row.get("Услуги по доставке товара покупателю"))
            ai = _num(row.get("Количество доставок"))
            aj = _num(row.get("Количество возврата"))
            if ai > 0:
                deliv_to += ak
                deliv_cnt_to += int(ai)
            elif aj > 0:
                deliv_from += ak
                deliv_cnt_from += int(aj)

        avg_deliv_to   = deliv_to   / deliv_cnt_to   if deliv_cnt_to   else 0.0
        avg_deliv_from = deliv_from / deliv_cnt_from if deliv_cnt_from else 0.0

        volume = 0.0
        if "Объём, л." in sale_rows.columns and not sale_rows.empty:
            volume = float(pd.to_numeric(sale_rows["Объём, л."],
                                         errors="coerce").fillna(0).mean())

        rows.append({
            "Предмет": predmet,
            "SKU": _s(code),
            "Артикул": _s(art),
            "Продажи, шт": sales_total,
            "Продажи валовые, шт": sales_gross,
            "Продажи FBO, шт": sales_fbo,
            "Продажи FBS, шт": sales_fbs,
            "Доставки, шт": ships,
            "Возвраты, шт": returns,
            "Пр (выручка)": pr_realized,
            "К перечислению": to_seller,
            "Услуги по доставке": delivery,
            "Штрафы": penalties,
            "Операции на приёмке": acceptance,
            "Хранение": storage,
            "Реклама": ads,
            "Компенсация лояльности": loyal_comp,
            "Баллы лояльности": loyal_points,
            "Итого к оплате": payout,
            "Объём, л.": volume,
            "Комиссия, %": commission_pct,
            "СПП, %": spp,
            "ВВ": vv_per_unit,
            "Доставка к клиенту": avg_deliv_to,
            "Доставка от клиента": avg_deliv_from,
            "Эквайринг": acq_sum,
        })

    res = pd.DataFrame(rows)
    if res.empty:
        return res

    if (storage_total or ads_total):
        valid = ~res["SKU"].astype(str).str.strip().isin(["", "0"])
        ships_valid = pd.to_numeric(res.loc[valid, "Доставки, шт"],
                                    errors="coerce").fillna(0)
        ships_sum = ships_valid.sum()
        if ships_sum:
            res.loc[valid, "Хранение"] = ships_valid / ships_sum * storage_total
            res.loc[valid, "Реклама"]  = ships_valid / ships_sum * ads_total

    res["SKU"]     = res["SKU"].fillna("").astype(str)
    res["Артикул"] = res["Артикул"].fillna("").astype(str)
    res = res.sort_values("Продажи, шт", ascending=False).reset_index(drop=True)
    return res


# ================================================================
#                       СТИЛИ / ХЕЛПЕРЫ
# ================================================================

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
BOLD        = Font(bold=True)


def style_header(ws, row, ncols, row_height=48):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = row_height


def _format_width(fmt: str) -> int:
    if not fmt:
        return 0
    if fmt == FMT_INT:
        return 8
    if fmt == FMT_PCT:
        return 13
    if fmt == FMT_MONEY:
        return 14
    return 0


def autosize(ws, min_width=6, max_width=22):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        width = min_width
        for cell in col:
            v = cell.value
            if v is None:
                continue
            s = str(v)
            if s.startswith("="):
                w = _format_width(cell.number_format or "")
                if w:
                    width = max(width, w)
                continue
            for line in s.split("\n"):
                width = max(width, len(line))
            if isinstance(v, (int, float)):
                w = _format_width(cell.number_format or "")
                if w:
                    width = max(width, w)
        ws.column_dimensions[letter].width = min(width + 1.5, max_width)


def _avg_simple_formula(letter, last_data, suffix, art_col="B"):
    cond = f'(RIGHT(${art_col}$2:${art_col}${last_data},1)="{suffix}")'
    col  = f"{letter}2:{letter}{last_data}"
    ne   = f'({col}<>"")'
    return (f'=IFERROR(SUMPRODUCT({cond}*{ne}*{col})/'
            f'SUMPRODUCT({cond}*{ne}),"")')


def _avg_ratio_formula(num_letter, den_letter, last_data, suffix,
                       art_col="B", scale=1):
    cond = f'(RIGHT(${art_col}$2:${art_col}${last_data},1)="{suffix}")'
    num  = f"{num_letter}2:{num_letter}{last_data}"
    den  = f"{den_letter}2:{den_letter}{last_data}"
    return (f'=IFERROR(SUMPRODUCT({cond}*{num})*{scale}/'
            f'SUMPRODUCT({cond}*{den}),"")')


# ================================================================
#            ЛИСТ «Себестоимость» (общий для Ozon и WB)
# ================================================================

def write_cost_sheet(wb, articles, unit_cost, period, id_header="SKU"):
    ws = wb.create_sheet("Себестоимость")

    ws["A1"] = f"Себестоимость проданных товаров ({period})"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = ("Столбец D — себестоимость за единицу. Заполняется автоматически "
                "по Артикулу из config.json. Если пусто — впишите вручную — "
                "итоги и прибыль пересчитаются сами.")

    headers = [id_header, "Артикул", "Кол-во\nпродано, шт",
               "Себестоимость\nза ед.", "Прочие\nрасходы за ед.",
               "Сумма\nсебестоимости"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, len(headers), row_height=36)

    row = 5
    for _, a in articles.iterrows():
        sku = str(a["SKU"])
        if sku == "—" or sku == "":
            continue
        qty  = int(a["Продажи, шт"])
        art  = str(a["Артикул"])
        cost = unit_cost.get(art)

        ws.cell(row=row, column=1, value=sku)
        ws.cell(row=row, column=2, value=art)
        ws.cell(row=row, column=3, value=qty).number_format = FMT_INT
        if cost is not None:
            ws.cell(row=row, column=4, value=cost).number_format = FMT_MONEY
        ws.cell(row=row, column=5).number_format = FMT_MONEY
        c = ws.cell(row=row, column=6,
                    value=f'=IF(D{row}="","",C{row}*(D{row}+E{row}))')
        c.number_format = FMT_MONEY
        row += 1

    last_data = row - 1
    ws.cell(row=row, column=1, value="ИТОГО").font = BOLD
    t = ws.cell(row=row, column=6, value=f"=SUM(F5:F{last_data})")
    t.font = BOLD
    t.number_format = FMT_MONEY
    autosize(ws)
    return last_data


# ================================================================
#         ЛИСТ «Сводка по артикулам» — структура OZON
# ================================================================

def write_ozon_articles_sheet(wb, articles):
    ws = wb.create_sheet("Сводка по артикулам")

    # Итоговая структура столбцов:
    #  A  SKU
    #  B  Артикул
    #  C  Средняя Цена продавца
    #  D  Средняя цена уплаченная покупателем
    #  E  Средняя цена полученная на р/с
    #  F  Продажи, шт
    #  G  Доставки, шт
    #  H  % выкупа
    #  I  Вся логистика с учётом % выкупа на 1 ед
    #  J  Возвраты, шт
    #  K  Выручка
    #  L  Программы партнёров
    #  M  Баллы за скидки
    #  N  Итого продажи
    #  O  Соинвест Ozon
    #  P  Вознаграждение Ozon
    #  Q  % Вознаграждения Ozon
    #  R  Реклама: оплата за клик
    #  S  Реклама: оплата за заказ
    #  T  Реклама: отзывы
    #  U  Услуги FBO
    #  V  Услуги доставки
    #  W  Услуги партнёров
    #  X  Другие услуги и штрафы
    #  Y  Компенсации и декомпенсации
    #  Z  Итого начисления
    #  AA ИТОГО к выплате
    #  AB Себестоимость и прочие расходы
    #  AC Налоги
    #  AD Чистая прибыль
    #  AE Маржинальность, %

    headers = [
        "SKU", "Артикул",
        "Средняя Цена\nпродавца",
        "Средняя цена\nуплаченная\nпокупателем",
        "Средняя цена\nполученная\nна р/с",
        "Продажи,\nшт",
        "Доставки,\nшт",
        "%\nвыкупа",
        "Вся логистика\nс учётом % выкупа\nна 1 ед, руб",
        "Возвраты,\nшт",
        "Выручка",
        "Программы\nпартнёров",
        "Баллы\nза скидки",
        "Итого\nпродажи",
        "Соинвест\nOzon",
        "Вознаграждение\nOzon",
        "% Вознаграждения\nOzon",
        "Реклама:\nоплата за клик",
        "Реклама:\nоплата за заказ",
        "Реклама:\nотзывы",
        "Услуги\nFBO",
        "Услуги\nдоставки",
        "Услуги\nпартнёров",
        "Другие услуги\nи штрафы",
        "Компенсации\nи декомпенсации",
        "Итого\nначисления",
        "ИТОГО\nк выплате",
        "Себестоимость\nи прочие расходы",
        "Налоги",
        "Чистая\nприбыль",
        "Маржинальность,\n%",
    ]
    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)
    style_header(ws, 1, len(headers), row_height=48)

    INT_COLS   = {6, 7, 10}
    MONEY_COLS = {3, 4, 5, 9, 11, 12, 13, 14, 16, 18, 19, 20, 21, 22, 23, 24, 25,
                  26, 27, 28, 29, 30}

    for idx, a in articles.iterrows():
        r = 2 + idx

        ws.cell(row=r, column=1, value=a["SKU"])
        ws.cell(row=r, column=2, value=a["Артикул"])

        # C — Средняя Цена продавца = Итого продажи / Продажи, шт
        ws.cell(row=r, column=3,
                value=f'=IF(F{r}=0,"",ROUND(N{r}/F{r},2))'
                ).number_format = FMT_MONEY

        # D — Средняя цена уплаченная покупателем = Выручка / Продажи, шт
        ws.cell(row=r, column=4,
                value=f'=IF(F{r}=0,"",ROUND(K{r}/F{r},2))'
                ).number_format = FMT_MONEY

        # E — Средняя цена полученная на р/с = ИТОГО к выплате / Продажи, шт
        ws.cell(row=r, column=5,
                value=f'=IF(F{r}=0,"",ROUND(AA{r}/F{r},2))'
                ).number_format = FMT_MONEY

        ws.cell(row=r, column=6, value=a["Продажи, шт"]).number_format  = FMT_INT
        ws.cell(row=r, column=7, value=a["Доставки, шт"]).number_format = FMT_INT

        ws.cell(row=r, column=8,
                value=f'=IF(G{r}=0,"",ROUND(F{r}*100/G{r},2))'
                ).number_format = FMT_PCT
        ws.cell(row=r, column=9,
                value=f'=IF(F{r}=0,"",ROUND((V{r}+W{r})/F{r},2))'
                ).number_format = FMT_MONEY

        ws.cell(row=r, column=10, value=a["Возвраты, шт"]).number_format        = FMT_INT
        ws.cell(row=r, column=11, value=a["Выручка"]).number_format             = FMT_MONEY
        ws.cell(row=r, column=12, value=a["Программы партнёров"]).number_format = FMT_MONEY
        ws.cell(row=r, column=13, value=a["Баллы за скидки"]).number_format     = FMT_MONEY

        ws.cell(row=r, column=14, value=f"=K{r}+L{r}+M{r}").number_format = FMT_MONEY

        # O — Соинвест Ozon = (Программы партнёров + Баллы за скидки) / Итого продажи × 100
        ws.cell(row=r, column=15,
                value=f'=IF(N{r}=0,"",ROUND((L{r}+M{r})*100/N{r},2))'
                ).number_format = FMT_PCT

        # P — Вознаграждение Ozon (отрицательное)
        ws.cell(row=r, column=16, value=a["Вознаграждение Ozon"]).number_format = FMT_MONEY

        # Q — % Вознаграждения Ozon = -Вознаграждение / Итого продажи × 100
        ws.cell(row=r, column=17,
                value=f'=IF(N{r}=0,"",ROUND(-P{r}*100/N{r},2))'
                ).number_format = FMT_PCT

        ws.cell(row=r, column=18, value=a["Реклама: оплата за клик"]).number_format   = FMT_MONEY
        ws.cell(row=r, column=19, value=a["Реклама: оплата за заказ"]).number_format  = FMT_MONEY
        ws.cell(row=r, column=20, value=a["Реклама: отзывы"]).number_format           = FMT_MONEY
        ws.cell(row=r, column=21, value=a["Услуги FBO"]).number_format                = FMT_MONEY
        ws.cell(row=r, column=22, value=a["Услуги доставки"]).number_format           = FMT_MONEY
        ws.cell(row=r, column=23, value=a["Услуги партнёров"]).number_format          = FMT_MONEY
        ws.cell(row=r, column=24, value=a["Другие услуги и штрафы"]).number_format    = FMT_MONEY
        ws.cell(row=r, column=25, value=a["Компенсации и декомпенсации"]).number_format = FMT_MONEY

        # Z — Итого начисления = P+R+S+T+U+V+W+X+Y
        ws.cell(row=r, column=26,
                value=f"=P{r}+R{r}+S{r}+T{r}+U{r}+V{r}+W{r}+X{r}+Y{r}"
                ).number_format = FMT_MONEY
        # AA — ИТОГО к выплате = Итого продажи + Итого начисления
        ws.cell(row=r, column=27, value=f"=N{r}+Z{r}").number_format = FMT_MONEY

        ws.cell(row=r, column=28,
                value=f'=IFERROR(VLOOKUP($A{r},Себестоимость!$A:$F,6,0),"")'
                ).number_format = FMT_MONEY
        ws.cell(row=r, column=29,
                value=f"=Сводка!$B$2/100*(K{r}+L{r})"
                ).number_format = FMT_MONEY
        ws.cell(row=r, column=30, value=f"=AA{r}-N(AB{r})-AC{r}"
                ).number_format = FMT_MONEY

        ws.cell(row=r, column=31,
                value=f'=IF(OR(K{r}=0,AD{r}=""),"",ROUND(AD{r}*100/K{r},2))'
                ).number_format = FMT_PCT

    last_data = 1 + len(articles)
    current_row = last_data + 1

    arts_series = articles["Артикул"].astype(str)
    avg_specs = []
    if arts_series.str.endswith("2").any():
        avg_specs.append(("2", "Средняя по 2 шт"))
    if arts_series.str.endswith("4").any():
        avg_specs.append(("4", "Средняя по 4 шт"))

    # столбцы, которые считаются по особым формулам
    SKIP_AVG = (3, 4, 5, 8, 9, 15, 17, 31)

    for suffix, label in avg_specs:
        ws.cell(row=current_row, column=2, value=label).font = BOLD

        for c in range(3, 32):
            if c in SKIP_AVG:
                continue
            letter = get_column_letter(c)
            fmt = FMT_INT if c in INT_COLS else FMT_MONEY
            cell = ws.cell(row=current_row, column=c,
                           value=_avg_simple_formula(letter, last_data, suffix, "B"))
            cell.number_format = fmt

        # C — Средняя Цена продавца (взвешенная)
        cell = ws.cell(row=current_row, column=3,
                       value=f'=IFERROR(SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*N2:N{last_data})'
                             f'/SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*F2:F{last_data}),"")')
        cell.number_format = FMT_MONEY

        # D — Средняя цена уплаченная покупателем (взвешенная)
        cell = ws.cell(row=current_row, column=4,
                       value=f'=IFERROR(SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*K2:K{last_data})'
                             f'/SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*F2:F{last_data}),"")')
        cell.number_format = FMT_MONEY

        # E — Средняя цена полученная на р/с (взвешенная)
        cell = ws.cell(row=current_row, column=5,
                       value=f'=IFERROR(SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*AA2:AA{last_data})'
                             f'/SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*F2:F{last_data}),"")')
        cell.number_format = FMT_MONEY

        # H — % выкупа
        cell = ws.cell(row=current_row, column=8,
                       value=_avg_ratio_formula("F", "G", last_data, suffix, "B", 100))
        cell.number_format = FMT_PCT

        # I — вся логистика = (V+W)/F
        cell = ws.cell(row=current_row, column=9,
                       value=f'=IFERROR((SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*V2:V{last_data})'
                             f'+SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*W2:W{last_data}))'
                             f'/SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*F2:F{last_data}),"")')
        cell.number_format = FMT_MONEY

        # O — Соинвест = (L+M)/N*100
        cell = ws.cell(row=current_row, column=15,
                       value=f'=IFERROR((SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*L2:L{last_data})'
                             f'+SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*M2:M{last_data}))'
                             f'*100/SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*N2:N{last_data}),"")')
        cell.number_format = FMT_PCT

        # Q — % Возн = -P/N*100
        cell = ws.cell(row=current_row, column=17,
                       value=f'=IFERROR(-SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*P2:P{last_data})'
                             f'*100/SUMPRODUCT((RIGHT($B$2:$B${last_data},1)="{suffix}")*N2:N{last_data}),"")')
        cell.number_format = FMT_PCT

        # AE — Маржинальность = AD/K*100
        cell = ws.cell(row=current_row, column=31,
                       value=_avg_ratio_formula("AD", "K", last_data, suffix, "B", 100))
        cell.number_format = FMT_PCT

        current_row += 1

    ws.cell(row=current_row, column=2, value="ИТОГО").font = BOLD

    for c in range(3, 32):
        if c in SKIP_AVG:
            continue
        letter = get_column_letter(c)
        cell = ws.cell(row=current_row, column=c,
                       value=f"=SUM({letter}2:{letter}{last_data})")
        cell.font = BOLD
        if c in INT_COLS:
            cell.number_format = FMT_INT
        elif c in MONEY_COLS:
            cell.number_format = FMT_MONEY

    c = ws.cell(row=current_row, column=8,
                value=f'=IF(SUM(G2:G{last_data})=0,"",'
                      f'ROUND(SUM(F2:F{last_data})*100/SUM(G2:G{last_data}),2))')
    c.number_format = FMT_PCT; c.font = BOLD

    c = ws.cell(row=current_row, column=9,
                value=f'=IF(SUM(F2:F{last_data})=0,"",'
                      f'ROUND((SUM(V2:V{last_data})+SUM(W2:W{last_data}))'
                      f'/SUM(F2:F{last_data}),2))')
    c.number_format = FMT_MONEY; c.font = BOLD

    c = ws.cell(row=current_row, column=15,
                value=f'=IF(SUM(N2:N{last_data})=0,"",'
                      f'ROUND((SUM(L2:L{last_data})+SUM(M2:M{last_data}))*100'
                      f'/SUM(N2:N{last_data}),2))')
    c.number_format = FMT_PCT; c.font = BOLD

    c = ws.cell(row=current_row, column=17,
                value=f'=IF(SUM(N2:N{last_data})=0,"",'
                      f'ROUND(-SUM(P2:P{last_data})*100'
                      f'/SUM(N2:N{last_data}),2))')
    c.number_format = FMT_PCT; c.font = BOLD

    c = ws.cell(row=current_row, column=31,
                value=f'=IF(SUM(K2:K{last_data})=0,"",'
                      f'ROUND(SUM(AD2:AD{last_data})*100/SUM(K2:K{last_data}),2))')
    c.number_format = FMT_PCT; c.font = BOLD

    autosize(ws)
    return last_data


def write_ozon_summary_sheet(wb, tax_rate, period, art_last, cost_last):
    ws = wb.create_sheet("Сводка")
    ws["A1"] = f"Сводный отчёт по начислениям Ozon ({period})"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "Ставка налога, %"
    ws["B2"] = tax_rate
    ws["B2"].number_format = "0.00"

    art = "'Сводка по артикулам'"

    ws["A4"] = "Продажи и возвраты"; ws["A4"].font = BOLD
    ws["A5"] = "Выручка";              ws["B5"] = f"=SUM({art}!K2:K{art_last})"
    ws["A6"] = "Программы партнёров";  ws["B6"] = f"=SUM({art}!L2:L{art_last})"
    ws["A7"] = "Баллы за скидки";      ws["B7"] = f"=SUM({art}!M2:M{art_last})"
    ws["A8"] = "Итого продажи и возвраты"; ws["A8"].font = BOLD
    ws["B8"] = "=B5+B6+B7"; ws["B8"].font = BOLD

    ws["D4"] = "Начисления"; ws["D4"].font = BOLD
    ws["D5"] = "Вознаграждение Ozon"; ws["E5"] = f"=SUM({art}!P2:P{art_last})"
    ws["D6"] = "Продвижение и реклама"
    ws["E6"] = (f"=SUM({art}!R2:R{art_last})"
                f"+SUM({art}!S2:S{art_last})"
                f"+SUM({art}!T2:T{art_last})")
    ws["D7"]  = "Услуги FBO";                ws["E7"]  = f"=SUM({art}!U2:U{art_last})"
    ws["D8"]  = "Услуги доставки";           ws["E8"]  = f"=SUM({art}!V2:V{art_last})"
    ws["D9"]  = "Услуги партнёров";          ws["E9"]  = f"=SUM({art}!W2:W{art_last})"
    ws["D10"] = "Другие услуги и штрафы";    ws["E10"] = f"=SUM({art}!X2:X{art_last})"
    ws["D11"] = "Компенсации и декомпенсации"; ws["E11"] = f"=SUM({art}!Y2:Y{art_last})"
    ws["D12"] = "Итого начисления"; ws["D12"].font = BOLD
    ws["E12"] = "=SUM(E5:E11)"; ws["E12"].font = BOLD

    ws["A14"] = "ИТОГО К ВЫПЛАТЕ"; ws["A14"].font = BOLD
    ws["B14"] = "=B8+E12"; ws["B14"].font = BOLD

    ws["A16"] = "Себестоимость"; ws["B16"] = f"=SUM(Себестоимость!F5:F{cost_last})"
    ws["A17"] = "Налоги";        ws["B17"] = "=B2/100*(B5+B6)"
    ws["A18"] = "ЧИСТАЯ ПРИБЫЛЬ"; ws["A18"].font = BOLD
    ws["B18"] = "=B14-B16-B17"; ws["B18"].font = BOLD

    for r in (5, 6, 7, 8, 14, 16, 17, 18):
        ws.cell(row=r, column=2).number_format = FMT_MONEY
    for r in range(5, 13):
        ws.cell(row=r, column=5).number_format = FMT_MONEY
    autosize(ws)


# ================================================================
#       ЛИСТ «Сводка по артикулам» — структура WILDBERRIES
# ================================================================

def write_wb_articles_sheet(wb, articles):
    ws = wb.create_sheet("Сводка по артикулам")

    headers = [
        "Предмет",
        "Код\nноменклатуры",
        "Артикул\nпоставщика",
        "Кол-во\nпродаж всего",
        "Кол-во\nпродаж FBO",
        "Кол-во\nпродаж FBS",
        "Количество\nдоставок",
        "Количество\nвозврата",
        "%\nвыкупа",
        "Вся логистика\nс учётом % выкупа\nна 1 ед, руб",
        "Вайлдберриз\nреализовал\nТовар (Пр)",
        "К перечислению\nПродавцу",
        "Услуги\nпо доставке",
        "Штрафы",
        "Операции\nна приёмке",
        "Сумма\nхранения",
        "Реклама",
        "Компенсация\nскидки\nлояльности",
        "Баллы\nлояльности",
        "Итого\nк оплате",
        "Себестоимость",
        "Налоги",
        "Чистая\nприбыль",
        "Маржинальность,\n%",
    ]
    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)
    style_header(ws, 1, len(headers), row_height=48)

    INT_COLS   = {4, 5, 6, 7, 8}
    MONEY_COLS = {10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23}

    for idx, a in articles.iterrows():
        r = 2 + idx

        ws.cell(row=r, column=1, value=a["Предмет"])
        ws.cell(row=r, column=2, value=a["SKU"])
        ws.cell(row=r, column=3, value=a["Артикул"])
        ws.cell(row=r, column=4, value=a["Продажи, шт"]).number_format       = FMT_INT
        ws.cell(row=r, column=5, value=a["Продажи FBO, шт"]).number_format   = FMT_INT
        ws.cell(row=r, column=6, value=a["Продажи FBS, шт"]).number_format   = FMT_INT
        ws.cell(row=r, column=7, value=a["Доставки, шт"]).number_format      = FMT_INT
        ws.cell(row=r, column=8, value=a["Возвраты, шт"]).number_format      = FMT_INT

        ws.cell(row=r, column=9,
                value=f'=IF(G{r}=0,"",ROUND(D{r}*100/G{r},2))'
                ).number_format = FMT_PCT
        ws.cell(row=r, column=10,
                value=f'=IF(D{r}=0,"",ROUND(M{r}/D{r},2))'
                ).number_format = FMT_MONEY

        ws.cell(row=r, column=11, value=a["Пр (выручка)"]).number_format        = FMT_MONEY
        ws.cell(row=r, column=12, value=a["К перечислению"]).number_format      = FMT_MONEY
        ws.cell(row=r, column=13, value=a["Услуги по доставке"]).number_format  = FMT_MONEY
        ws.cell(row=r, column=14, value=a["Штрафы"]).number_format              = FMT_MONEY
        ws.cell(row=r, column=15, value=a["Операции на приёмке"]).number_format = FMT_MONEY
        ws.cell(row=r, column=16, value=a["Хранение"]).number_format            = FMT_MONEY
        ws.cell(row=r, column=17, value=a["Реклама"]).number_format             = FMT_MONEY
        ws.cell(row=r, column=18, value=a["Компенсация лояльности"]).number_format = FMT_MONEY
        ws.cell(row=r, column=19, value=a["Баллы лояльности"]).number_format    = FMT_MONEY

        ws.cell(row=r, column=20,
                value=f"=L{r}-M{r}-N{r}-O{r}-P{r}-Q{r}-R{r}-S{r}"
                ).number_format = FMT_MONEY

        ws.cell(row=r, column=21,
                value=f'=IFERROR(VLOOKUP($B{r},Себестоимость!$A:$F,6,0),"")'
                ).number_format = FMT_MONEY
        ws.cell(row=r, column=22,
                value=f"=Сводка!$B$2*K{r}"
                ).number_format = FMT_MONEY
        ws.cell(row=r, column=23,
                value=f"=T{r}-U{r}-V{r}"
                ).number_format = FMT_MONEY
        ws.cell(row=r, column=24,
                value=f'=IF(OR(K{r}=0,W{r}=""),"",ROUND(W{r}*100/K{r},2))'
                ).number_format = FMT_PCT

    last_data = 1 + len(articles)
    current_row = last_data + 1

    arts_series = articles["Артикул"].astype(str)
    avg_specs = []
    if arts_series.str.endswith("2").any():
        avg_specs.append(("2", "Средняя по 2 шт"))
    if arts_series.str.endswith("4").any():
        avg_specs.append(("4", "Средняя по 4 шт"))

    for suffix, label in avg_specs:
        ws.cell(row=current_row, column=3, value=label).font = BOLD

        for c in range(4, 25):
            if c in (9, 10, 24):
                continue
            letter = get_column_letter(c)
            fmt = FMT_INT if c in INT_COLS else FMT_MONEY
            cell = ws.cell(row=current_row, column=c,
                           value=_avg_simple_formula(letter, last_data, suffix, "C"))
            cell.number_format = fmt

        cell = ws.cell(row=current_row, column=9,
                       value=_avg_ratio_formula("D", "G", last_data, suffix, "C", 100))
        cell.number_format = FMT_PCT

        cell = ws.cell(row=current_row, column=10,
                       value=_avg_ratio_formula("M", "D", last_data, suffix, "C", 1))
        cell.number_format = FMT_MONEY

        cell = ws.cell(row=current_row, column=24,
                       value=_avg_ratio_formula("W", "K", last_data, suffix, "C", 100))
        cell.number_format = FMT_PCT

        current_row += 1

    ws.cell(row=current_row, column=3, value="ИТОГО").font = BOLD

    for c in range(4, 25):
        if c in (9, 10, 24):
            continue
        letter = get_column_letter(c)
        cell = ws.cell(row=current_row, column=c,
                       value=f"=SUM({letter}2:{letter}{last_data})")
        cell.font = BOLD
        if c in INT_COLS:
            cell.number_format = FMT_INT
        elif c in MONEY_COLS:
            cell.number_format = FMT_MONEY

    c = ws.cell(row=current_row, column=9,
                value=f'=IF(SUM(G2:G{last_data})=0,"",'
                      f'ROUND(SUM(D2:D{last_data})*100/SUM(G2:G{last_data}),2))')
    c.number_format = FMT_PCT; c.font = BOLD

    c = ws.cell(row=current_row, column=10,
                value=f'=IF(SUM(D2:D{last_data})=0,"",'
                      f'ROUND(SUM(M2:M{last_data})/SUM(D2:D{last_data}),2))')
    c.number_format = FMT_MONEY; c.font = BOLD

    c = ws.cell(row=current_row, column=24,
                value=f'=IF(SUM(K2:K{last_data})=0,"",'
                      f'ROUND(SUM(W2:W{last_data})*100/SUM(K2:K{last_data}),2))')
    c.number_format = FMT_PCT; c.font = BOLD

    autosize(ws)
    return last_data


def write_wb_summary_sheet(wb, tax_rate, period, art_last, cost_last):
    ws = wb.create_sheet("Сводка")
    ws["A1"] = f"Сводка по финансовому отчёту Wildberries ({period})"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "Налоговая ставка, %:"
    ws["B2"] = tax_rate / 100
    ws["B2"].number_format = "0.00%"

    art = "'Сводка по артикулам'"

    rows = [
        ("Вайлдберриз реализовал Товар (Пр)",             f"=SUM({art}!K2:K{art_last})"),
        ("К перечислению Продавцу за реализованный Товар", f"=SUM({art}!L2:L{art_last})"),
        ("Услуги по доставке товара покупателю",          f"=SUM({art}!M2:M{art_last})"),
        ("Операции на приёмке (платная приёмка)",         f"=SUM({art}!O2:O{art_last})"),
        ("Хранение",                                      f"=SUM({art}!P2:P{art_last})"),
        ("Реклама",                                       f"=SUM({art}!Q2:Q{art_last})"),
        ("Компенсация скидки по программе лояльности",    f"=SUM({art}!R2:R{art_last})"),
        ("Баллы лояльности, удержанные",                  f"=SUM({art}!S2:S{art_last})"),
        ("Общая сумма штрафов",                           f"=SUM({art}!N2:N{art_last})"),
    ]

    r = 4
    ws.cell(row=r, column=1, value="Показатель").font = BOLD
    ws.cell(row=r, column=2, value="Сумма").font = BOLD
    r += 1

    first_data_row = r
    for label, formula in rows:
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2, value=formula).number_format = FMT_MONEY
        r += 1

    r += 1
    ws.cell(row=r, column=1, value="ИТОГО К ОПЛАТЕ").font = BOLD
    ws.cell(row=r, column=2, value=f"=SUM({art}!T2:T{art_last})").font = BOLD
    ws.cell(row=r, column=2).number_format = FMT_MONEY
    payout_row = r
    r += 2

    ws.cell(row=r, column=1, value="Себестоимость")
    ws.cell(row=r, column=2, value=f"=SUM(Себестоимость!F5:F{cost_last})").number_format = FMT_MONEY
    cost_row = r
    r += 1

    ws.cell(row=r, column=1, value="Налоги")
    ws.cell(row=r, column=2,
            value=f"=$B$2*B{first_data_row}").number_format = FMT_MONEY
    tax_row = r
    r += 1

    ws.cell(row=r, column=1, value="ЧИСТАЯ ПРИБЫЛЬ").font = BOLD
    ws.cell(row=r, column=2,
            value=f"=B{payout_row}-B{cost_row}-B{tax_row}").font = BOLD
    ws.cell(row=r, column=2).number_format = FMT_MONEY

    autosize(ws)


# ================================================================
#                       ЛИСТ «Показатели» (WB)
# ================================================================

def write_wb_metrics_sheet(wb, articles, tax_rate):
    ws = wb.create_sheet("Показатели")

    ws["A1"] = "Раздел экспериментальный. Если у вас есть идеи для новых метрик — напишите в поддержку."
    ws["A1"].font = Font(italic=True, color="808080")

    headers = [
        "Предмет",
        "Код\nноменклатуры",
        "Артикул\nпоставщика",
        "Объём,\nл.",
        "Комиссия,\n%",
        "СПП,\n%",
        "Вознаграждение\nВайлдберриз (ВВ)",
        "Стоимость\nдоставки\n(к клиенту)",
        "Стоимость\nдоставки\n(от клиента)",
        "Эквайринг",
        "Эквайринг,\n%",
        "ДРР\n(относительно продаж)",
        "ДРР, % от цены\nсо скидкой\n(относительно продаж)",
        "Чистая прибыль\n(на единицу товара)",
        "Маржинальность,\n%",
    ]
    for i, h in enumerate(headers, 1):
        ws.cell(row=3, column=i, value=h)
    style_header(ws, 3, len(headers), row_height=48)

    for idx, a in articles.iterrows():
        r = 4 + idx
        ws.cell(row=r, column=1, value=a.get("Предмет", ""))
        ws.cell(row=r, column=2, value=a.get("SKU", ""))
        ws.cell(row=r, column=3, value=a.get("Артикул", ""))

        vol = a.get("Объём, л.", 0) or 0
        if vol:
            ws.cell(row=r, column=4, value=vol).number_format = FMT_MONEY

        comm = a.get("Комиссия, %", 0) or 0
        if comm:
            ws.cell(row=r, column=5, value=comm).number_format = FMT_PCT

        spp = a.get("СПП, %", 0) or 0
        if spp:
            ws.cell(row=r, column=6, value=spp * 100).number_format = FMT_PCT

        vv = a.get("ВВ", 0) or 0
        if vv:
            ws.cell(row=r, column=7, value=vv).number_format = FMT_MONEY

        d_to   = a.get("Доставка к клиенту", 0) or 0
        d_from = a.get("Доставка от клиента", 0) or 0
        if d_to:
            ws.cell(row=r, column=8, value=d_to).number_format = FMT_MONEY
        if d_from:
            ws.cell(row=r, column=9, value=d_from).number_format = FMT_MONEY

        acq = a.get("Эквайринг", 0) or 0
        sales_gross = a.get("Продажи валовые, шт", 0) or 0

        acq_per_unit = acq / sales_gross if sales_gross else 0
        if acq_per_unit:
            ws.cell(row=r, column=10, value=acq_per_unit).number_format = FMT_MONEY

        pro = a.get("Пр (выручка)", 0) or 0
        if acq and pro:
            ws.cell(row=r, column=11,
                    value=(acq / pro) * 100
                    ).number_format = FMT_PCT

        ads = a.get("Реклама", 0) or 0
        sales_total = a.get("Продажи, шт", 0) or 0

        drr_rub = ads / sales_total if sales_total else 0
        ws.cell(row=r, column=12, value=drr_rub).number_format = FMT_MONEY

        drr_pct = (ads / pro) * 100 if pro else 0
        ws.cell(row=r, column=13, value=drr_pct).number_format = FMT_PCT

        art_row = r - 2
        ws.cell(row=r, column=14,
                value=f"=IFERROR('Сводка по артикулам'!W{art_row}"
                      f"/'Сводка по артикулам'!D{art_row},0)"
                ).number_format = FMT_MONEY
        ws.cell(row=r, column=15,
                value=f"=IFERROR('Сводка по артикулам'!X{art_row},0)"
                ).number_format = FMT_PCT

    autosize(ws)


# ================================================================
#                        ПАЙПЛАЙНЫ
# ================================================================

def run_ozon_pipeline(paths):
    print("Читаю и склеиваю...")
    merged = read_ozon_all(paths)
    print(f"  строк после склейки: {len(merged)}")

    period = period_from_ozon(merged)
    print(f"Период: {period}")

    print("Размечаю и агрегирую...")
    df       = normalize_ozon(merged)
    articles = build_ozon_articles(df)

    if not Path(CONFIG_FILE).exists():
        cfg = interactive_setup(articles)
    else:
        cfg = load_config()

    unit_cost = cfg.get("unit_cost", {})
    tax_rate  = float(cfg.get("tax_rate", 6.0))

    print(f"Ставка налога: {tax_rate}%")
    print(f"Себестоимостей в config: {len(unit_cost)}")

    arts_all = [
        str(a) for a in articles["Артикул"].tolist()
        if str(a) != "Без привязки к SKU"
    ]
    arts_wo = [a for a in arts_all if a not in unit_cost]
    if arts_wo:
        print(f"  Артикулов без себестоимости: {len(arts_wo)}")
        for a in arts_wo:
            print(f'    "{a}": 0,')
    else:
        print("  Все артикулы найдены в config.")

    platform_tag = "Ozon"
    out_name = f"report_{platform_tag}_{period}.xlsx"
    out_path = Path(paths[0]).parent / out_name
    print(f"Выход: {out_path}")

    if is_open_in_excel(out_path):
        print(f"Внимание: файл, похоже, открыт в Excel: {out_path.name}")

    print("Пишу Excel...")
    wb = Workbook()
    wb.remove(wb.active)
    wb.calculation = CalcProperties(fullCalcOnLoad=True)

    cost_last = write_cost_sheet(wb, articles, unit_cost, period, id_header="SKU")
    art_last  = write_ozon_articles_sheet(wb, articles)
    write_ozon_summary_sheet(wb, tax_rate, period, art_last, cost_last)

    actual_path = safe_save(wb, out_path)
    print("Готово.")
    print(f"Файл: {actual_path}")


def run_wb_pipeline(paths):
    print("Читаю и склеиваю...")
    merged = read_wb_all(paths)
    print(f"  строк после склейки: {len(merged)}")

    period = period_from_wb(merged)
    print(f"Период: {period}")

    print("Агрегирую WB...")
    articles = build_wb_articles(merged)

    if not Path(CONFIG_FILE).exists():
        cfg = interactive_setup(articles)
    else:
        cfg = load_config()

    unit_cost = cfg.get("unit_cost", {})
    tax_rate  = float(cfg.get("tax_rate", 6.0))

    print(f"Ставка налога: {tax_rate}%")
    print(f"Себестоимостей в config: {len(unit_cost)}")

    arts_all = [
        str(a) for a in articles["Артикул"].tolist()
        if str(a).strip()
    ]
    arts_wo = [a for a in arts_all if a not in unit_cost]
    if arts_wo:
        print(f"  Артикулов без себестоимости: {len(arts_wo)}")
        for a in arts_wo:
            print(f'    "{a}": 0,')
    else:
        print("  Все артикулы найдены в config.")

    out_name = f"report_WB_{period}.xlsx"
    out_path = Path(paths[0]).parent / out_name
    print(f"Выход: {out_path}")

    if is_open_in_excel(out_path):
        print(f"Внимание: файл, похоже, открыт в Excel: {out_path.name}")

    print("Пишу Excel...")
    wb = Workbook()
    wb.remove(wb.active)
    wb.calculation = CalcProperties(fullCalcOnLoad=True)

    cost_last = write_cost_sheet(wb, articles, unit_cost, period,
                                 id_header="Код номенклатуры")
    art_last  = write_wb_articles_sheet(wb, articles)
    write_wb_summary_sheet(wb, tax_rate, period, art_last, cost_last)
    write_wb_metrics_sheet(wb, articles, tax_rate)

    actual_path = safe_save(wb, out_path)
    print("Готово.")
    print(f"Файл: {actual_path}")


# ================================================================
#                               MAIN
# ================================================================

def main():
    print("=== Конвертер отчётов Ozon / Wildberries ===")
    paths = ask_input_files()
    print(f"Выбрано файлов: {len(paths)}")
    for p in paths:
        print(f"  {p}")

    platforms = set()
    for p in paths:
        t = detect_report_type(p)
        if t:
            platforms.add(t)
        else:
            print(f"  Тип не определён: {Path(p).name}")

    if not platforms:
        print("Ни одного файла с распознанным типом. Выход.")
        sys.exit(1)

    if platforms == {"wb"}:
        run_wb_pipeline(paths)
    else:
        run_ozon_pipeline(paths)


if __name__ == "__main__":
    main()