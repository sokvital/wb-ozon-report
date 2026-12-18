#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Конвертер отчётов Ozon / Wildberries → финотчёт.
"""

import json
import os
import re
import sys
import threading
import time
import warnings
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
import requests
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


class MarketplaceAPIError(RuntimeError):
    """Ошибка ответа API маркетплейса без вывода секретов в консоль."""


def _api_post(url: str, headers: dict, payload: dict, timeout: int = 60, retries: int = 5):
    """Выполняет запрос и превращает ответ API в понятную ошибку."""
    response = None
    for attempt in range(1, retries + 1):
        try:
            response = requests.post(url, headers=headers, json=payload, timeout=timeout)
        except requests.RequestException as exc:
            if attempt == retries:
                raise MarketplaceAPIError(f"Не удалось подключиться к API: {exc}") from exc
            time.sleep(attempt)
            continue
        if response.status_code != 429:
            break
        # WB передаёт время ожидания в X-RateLimit-Retry, Ozon и другие API
        # обычно используют Retry-After. Раньше заголовок WB игнорировался,
        # поэтому повтор происходил слишком рано и снова получал 429.
        retry_after = (response.headers.get("X-RateLimit-Retry")
                       or response.headers.get("Retry-After", ""))
        try:
            delay = max(1, min(float(retry_after), 60))
        except ValueError:
            delay = 60 if "wildberries.ru" in url else min(2 * attempt, 10)
        if attempt < retries:
            print(f"  Лимит API, жду {delay:g} сек. (попытка {attempt}/{retries})...")
            time.sleep(delay)
    if response is None:
        raise MarketplaceAPIError("Не удалось получить ответ API.")
    if response.status_code == 204:
        return None
    if not response.ok:
        try:
            details = response.json()
        except ValueError:
            details = response.text
        raise MarketplaceAPIError(f"API вернул {response.status_code}: {str(details)[:500]}")
    try:
        return response.json()
    except ValueError as exc:
        raise MarketplaceAPIError("API вернул ответ не в JSON-формате") from exc


def _money(value) -> float:
    """Число или объект Ozon {amount, currency} -> float."""
    if isinstance(value, dict):
        value = value.get("amount", 0)
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def _ask_secret(prompt: str, env_name: str) -> str:
    value = os.getenv(env_name, "").strip()
    if value:
        print(f"  Использую {env_name} из переменной окружения.")
        return value
    return input(prompt).strip()


def _clean_wb_token(value: str) -> str:
    """Очищает токен WB от распространённых артефактов копирования."""
    token = (value or "").strip().strip("\"'")
    token = token.replace("\ufeff", "").replace("\u200b", "")
    if token.lower().startswith("authorization:"):
        token = token.split(":", 1)[1].strip()
    if token.lower().startswith("bearer "):
        token = token[7:].strip()
    try:
        token.encode("latin-1")
    except UnicodeEncodeError as exc:
        raise MarketplaceAPIError(
            "Токен WB содержит кириллицу или текст вместе с токеном. "
            "Вставьте только значение API-токена из кабинета WB."
        ) from exc
    return token


def ask_period_calendar(parent=None) -> tuple[str, str] | None:
    """Диалог выбора диапазона дат без сторонних библиотек."""
    try:
        import tkinter as tk
        from tkinter import messagebox
    except Exception:
        return None

    today = date.today()
    selected_start = today.replace(day=1)
    selected_end = today
    shown_month = today.replace(day=1)
    result = []

    try:
        owns_root = parent is None
        root = parent or tk.Tk()
        if owns_root:
            root.withdraw()
        dialog = tk.Toplevel(root)
        dialog.title("Период отчёта")
        dialog.resizable(False, False)
        dialog.transient(root)
        dialog.grab_set()
        dialog.lift()
        dialog.focus_force()

        title = tk.StringVar()
        hint = tk.StringVar()
        days_frame = tk.Frame(dialog, padx=12, pady=6)

        def previous_month():
            nonlocal shown_month
            shown_month = (shown_month - timedelta(days=1)).replace(day=1)
            redraw()

        def next_month():
            nonlocal shown_month
            next_first = shown_month.replace(day=28) + timedelta(days=4)
            shown_month = next_first.replace(day=1)
            redraw()

        def choose(day: date):
            nonlocal selected_start, selected_end
            if selected_end is not None:
                selected_start, selected_end = day, None
            elif day < selected_start:
                selected_start, selected_end = day, selected_start
            else:
                selected_end = day
            redraw()

        def redraw():
            for child in days_frame.winfo_children():
                child.destroy()
            title.set(shown_month.strftime("%B %Y").capitalize())
            if selected_end is None:
                hint.set(f"Начало: {selected_start:%d.%m.%Y}. Выберите дату окончания.")
            else:
                hint.set(f"Период: {selected_start:%d.%m.%Y} — {selected_end:%d.%m.%Y}")
            for col, name in enumerate(("Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс")):
                tk.Label(days_frame, text=name, width=4, font=("Segoe UI", 9, "bold")).grid(
                    row=0, column=col, padx=1, pady=(0, 2))
            first_weekday = shown_month.weekday()
            next_first = (shown_month.replace(day=28) + timedelta(days=4)).replace(day=1)
            days_in_month = (next_first - timedelta(days=1)).day
            for number in range(1, days_in_month + 1):
                current = shown_month.replace(day=number)
                index = first_weekday + number - 1
                row, col = divmod(index, 7)
                selected = selected_end is not None and selected_start <= current <= selected_end
                background = "#1F4E79" if selected else "SystemButtonFace"
                foreground = "white" if selected else "black"
                tk.Button(days_frame, text=str(number), width=4, relief="flat",
                          bg=background, fg=foreground, activebackground="#5B9BD5",
                          command=lambda value=current: choose(value)).grid(
                              row=row + 1, column=col, padx=1, pady=1)

        def accept():
            if selected_end is None:
                messagebox.showinfo("Период отчёта", "Выберите дату окончания периода.", parent=dialog)
                return
            result.extend((selected_start.isoformat(), selected_end.isoformat()))
            dialog.destroy()

        nav = tk.Frame(dialog, padx=12, pady=8)
        tk.Button(nav, text="‹", width=4, command=previous_month).pack(side="left")
        tk.Label(nav, textvariable=title, width=18, font=("Segoe UI", 11, "bold")).pack(side="left")
        tk.Button(nav, text="›", width=4, command=next_month).pack(side="left")
        nav.pack()
        tk.Label(dialog, textvariable=hint, padx=12).pack()
        days_frame.pack()
        buttons = tk.Frame(dialog, padx=12, pady=8)
        tk.Button(buttons, text="Отмена", command=dialog.destroy).pack(side="right", padx=(6, 0))
        tk.Button(buttons, text="Выбрать", command=accept).pack(side="right")
        buttons.pack(fill="x")
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        redraw()
        root.wait_window(dialog)
        if owns_root:
            root.destroy()
    except Exception:
        try:
            if owns_root:
                root.destroy()
        except Exception:
            pass
        if parent is not None:
            raise
        return None
    return tuple(result) if result else None


def ask_api_period() -> tuple[str, str]:
    selected = ask_period_calendar()
    if selected:
        return selected
    today = date.today()
    default_from = today.replace(day=1).isoformat()
    default_to = today.isoformat()
    print(f"Период в формате ГГГГ-ММ-ДД [по умолчанию {default_from} — {default_to}]")
    date_from = input("  С: ").strip() or default_from
    date_to = input("  По: ").strip() or default_to
    try:
        start, end = date.fromisoformat(date_from), date.fromisoformat(date_to)
    except ValueError as exc:
        raise MarketplaceAPIError("Дата должна быть в формате ГГГГ-ММ-ДД.") from exc
    if start > end:
        raise MarketplaceAPIError("Дата начала не может быть позже даты окончания.")
    return start.isoformat(), end.isoformat()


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
#                    WB: АКТ СВЕРКИ ИЗ PDF
# ================================================================

_ACT_DATE = r"\d{2}\.\d{2}\.\d{4}"
_ACT_ROW = re.compile(rf"^({_ACT_DATE})\s+(.*)$")
_ACT_PERIOD = re.compile(rf"за период:\s*с\s*({_ACT_DATE})г?\.?\s*по\s*({_ACT_DATE})г?", re.I)
_ACT_AMOUNT = re.compile(r"(-?\s*[\d ]+,\d{2})\s*$")
_ACT_DOCUMENT_ID = re.compile(r"\(([^()]+?)\s+от\s+\d{2}\.\d{2}\.\d{4}\)")


def _act_money(value: str) -> float:
    """Преобразует сумму из акта («- 1 234,50») в число."""
    return float(value.replace(" ", "").replace(",", "."))


def parse_wb_reconciliation_act(pdf_path: str | Path) -> tuple[dict, list[dict]]:
    """Читает левую (WB) часть текстового PDF-акта сверки.

    В акте строки с длинным названием документа переносятся на следующую
    строку. Режим layout у pypdf сохраняет позиции колонок, что позволяет
    отличить дебет от кредита и собрать переносы обратно в один документ.
    """
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        raise MarketplaceAPIError(
            "Для проверки PDF установите зависимость pypdf: pip install -r requirements.txt"
        ) from exc

    try:
        pages = PdfReader(str(pdf_path)).pages
        page_texts = [page.extract_text(extraction_mode="layout") or "" for page in pages]
    except Exception as exc:
        raise MarketplaceAPIError(f"Не удалось прочитать PDF-акт: {exc}") from exc

    text = "\n".join(page_texts)
    period = _ACT_PERIOD.search(text)
    if not period:
        raise MarketplaceAPIError("В PDF не найден период акта сверки WB.")

    rows, pending_document = [], ""
    for raw_line in text.splitlines():
        line = raw_line.rstrip()
        match = _ACT_ROW.match(line.lstrip())
        if match:
            row_date, rest = match.group(1), match.group(2)
            # В переносе сначала печатается начало названия документа, а на
            # следующей строке - дата и его окончание: «... (123 от» / «дата)».
            if pending_document and rest.startswith(row_date + ")"):
                rows.append({"Дата": row_date, "_текст": pending_document + " " + rest, "_строка": line})
                pending_document = ""
            else:
                rows.append({"Дата": row_date, "_текст": rest, "_строка": line})
                pending_document = ""
        elif line.strip() and not line.lstrip().startswith(("Сальдо", "Обороты", "По данным", "Дата")):
            # Это начало перенесённого названия документа. Не включаем в него
            # шапку и подписи акта - они не формируют строки проводок.
            pending_document = line.strip()

    parsed = []
    for row in rows:
        text_row = re.sub(r"\s+", " ", row["_текст"]).strip()
        amount_match = _ACT_AMOUNT.search(text_row)
        if not amount_match:
            continue
        amount_text = amount_match.group(1)
        document = text_row[:amount_match.start()].strip()
        # Колонки в PDF: дебет заканчивается около позиции 84, кредит
        # начинается около позиции 96. Граница 95 устойчива и для переносов.
        amount_pos = row["_строка"].rfind(amount_text)
        debit = _act_money(amount_text) if amount_pos < 95 else 0.0
        credit = _act_money(amount_text) if amount_pos >= 95 else 0.0
        doc_id = _ACT_DOCUMENT_ID.search(document)
        parsed.append({
            "Дата": datetime.strptime(row["Дата"], "%d.%m.%Y").date(),
            "Документ": document,
            "Номер документа": doc_id.group(1).strip() if doc_id else "",
            "Дебет акта, руб.": debit,
            "Кредит акта, руб.": credit,
        })

    if not parsed:
        raise MarketplaceAPIError("В PDF не найдены строки взаиморасчётов WB. Возможно, это скан без текстового слоя.")
    return {
        "date_from": datetime.strptime(period.group(1), "%d.%m.%Y").date().isoformat(),
        "date_to": datetime.strptime(period.group(2), "%d.%m.%Y").date().isoformat(),
    }, parsed


def fetch_wb_sales_report_list(date_from: str, date_to: str, token: str) -> list[dict]:
    """Получает недельные и ежедневные итоговые отчёты WB за период акта."""
    token = _clean_wb_token(token)
    url = "https://finance-api.wildberries.ru/api/finance/v1/sales-reports/list"
    headers = {"Authorization": token, "Content-Type": "application/json"}
    reports = []
    for period in ("weekly", "daily"):
        offset = 0
        while True:
            data = _api_post(url, headers, {
                "dateFrom": date_from, "dateTo": date_to,
                "period": period, "limit": 1000, "offset": offset,
            }) or []
            if not isinstance(data, list):
                raise MarketplaceAPIError("Неожиданный ответ списка финансовых отчётов WB.")
            reports.extend(data)
            if len(data) < 1000:
                break
            offset += len(data)
            # Ограничение метода - один запрос в минуту.
            time.sleep(60)
        # Недельный и ежедневный срезы - два запроса одного метода.
        if period == "weekly":
            time.sleep(60)
    return reports


_WB_DETAIL_AMOUNT_FIELDS = (
    "retailAmount", "forPay", "ppvzSalesCommission", "ppvzReward",
    "acquiringFee", "deliveryService", "vw", "vwNds", "penalty",
    "additionalPayment", "paidStorage", "deduction", "paidAcceptance",
    "cashbackAmount", "cashbackDiscount", "cashbackCommissionChange",
    "rebillLogisticCost", "agencyVat", "installmentCofinancingAmount",
)


def fetch_wb_detail_totals(date_from: str, date_to: str, token: str) -> dict[str, dict[str, float]]:
    """Загружает детализацию одним периодом и суммирует поля по reportId.

    `ppvzSalesCommission` - комиссия WB за реализацию. Именно она попадает
    в проводку «Отчёт комитенту» в предоставленном акте, а `forPaySum` -
    отдельный показатель выплаты и для этой проводки не подходит.
    """
    token = _clean_wb_token(token)
    url = "https://finance-api.wildberries.ru/api/finance/v1/sales-reports/detailed"
    headers = {"Authorization": token, "Content-Type": "application/json"}
    totals: dict[str, dict[str, float]] = {}
    cursor, page_limit = 0, 100000
    while True:
        data = _api_post(url, headers, {
            "dateFrom": date_from, "dateTo": date_to, "period": "weekly",
            "limit": page_limit, "rrdId": cursor,
            "fields": ["reportId", "rrdId", *_WB_DETAIL_AMOUNT_FIELDS],
        })
        if data is None:
            break
        if not isinstance(data, list):
            raise MarketplaceAPIError("Неожиданный ответ детализации финансовых отчётов WB.")
        if not data:
            break
        for item in data:
            report_id = str(item.get("reportId", ""))
            if not report_id:
                continue
            report_totals = totals.setdefault(report_id, {field: 0.0 for field in _WB_DETAIL_AMOUNT_FIELDS})
            for field in _WB_DETAIL_AMOUNT_FIELDS:
                report_totals[field] += _money(item.get(field))
        if len(data) < page_limit:
            break
        next_cursor = data[-1].get("rrdId")
        if not next_cursor or next_cursor == cursor:
            break
        cursor = next_cursor
        # Лимит метода - один запрос в минуту. Пауза нужна только если акт
        # настолько большой, что не поместился в одну страницу API.
        time.sleep(60)
    return totals


def _wb_report_money(report: dict, field: str) -> float:
    return _money(report.get(field))


def _date_part(value) -> str:
    """Приводит дату WB API с возможным временем к ISO-дате."""
    return str(value or "")[:10]


def _report_period_days(report: dict) -> int:
    """Длительность отчёта WB: недельный отчёт приоритетнее дневного."""
    try:
        return (datetime.fromisoformat(_date_part(report.get("dateTo"))).date()
                - datetime.fromisoformat(_date_part(report.get("dateFrom"))).date()).days
    except ValueError:
        return -1


def _choose_exact_wb_match(matches: list[tuple[dict, tuple[float, float, str]]],
                           act_date: date) -> tuple[dict, tuple[float, float, str], str]:
    """Выбирает один отчёт по прозрачному правилу, без случайных совпадений.

    Один и тот же итог иногда приходит в API в нескольких представлениях. Для
    сверки берём отчёт типа 1, затем самый длинный период (обычно неделя), а
    далее ближайший к дате проводки. Последний ключ нужен лишь для стабильного
    порядка при полностью одинаковых ответах API.
    """
    def match_key(match):
        report, _ = match
        try:
            report_date = datetime.fromisoformat(_date_part(report.get("dateTo"))).date()
            date_distance = abs((report_date - act_date).days)
        except ValueError:
            date_distance = 10 ** 6
        report_type = str(report.get("reportType", ""))
        return (0 if report_type == "1" else 1,
                -_report_period_days(report), date_distance,
                str(report.get("reportId", "")))

    report, option = min(matches, key=match_key)
    note = "Выбран недельный отчёт WB" if _report_period_days(report) >= 6 else "Выбран отчёт WB"
    return report, option, note


def match_wb_act_row_to_report(act_row: dict, reports: list[dict],
                               sale_options: list[tuple[float, float, str]] | None = None) -> tuple[dict | None, str, tuple[float, float, str] | None]:
    """Находит недельный отчёт WB по дате его окончания, а не номеру проводки.

    Номера в строках «Отчёт комитенту» и «Отчёт о розничных продажах» - это
    номера бухгалтерских документов РВБ. Они не совпадают с API `reportId`.
    В акте дата таких документов соответствует `dateTo` недельного отчёта.
    """
    act_date = act_row["Дата"].isoformat()
    candidates = [report for report in reports if _date_part(report.get("dateTo")) == act_date]
    if sale_options:
        def exact_matches(pool):
            return [(report, option) for report in pool for option in sale_options
                    if abs(_wb_report_money(report, "retailAmountSum") - option[0]) < 0.01]

        matches = exact_matches(candidates)
        if matches:
            report, option, selection_note = _choose_exact_wb_match(matches, act_row["Дата"])
            return report, f"Совпадает: dateTo и сумма продаж. {selection_note}", option

        # В бухгалтерском акте дата проводки иногда отличается от окончания
        # отчётного периода. Допускаем только уникальное точное совпадение
        # суммы в ближайшие 21 день; «ближайшие по сумме» отчёты не берём.
        window_start = act_row["Дата"] - timedelta(days=21)
        window_end = act_row["Дата"] + timedelta(days=21)
        nearby = [report for report in reports
                  if window_start <= datetime.fromisoformat(_date_part(report.get("dateTo"))).date() <= window_end]
        matches = exact_matches(nearby)
        if matches:
            report, option, selection_note = _choose_exact_wb_match(matches, act_row["Дата"])
            return report, f"Совпадает по сумме; дата проводки отличается. {selection_note}", option
        return None, "Нет точного совпадения отчёта WB по дате и сумме продаж", None
    primary = [report for report in candidates if int(report.get("reportType") or 1) == 1]
    candidates = primary or candidates
    if len(candidates) == 1:
        return candidates[0], "Сопоставлено по dateTo отчёта WB", None
    return None, f"Найдено несколько отчётов WB на дату: {len(candidates)}", None


def _act_operation_adjustments(act_rows: list[dict]) -> dict[str, float]:
    """Возвращает операции, которые корректируют продажи в акте за дату.

    В акте «Операция» идёт отдельной проводкой: только кредитовая операция
    увеличивает сумму продаж в отчёте WB. Дебетовые операции - самостоятельные
    списания, их нельзя вычитать из продаж.
    """
    adjustments: dict[str, float] = {}
    for row in act_rows:
        if row["Документ"].startswith("Операция"):
            key = row["Дата"].isoformat()
            adjustments[key] = adjustments.get(key, 0.0) + row["Кредит акта, руб."]
    return adjustments


def _act_sale_options(row: dict, act_rows: list[dict]) -> list[tuple[float, float, str]]:
    """Варианты суммы продаж с относящимися к ней операциями акта.

    Базовый вариант учитывает кредитовые операции. Если отчёт WB не совпал
    по дате, отдельная дебетовая операция проверяется лишь как точная
    корректировка суммы - это нужно для отложенных бухгалтерских проводок.
    """
    date_key = row["Дата"].isoformat()
    sales = row["Кредит акта, руб."] or row["Дебет акта, руб."]
    credit_adjustment = _act_operation_adjustments(act_rows).get(date_key, 0.0)
    options = [(sales + credit_adjustment, credit_adjustment, "Кредитовые операции")]
    for operation in act_rows:
        if operation["Дата"].isoformat() != date_key or not operation["Документ"].startswith("Операция"):
            continue
        debit = operation["Дебет акта, руб."]
        if debit:
            options.append((sales + credit_adjustment + debit, credit_adjustment + debit,
                            f"Кредитовые операции + дебетовая операция {debit:.2f}"))
    return options


def _act_operations_description(act_rows: list[dict], date_key: str) -> str:
    """Читаемое перечисление проводок акта, видимых в строке сверки."""
    parts = []
    for operation in act_rows:
        if operation["Дата"].isoformat() != date_key or not operation["Документ"].startswith("Операция"):
            continue
        document = operation["Документ"]
        debit = operation["Дебет акта, руб."]
        credit = operation["Кредит акта, руб."]
        if credit:
            parts.append(f"{document}: +{credit:.2f}")
        if debit:
            parts.append(f"{document}: дебет {debit:.2f} (не включён в продажи)")
    return "; ".join(parts) if parts else "Операций на дату нет"


def write_wb_reconciliation_book(output_path: Path, act_info: dict, act_rows: list[dict], reports: list[dict]) -> Path:
    """Создаёт книгу: расхождения, все строки акта и исходные итоги WB API."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Расхождения"
    ws.append(["Проверка акта сверки WB", ""])
    ws.append(["Период акта", f"{act_info['date_from']} — {act_info['date_to']}"])
    ws.append(["Источник API", "WB Финансы: список отчётов реализации"])
    ws.append(["Формулы", "Итого акта = Продажи по акту + Операции акта; Разница = Итого акта − retailAmountSum WB API"])
    headers = ["Дата акта", "Документ продаж", "Номер документа", "reportId WB API", "Период отчёта WB API",
               "Продажи по акту", "Операции акта", "Итого акта (формула)",
               "Продажи WB API (retailAmountSum)", "Разница (формула)", "Комментарий"]
    ws.append(headers)
    style_header(ws, 5, len(headers), row_height=32)

    retail_rows = [row for row in act_rows if row["Документ"].startswith("Отчет о розничных продажах")]
    for row in retail_rows:
        act_sales = row["Кредит акта, руб."] or row["Дебет акта, руб."]
        sale_options = _act_sale_options(row, act_rows)
        report, match_status, selected_option = match_wb_act_row_to_report(row, reports, sale_options)
        expected_sales, operation_amount, operation_note = selected_option or sale_options[0]
        if report:
            report_id = str(report.get("reportId", ""))
            report_period = f"{_date_part(report.get('dateFrom'))} — {_date_part(report.get('dateTo'))}"
            api_amount = _wb_report_money(report, "retailAmountSum")
            difference = expected_sales - api_amount
            if abs(difference) < 0.01:
                comment = f"Совпадает: разница равна нулю. {match_status}. Учтено: {operation_note}."
            else:
                comment = ("Есть расхождение: формула сравнивает итог акта с retailAmountSum WB API. "
                           f"{match_status}. Учтено: {operation_note}.")
        else:
            report_id = report_period = api_amount = difference = None
            comment = f"Разница не рассчитана: {match_status}."

        excel_row = ws.max_row + 1
        ws.append([row["Дата"], row["Документ"], row["Номер документа"], report_id, report_period,
                   act_sales, operation_amount, None, api_amount, None,
                   f"{comment} Проводки акта: {_act_operations_description(act_rows, row['Дата'].isoformat())}"])
        ws.cell(excel_row, 8, f"=SUM(F{excel_row}:G{excel_row})")
        ws.cell(excel_row, 10, f'=IF(I{excel_row}="","",H{excel_row}-I{excel_row})')

    for row in ws.iter_rows(min_row=6, min_col=1, max_col=1):
        row[0].number_format = "DD.MM.YYYY"
    for row in ws.iter_rows(min_row=6, min_col=6, max_col=10):
        for cell in row:
            cell.number_format = FMT_MONEY
    autosize(ws)
    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A5:K{max(5, ws.max_row)}"

    act_ws = wb.create_sheet("Строки акта")
    act_headers = ["Дата", "Документ", "Номер документа", "Дебет, руб.", "Кредит, руб.", "Проверка через API"]
    act_ws.append(act_headers)
    style_header(act_ws, 1, len(act_headers), row_height=32)
    for row in act_rows:
        if row["Документ"].startswith("Отчет комитенту"):
            check = "Нет прямого соответствия в API отчётов WB - не включается в сверку продаж"
        elif row["Документ"].startswith("Отчет о розничных продажах"):
            check = "Сверяется с retailAmountSum с учётом «Операций» того же дня"
        elif row["Документ"].startswith("Операция"):
            check = "Корректирует продажи отчёта WB той же даты"
        else:
            check = "Нет прямого поля в API финансовых отчётов"
        act_ws.append([row["Дата"], row["Документ"], row["Номер документа"],
                       row["Дебет акта, руб."], row["Кредит акта, руб."], check])
    for row in act_ws.iter_rows(min_row=2, min_col=1, max_col=1):
        row[0].number_format = "DD.MM.YYYY"
    for row in act_ws.iter_rows(min_row=2, min_col=4, max_col=5):
        for cell in row:
            cell.number_format = FMT_MONEY
    autosize(act_ws)
    act_ws.freeze_panes = "A2"
    act_ws.auto_filter.ref = f"A1:F{act_ws.max_row}"

    api_ws = wb.create_sheet("WB API - итоги отчётов")
    api_headers = ["reportId", "dateFrom", "dateTo", "createDate", "Валюта", "Продажи", "К выплате", "Банковская выплата", "Логистика", "Хранение", "Приёмка", "Удержания", "Штрафы", "Доплата"]
    api_ws.append(api_headers)
    style_header(api_ws, 1, len(api_headers), row_height=32)
    for report in reports:
        api_ws.append([
            str(report.get("reportId", "")), report.get("dateFrom", ""), report.get("dateTo", ""), report.get("createDate", ""), report.get("currency", ""),
            _wb_report_money(report, "retailAmountSum"), _wb_report_money(report, "forPaySum"), _wb_report_money(report, "bankPaymentSum"),
            _wb_report_money(report, "deliveryServiceSum"), _wb_report_money(report, "paidStorageSum"), _wb_report_money(report, "paidAcceptanceSum"),
            _wb_report_money(report, "deductionSum"), _wb_report_money(report, "penaltySum"), _wb_report_money(report, "additionalPaymentSum"),
        ])
    for row in api_ws.iter_rows(min_row=2, min_col=6, max_col=14):
        for cell in row:
            cell.number_format = FMT_MONEY
    autosize(api_ws)
    api_ws.freeze_panes = "A2"
    api_ws.auto_filter.ref = f"A1:N{max(1, api_ws.max_row)}"

    diagnostic_ws = wb.create_sheet("Диагностика")
    diagnostic_ws.append(["Проверка получения отчётов WB API", "Значение"])
    style_header(diagnostic_ws, 1, 2, row_height=28)
    diagnostic_ws.append(["Период из PDF-акта", f"{act_info['date_from']} — {act_info['date_to']}"])
    diagnostic_ws.append(["Получено отчётов из WB API", len(reports)])
    diagnostic_ws.append(["Как сопоставляются продажи", "Продажи акта + операции этой даты = retailAmountSum WB"])
    diagnostic_ws.append(["Отчёт комитенту", "Не сверяется: в API финансовых отчётов нет прямого поля этой проводки"])
    diagnostic_ws.append([])
    diagnostic_ws.append(["Дата dateTo отчёта WB", "reportId"])
    style_header(diagnostic_ws, 7, 2, row_height=28)
    for report in reports:
        diagnostic_ws.append([_date_part(report.get("dateTo")), str(report.get("reportId", ""))])
    autosize(diagnostic_ws)
    diagnostic_ws.freeze_panes = "A8"

    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    return safe_save(wb, output_path)


def check_wb_reconciliation_act(pdf_path: str | Path, token: str, output_path: str | Path) -> Path:
    if not token:
        raise MarketplaceAPIError("Введите токен WB с категорией «Финансы».")
    act_info, act_rows = parse_wb_reconciliation_act(pdf_path)
    reports = fetch_wb_sales_report_list(act_info["date_from"], act_info["date_to"], token)
    return write_wb_reconciliation_book(Path(output_path), act_info, act_rows, reports)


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
    df = df.copy()
    # В начислениях Ozon часто передаётся SKU без offer_id, а в каталоге —
    # оба значения. Подставляем артикул каталога до группировки, чтобы
    # проданные товары не распадались на две строки (с количеством и без него).
    if {"SKU", "Артикул", "Группа услуг"}.issubset(df.columns):
        catalog = df[df["Группа услуг"] == "Каталог"][["SKU", "Артикул"]].copy()
        catalog["SKU"] = catalog["SKU"].fillna("").astype(str)
        catalog["Артикул"] = catalog["Артикул"].fillna("").astype(str).str.strip()
        article_by_sku = (catalog[catalog["Артикул"] != ""]
                          .drop_duplicates("SKU").set_index("SKU")["Артикул"].to_dict())
        current_articles = df["Артикул"].fillna("").astype(str).str.strip()
        sku_values = df["SKU"].fillna("").astype(str)
        missing_article = current_articles == ""
        df.loc[missing_article, "Артикул"] = sku_values[missing_article].map(article_by_sku).fillna("")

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

        sale_rows = g[(g["Группа услуг"] == "Продажи") & (g["Тип начисления"] == "Выручка")]

        def weighted_price(column):
            if column not in sale_rows.columns or sale_rows.empty:
                return None
            prices = pd.to_numeric(sale_rows[column], errors="coerce")
            qty = pd.to_numeric(sale_rows["Количество"], errors="coerce").fillna(0)
            valid = prices.notna() & (qty > 0)
            if not valid.any():
                return None
            return float((prices[valid] * qty[valid]).sum() / qty[valid].sum())

        seller_price = weighted_price("Цена продавца API")
        site_price = weighted_price("Цена на сайте API")
        coinvest_pct = ((seller_price - site_price) * 100 / seller_price
                        if seller_price not in (None, 0) and site_price is not None else None)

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
            "Цена продавца API": seller_price,
            "Цена на сайте API": site_price,
            "Соинвест Ozon, % API": coinvest_pct,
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

    obosn_all = df.get("Обоснование для оплаты", pd.Series("", index=df.index)).fillna("").astype(str)
    tip_all   = df.get("Тип документа", pd.Series("", index=df.index)).fillna("").astype(str)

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

        def column(name, default=0):
            return g[name] if name in g.columns else pd.Series(default, index=g.index)

        obosn = column("Обоснование для оплаты", "").fillna("").astype(str)
        tip   = column("Тип документа", "").fillna("").astype(str)
        is_sale   = (obosn == "Продажа") | (tip == "Продажа")
        is_return = (obosn == "Возврат") | (tip == "Возврат")

        qty_col = column("Кол-во").apply(_num)
        sales_total = float(qty_col[is_sale].sum()) - float(qty_col[is_return].sum())
        sales_gross = float(qty_col[is_sale].sum())

        sklad = column("Склад", "").fillna("").astype(str)
        is_fbs = sklad.str.contains("Склад поставщика", case=False, na=False)

        sales_fbs = (float(qty_col[is_sale & is_fbs].sum())
                     - float(qty_col[is_return & is_fbs].sum()))
        sales_fbo = sales_total - sales_fbs

        ships   = float(column("Количество доставок").apply(_num).sum())
        returns = float(column("Количество возврата").apply(_num).sum())

        def _sum_col(col_name):
            s = column(col_name).apply(_num)
            return float(s.sum())

        def _net_col(col_name):
            s = column(col_name).apply(_num)
            return float(s[is_sale].sum()) - float(s[is_return].sum())

        def _sale_col(col_name):
            s = column(col_name).apply(_num)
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

        retail = pd.to_numeric(column("Цена розничная"),
                               errors="coerce").fillna(0)
        qty_for_spp = pd.to_numeric(column("Кол-во"),
                                    errors="coerce").fillna(0)
        pr_for_spp = pd.to_numeric(
            column("Вайлдберриз реализовал Товар (Пр)"),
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
#                         API МАРКЕТПЛЕЙСОВ
# ================================================================

def _ozon_group_for_fee(type_name: str) -> str:
    name = type_name.lower()
    if any(word in name for word in ("реклам", "продвиж", "клик", "отзыв")):
        return "Продвижение и реклама"
    if any(word in name for word in ("достав", "логист", "последн", "магистрал")):
        return "Услуги доставки"
    if "хранен" in name:
        return "Услуги FBO"
    if any(word in name for word in ("штраф", "неустойк", "корректир")):
        return "Другие услуги и штрафы"
    return "Другие услуги и штрафы"


def _ozon_rows_from_accrual(accrual: dict, type_names: dict, accrual_date: str) -> list[dict]:
    """Приводит актуальный ответ Ozon accrual/by-day к таблице «Начисления»."""
    rows = []
    posting = accrual.get("posting") or {}
    products = posting.get("products") or []
    for product in products:
        sku = product.get("sku") or product.get("product_id") or ""
        article = product.get("offer_id") or product.get("seller_sku") or ""
        qty = _money(product.get("quantity")) or 1
        commission = product.get("commission") or {}
        for group, typ, amount in (
            ("Продажи", "Выручка", _money(commission.get("seller_price"))),
            ("Вознаграждение Ozon", "Вознаграждение Ozon", _money(commission.get("sale_commission"))),
            ("Баллы за скидки", "Баллы за скидки", _money(commission.get("bonus"))),
        ):
            if amount:
                rows.append({"Дата начисления": accrual_date, "Группа услуг": group,
                             "Тип начисления": typ, "SKU": sku, "Артикул": article,
                             "Количество": qty if group == "Продажи" else 0,
                             "Сумма итого, руб.": amount,
                             "Цена продавца API": _money(commission.get("seller_price")) if group == "Продажи" else None,
                             "Цена на сайте API": _money(commission.get("sale_price")) if group == "Продажи" else None,
                             "Соинвест Ozon API": _money(commission.get("coinvestment")) if group == "Продажи" else None})
        for service in (product.get("delivery") or {}).get("services", []) or []:
            amount = _money(service.get("accrued"))
            if amount:
                typ = type_names.get(service.get("type_id"), f"Услуга {service.get('type_id', '')}")
                rows.append({"Дата начисления": accrual_date,
                             "Группа услуг": _ozon_group_for_fee(typ), "Тип начисления": typ,
                             "SKU": sku, "Артикул": article, "Количество": 0,
                             "Сумма итого, руб.": amount})
    for group in (accrual.get("item_fees") or {}).get("fees", []) or []:
        for fee in group.get("fees", []) or []:
            amount = _money(fee.get("accrued"))
            if amount:
                typ = type_names.get(fee.get("type_id"), f"Услуга {fee.get('type_id', '')}")
                rows.append({"Дата начисления": accrual_date,
                             "Группа услуг": _ozon_group_for_fee(typ), "Тип начисления": typ,
                             "SKU": "", "Артикул": "", "Количество": 0,
                             "Сумма итого, руб.": amount})
    fee = accrual.get("non_item_fee") or {}
    if fee:
        amount = _money(fee.get("accrued"))
        if amount:
            typ = type_names.get(fee.get("type_id"), f"Услуга {fee.get('type_id', '')}")
            rows.append({"Дата начисления": accrual_date, "Группа услуг": _ozon_group_for_fee(typ),
                         "Тип начисления": typ, "SKU": "", "Артикул": "", "Количество": 0,
                         "Сумма итого, руб.": amount})
    return rows


def fetch_ozon_catalog(headers: dict) -> list[dict]:
    """Возвращает все карточки Ozon как нулевые строки для общей сводки."""
    base = "https://api-seller.ozon.ru"
    url = f"{base}/v3/product/list"
    last_id, products = "", []
    while True:
        data = _api_post(url, headers, {"filter": {"visibility": "ALL"},
                                        "last_id": last_id, "limit": 1000}) or {}
        result = data.get("result", {})
        items = result.get("items", []) or []
        products.extend(items)
        next_id = result.get("last_id") or ""
        if not items or not next_id or next_id == last_id:
            break
        last_id = next_id
    # В начислениях Ozon передаёт SKU, а product/list — product_id. Это разные
    # идентификаторы: получаем SKU карточек отдельным запросом, иначе продажи
    # и артикулы оказываются в разных строках и себестоимость не находится.
    sku_by_product = {}
    product_ids = [item.get("product_id") for item in products if item.get("product_id")]
    for start in range(0, len(product_ids), 1000):
        data = _api_post(f"{base}/v3/product/info/list", headers,
                         {"product_id": product_ids[start:start + 1000]}) or {}
        for item in data.get("items", []) or []:
            stocks = item.get("stocks") or {}
            stock_rows = stocks.get("stocks", []) if isinstance(stocks, dict) else stocks
            skus = [str(stock.get("sku")) for stock in stock_rows or [] if stock.get("sku")]
            sku_by_product[str(item.get("id") or item.get("product_id"))] = skus

    catalog_rows = []
    for item in products:
        product_id = str(item.get("product_id", ""))
        skus = sku_by_product.get(product_id) or [product_id]
        for sku in dict.fromkeys(skus):
            catalog_rows.append({"Дата начисления": None, "Группа услуг": "Каталог",
                                 "Тип начисления": "", "SKU": sku,
                                 "Артикул": item.get("offer_id", ""), "Количество": 0,
                                 "Сумма итого, руб.": 0})
    print(f"  Ozon API: в каталог добавлено SKU: {len(catalog_rows)}")
    return catalog_rows


def fetch_ozon_api(date_from: str, date_to: str) -> pd.DataFrame:
    """Загружает начисления Ozon из актуального Seller API без файлов отчёта."""
    client_id = _ask_secret("Client ID Ozon (не сохраняется): ", "OZON_CLIENT_ID")
    api_key = _ask_secret("API-ключ Ozon (не сохраняется): ", "OZON_API_KEY")
    if not client_id or not api_key:
        raise MarketplaceAPIError("Для Ozon нужны Client ID и API-ключ.")
    headers = {"Client-Id": client_id, "Api-Key": api_key, "Content-Type": "application/json"}
    base = "https://api-seller.ozon.ru"
    type_data = _api_post(f"{base}/v1/finance/accrual/types", headers, {}) or {}
    type_names = {item.get("id"): item.get("description") or item.get("name") or "Услуга"
                  for item in type_data.get("accrual_types", [])}
    rows, current, finish = [], date.fromisoformat(date_from), date.fromisoformat(date_to)
    while current <= finish:
        day, last_id, page_count = current.isoformat(), "", 0
        print(f"  Ozon API: {day}")
        while True:
            page_count += 1
            if page_count > 1000:
                raise MarketplaceAPIError(f"Слишком много страниц начислений за {day}.")
            data = _api_post(f"{base}/v1/finance/accrual/by-day", headers,
                             {"date": day, "last_id": last_id}) or {}
            accruals = data.get("accruals", []) or []
            for accrual in accruals:
                rows.extend(_ozon_rows_from_accrual(accrual, type_names, day))
            next_id = data.get("last_id") or ""
            if not accruals or not next_id or next_id == last_id:
                break
            last_id = next_id
        current += timedelta(days=1)
    # Добавляем карточки без продаж: они попадут в группировку с нулевыми суммами.
    rows.extend(fetch_ozon_catalog(headers))
    if not rows:
        raise MarketplaceAPIError("Ozon API не вернул ни начислений, ни карточек товаров.")
    return pd.DataFrame(rows)


def fetch_wb_catalog() -> list[dict]:
    """Загружает все активные карточки WB для включения в сводку с нулевыми продажами."""
    token = _ask_secret("Токен WB с доступом «Контент» (не сохраняется): ", "WB_CONTENT_TOKEN")
    if not token:
        raise MarketplaceAPIError("Для полного списка WB нужен токен категории «Контент».")
    token = _clean_wb_token(token)
    url = "https://content-api.wildberries.ru/content/v2/get/cards/list"
    headers = {"Authorization": token, "Content-Type": "application/json"}
    cursor, rows = {}, []
    while True:
        payload = {"settings": {"cursor": {"limit": 100, **cursor},
                                "filter": {"withPhoto": -1}, "sort": {"ascending": True}}}
        data = _api_post(url, headers, payload) or {}
        cards = data.get("cards", []) or []
        for card in cards:
            rows.append({"Предмет": card.get("subjectName", ""),
                         "Код номенклатуры": card.get("nmID", ""),
                         "Артикул поставщика": card.get("vendorCode", ""),
                         "Тип документа": "", "Обоснование для оплаты": "", "Кол-во": 0})
        next_cursor = data.get("cursor", {}) or {}
        next_nm_id, next_updated = next_cursor.get("nmID"), next_cursor.get("updatedAt")
        if not cards or not next_nm_id or not next_updated:
            break
        cursor = {"nmID": next_nm_id, "updatedAt": next_updated}
    print(f"  WB API: в каталог добавлено карточек: {len(rows)}")
    return rows


def fetch_wb_api(date_from: str, date_to: str) -> pd.DataFrame:
    """Загружает детализацию финансовых отчётов WB из действующего API v1."""
    token = _ask_secret("Токен WB с доступом «Финансы» (не сохраняется): ", "WB_API_TOKEN")
    if not token:
        raise MarketplaceAPIError("Для WB нужен токен категории «Финансы».")
    token = _clean_wb_token(token)
    url = "https://finance-api.wildberries.ru/api/finance/v1/sales-reports/detailed"
    headers = {"Authorization": token, "Content-Type": "application/json"}
    field_map = {
        "subjectName": "Предмет", "nmId": "Код номенклатуры", "vendorCode": "Артикул поставщика",
        "docTypeName": "Тип документа", "sellerOperName": "Обоснование для оплаты",
        "quantity": "Кол-во", "officeName": "Склад", "deliveryAmount": "Количество доставок",
        "returnAmount": "Количество возврата", "retailAmount": "Вайлдберриз реализовал Товар (Пр)",
        "forPay": "К перечислению Продавцу за реализованный Товар", "deliveryService": "Услуги по доставке товара покупателю",
        "penalty": "Общая сумма штрафов", "paidAcceptance": "Операции на приемке", "paidStorage": "Хранение",
        "deduction": "Удержания", "retailPrice": "Цена розничная", "commissionPercent": "Размер кВВ, %",
        "vw": "Вознаграждение Вайлдберриз (ВВ), без НДС", "vwNds": "НДС с Вознаграждения Вайлдберриз",
        "acquiringFee": "Компенсация платёжных услуг/Комиссия за интеграцию платёжных сервисов",
        "saleDt": "Дата продажи", "orderDt": "Дата заказа покупателем",
    }
    records, cursor = [], 0
    page_limit = 100000
    while True:
        payload = {"dateFrom": date_from, "dateTo": date_to, "period": "weekly",
                   "limit": page_limit, "rrdId": cursor}
        data = _api_post(url, headers, payload)
        if data is None:
            break
        if not isinstance(data, list):
            raise MarketplaceAPIError("Неожиданный формат ответа WB API.")
        if not data:
            break
        records.extend(data)
        # Лимит WB — один запрос в минуту. Обычно ответ существенно меньше
        # 100 000 строк, поэтому не запрашиваем пустую «следующую страницу»
        # и не расходуем лишний запрос, который приводит к 429.
        if len(data) < page_limit:
            break
        next_cursor = data[-1].get("rrdId")
        if not next_cursor or next_cursor == cursor:
            break
        cursor = next_cursor
        print(f"  WB API: получено строк {len(records)}")
        print("  WB ограничивает запросы: жду 60 секунд перед следующей страницей...")
        time.sleep(60)
    financial_rows = [{target: item.get(source, "") for source, target in field_map.items()}
                      for item in records]
    catalog_rows = fetch_wb_catalog()
    if not financial_rows and not catalog_rows:
        raise MarketplaceAPIError("WB API не вернул ни детализации, ни карточек товаров.")
    return pd.DataFrame(financial_rows + catalog_rows)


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
    #  C  Средняя цена продавца (из API Ozon)
    #  D  Средняя цена на сайте (из API Ozon)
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
        "Средняя цена\nна сайте Ozon",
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

        seller_price = a.get("Цена продавца API")
        site_price = a.get("Цена на сайте API")
        coinvest_pct = a.get("Соинвест Ozon, % API")
        has_api_prices = pd.notna(seller_price) and pd.notna(site_price)

        # Для API используем исходные цены Ozon. Для старых Excel-выгрузок
        # сохраняем прежний расчёт, так как этих полей в них нет.
        ws.cell(row=r, column=3,
                value=round(float(seller_price), 2) if has_api_prices
                else f'=IF(F{r}=0,"",ROUND(N{r}/F{r},2))'
                ).number_format = FMT_MONEY
        ws.cell(row=r, column=4,
                value=round(float(site_price), 2) if has_api_prices
                else f'=IF(F{r}=0,"",ROUND(K{r}/F{r},2))'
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

        # O — Соинвест = разница между ценой продавца и ценой на сайте Ozon.
        ws.cell(row=r, column=15,
                value=round(float(coinvest_pct), 2) if pd.notna(coinvest_pct)
                else f'=IF(N{r}=0,"",ROUND((L{r}+M{r})*100/N{r},2))'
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

def run_ozon_pipeline(paths, output_dir: Path | None = None, output_name: str | None = None):
    print("Читаю и склеиваю...")
    merged = read_ozon_all(paths)
    return run_ozon_dataframe(merged, output_dir or Path(paths[0]).parent, output_name)


def run_ozon_dataframe(merged: pd.DataFrame, output_dir: Path, output_name: str | None = None):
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
    out_name = output_name.strip() if output_name else f"report_{platform_tag}_{period}.xlsx"
    if not out_name.lower().endswith(".xlsx"):
        out_name += ".xlsx"
    out_path = output_dir / out_name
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


def run_wb_pipeline(paths, output_dir: Path | None = None, output_name: str | None = None):
    print("Читаю и склеиваю...")
    merged = read_wb_all(paths)
    return run_wb_dataframe(merged, output_dir or Path(paths[0]).parent, output_name)


def run_wb_dataframe(merged: pd.DataFrame, output_dir: Path, output_name: str | None = None):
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

    out_name = output_name.strip() if output_name else f"report_WB_{period}.xlsx"
    if not out_name.lower().endswith(".xlsx"):
        out_name += ".xlsx"
    out_path = output_dir / out_name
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

def run_console():
    print("=== Конвертер отчётов Ozon / Wildberries ===")
    print("Источник данных: 1 — Excel-файлы, 2 — API Ozon, 3 — API Wildberries")
    source = input("Выберите источник [1]: ").strip() or "1"
    if source in {"2", "3"}:
        try:
            date_from, date_to = ask_api_period()
            output_dir = BASE_DIR / "reports"
            output_dir.mkdir(exist_ok=True)
            if source == "2":
                print("Получаю начисления из Ozon API...")
                run_ozon_dataframe(fetch_ozon_api(date_from, date_to), output_dir)
            else:
                print("Получаю детализацию из WB API...")
                run_wb_dataframe(fetch_wb_api(date_from, date_to), output_dir)
        except MarketplaceAPIError as exc:
            print(f"Ошибка API: {exc}")
            sys.exit(1)
        return
    if source != "1":
        print("Неизвестный вариант источника.")
        sys.exit(1)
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


def run_desktop_app():
    """Главное окно приложения: работа без ввода команд в консоли."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Финансовые отчёты Ozon / Wildberries")
    root.resizable(False, False)
    root.configure(padx=16, pady=14)

    source = tk.StringVar(value="ozon")
    period = [date.today().replace(day=1).isoformat(), date.today().isoformat()]
    period_label = tk.StringVar(value=f"{period[0]} — {period[1]}")
    status = tk.StringVar(value="Выберите источник, период и нажмите «Сформировать отчёт».")
    selected_files = []
    files_label = tk.StringVar(value="Файлы не выбраны")
    ozon_client = tk.StringVar(value=os.getenv("OZON_CLIENT_ID", ""))
    ozon_key = tk.StringVar(value=os.getenv("OZON_API_KEY", ""))
    wb_token = tk.StringVar(value=os.getenv("WB_API_TOKEN", ""))
    output_dir = tk.StringVar(value=str(BASE_DIR / "reports"))
    output_name = tk.StringVar()
    last_default_name = [""]

    def update_default_name(*_):
        tag = {"ozon": "Ozon", "wb": "Wildberries", "files": "Отчёт"}[source.get()]
        default = f"Отчёт_{tag}_{period[0]}_по_{period[1]}.xlsx"
        if not output_name.get().strip() or output_name.get() == last_default_name[0]:
            output_name.set(default)
        last_default_name[0] = default

    update_default_name()
    source.trace_add("write", update_default_name)

    frame = ttk.LabelFrame(root, text="Источник данных", padding=10)
    frame.grid(row=0, column=0, sticky="ew")
    ttk.Radiobutton(frame, text="Ozon API", variable=source, value="ozon").grid(row=0, column=0, padx=(0, 14))
    ttk.Radiobutton(frame, text="Wildberries API", variable=source, value="wb").grid(row=0, column=1, padx=(0, 14))
    ttk.Radiobutton(frame, text="Скачанные Excel-файлы", variable=source, value="files").grid(row=0, column=2)

    credentials = ttk.LabelFrame(root, text="Доступ к API", padding=10)
    credentials.grid(row=1, column=0, sticky="ew", pady=(10, 0))
    for column in range(3):
        credentials.columnconfigure(column, weight=1)
    ttk.Label(credentials, text="Ozon Client ID").grid(row=0, column=0, sticky="w")
    ozon_client_entry = ttk.Entry(credentials, textvariable=ozon_client, width=26)
    ozon_client_entry.grid(row=1, column=0, padx=(0, 8))
    ttk.Label(credentials, text="Ozon API key").grid(row=0, column=1, sticky="w")
    ozon_key_entry = ttk.Entry(credentials, textvariable=ozon_key, width=30, show="•")
    ozon_key_entry.grid(row=1, column=1, padx=(0, 8))
    ttk.Label(credentials, text="WB токен «Финансы + Контент»").grid(row=0, column=2, sticky="w")
    wb_token_entry = ttk.Entry(credentials, textvariable=wb_token, width=30, show="•")
    wb_token_entry.grid(row=1, column=2)

    controls = ttk.LabelFrame(root, text="Период и файлы", padding=10)
    controls.grid(row=2, column=0, sticky="ew", pady=(10, 0))

    def choose_period():
        try:
            selected = ask_period_calendar(root)
        except Exception as exc:
            messagebox.showerror("Календарь", f"Не удалось открыть календарь: {exc}", parent=root)
            return
        if selected:
            period[:] = selected
            period_label.set(f"{selected[0]} — {selected[1]}")
            update_default_name()

    def choose_files():
        selected = filedialog.askopenfilenames(
            parent=root, title="Выберите отчёты Ozon или Wildberries",
            filetypes=[("Excel-файлы", "*.xlsx *.xls"), ("Все файлы", "*.*")])
        selected_files[:] = list(selected)
        files_label.set(f"Выбрано файлов: {len(selected_files)}" if selected_files else "Файлы не выбраны")

    ttk.Button(controls, text="Выбрать период…", command=choose_period).grid(row=0, column=0, sticky="w")
    ttk.Label(controls, textvariable=period_label).grid(row=0, column=1, padx=(10, 24), sticky="w")
    ttk.Button(controls, text="Выбрать Excel-файлы…", command=choose_files).grid(row=0, column=2)
    ttk.Label(controls, textvariable=files_label).grid(row=1, column=2, pady=(5, 0))

    save_frame = ttk.LabelFrame(root, text="Сохранение отчёта", padding=10)
    save_frame.grid(row=3, column=0, sticky="ew", pady=(10, 0))

    def choose_output_dir():
        chosen = filedialog.askdirectory(parent=root, title="Выберите папку для отчёта", initialdir=output_dir.get())
        if chosen:
            output_dir.set(chosen)

    ttk.Label(save_frame, text="Папка:").grid(row=0, column=0, sticky="w")
    ttk.Entry(save_frame, textvariable=output_dir, width=61).grid(row=0, column=1, padx=6)
    ttk.Button(save_frame, text="Выбрать…", command=choose_output_dir).grid(row=0, column=2)
    ttk.Label(save_frame, text="Имя файла:").grid(row=1, column=0, sticky="w", pady=(8, 0))
    ttk.Entry(save_frame, textvariable=output_name, width=40).grid(row=1, column=1, sticky="w", padx=6, pady=(8, 0))
    ttk.Label(save_frame, text="Необязательно; .xlsx добавится автоматически.").grid(
        row=1, column=2, sticky="w", pady=(8, 0))

    def paste_into(widget):
        try:
            widget.delete(0, "end")
            widget.insert(0, root.clipboard_get())
            widget.focus_set()
        except tk.TclError:
            messagebox.showerror("Буфер обмена", "В буфере обмена нет текста.", parent=root)
        return "break"

    def paste_shortcut(event, widget):
        # В русской раскладке Windows Ctrl+V приходит как «м»/Cyrillic_em.
        if (event.keysym.lower() in {"v", "м", "cyrillic_em"}
                or event.keycode in {77, 86} or event.char == "\x16"):
            return paste_into(widget)

    for entry in (ozon_client_entry, ozon_key_entry, wb_token_entry):
        entry.bind("<Control-KeyPress>", lambda event, widget=entry: paste_shortcut(event, widget))
        entry.bind("<Shift-Insert>", lambda event, widget=entry: paste_into(widget))
        entry.bind("<<Paste>>", lambda event, widget=entry: paste_into(widget))

    actions = ttk.Frame(root)
    actions.grid(row=4, column=0, sticky="ew", pady=(12, 0))
    generate = ttk.Button(actions, text="Сформировать отчёт")
    generate.pack(side="left")
    check_act = ttk.Button(actions, text="Проверить акт сверки…")
    check_act.pack(side="left", padx=(8, 0))
    ttk.Label(actions, textvariable=status, wraplength=620).pack(side="left", padx=12)

    def complete(message, error=False, open_path: Path | None = None):
        generate.configure(state="normal")
        check_act.configure(state="normal")
        status.set(message)
        if error:
            messagebox.showerror("Отчёт не сформирован", message, parent=root)
        else:
            messagebox.showinfo("Готово", message, parent=root)
            if open_path and messagebox.askyesno(
                    "Открыть файл", "Открыть таблицу сверки в Excel сейчас?", parent=root):
                try:
                    os.startfile(open_path)  # type: ignore[attr-defined]
                except OSError as exc:
                    messagebox.showerror("Открытие файла", f"Не удалось открыть Excel-файл: {exc}", parent=root)

    def work(settings):
        old_env = {key: os.environ.get(key) for key in
                   ("OZON_CLIENT_ID", "OZON_API_KEY", "WB_API_TOKEN", "WB_CONTENT_TOKEN")}
        try:
            if settings["source"] == "ozon":
                os.environ.update({"OZON_CLIENT_ID": settings["ozon_client"], "OZON_API_KEY": settings["ozon_key"]})
                if not settings["ozon_client"] or not settings["ozon_key"]:
                    raise MarketplaceAPIError("Введите Client ID и API-ключ Ozon.")
                run_ozon_dataframe(fetch_ozon_api(*period), Path(settings["output_dir"]), settings["output_name"])
            elif settings["source"] == "wb":
                os.environ.update({"WB_API_TOKEN": settings["wb_token"], "WB_CONTENT_TOKEN": settings["wb_token"]})
                if not settings["wb_token"]:
                    raise MarketplaceAPIError("Введите токен WB с доступами «Финансы» и «Контент».")
                run_wb_dataframe(fetch_wb_api(*period), Path(settings["output_dir"]), settings["output_name"])
            else:
                if not settings["files"]:
                    raise MarketplaceAPIError("Выберите хотя бы один Excel-файл.")
                platforms = {t for path in settings["files"] if (t := detect_report_type(path))}
                if not platforms:
                    raise MarketplaceAPIError("Не удалось определить тип выбранных отчётов.")
                if platforms == {"wb"}:
                    run_wb_pipeline(settings["files"], Path(settings["output_dir"]), settings["output_name"])
                else:
                    run_ozon_pipeline(settings["files"], Path(settings["output_dir"]), settings["output_name"])
            destination = Path(settings["output_dir"])
            root.after(0, lambda path=destination: complete(f"Отчёт сохранён в папке: {path}"))
        except Exception as exc:
            error_text = f"Ошибка: {exc}"
            root.after(0, lambda text=error_text: complete(text, error=True))
        finally:
            for key, value in old_env.items():
                if value is None:
                    os.environ.pop(key, None)
                else:
                    os.environ[key] = value

    def start():
        if not Path(CONFIG_FILE).exists():
            messagebox.showerror("Нужна настройка", "Создайте config.json с налоговой ставкой и себестоимостью перед запуском.", parent=root)
            return
        if not output_dir.get().strip():
            messagebox.showerror("Папка сохранения", "Выберите папку для отчёта.", parent=root)
            return
        target_dir = Path(output_dir.get().strip())
        try:
            target_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            messagebox.showerror("Папка сохранения", f"Не удалось создать папку: {exc}", parent=root)
            return
        generate.configure(state="disabled")
        status.set("Получаю данные и формирую Excel…")
        settings = {
            "source": source.get(), "ozon_client": ozon_client.get().strip(),
            "ozon_key": ozon_key.get().strip(), "wb_token": wb_token.get().strip(),
            "files": list(selected_files), "output_dir": str(target_dir),
            "output_name": output_name.get().strip(),
        }
        threading.Thread(target=work, args=(settings,), daemon=True).start()

    def start_act_check():
        pdf_path = filedialog.askopenfilename(
            parent=root, title="Выберите акт сверки Wildberries в PDF",
            filetypes=[("PDF-файлы", "*.pdf"), ("Все файлы", "*.*")],
        )
        if not pdf_path:
            return
        if not wb_token.get().strip():
            messagebox.showerror(
                "Токен WB", "Введите токен WB с категорией «Финансы» для сверки акта.",
                parent=root,
            )
            return
        default_name = f"Сверка_WB_{Path(pdf_path).stem}.xlsx"
        destination = filedialog.asksaveasfilename(
            parent=root, title="Куда сохранить таблицу расхождений",
            initialdir=output_dir.get() or str(BASE_DIR / "reports"), initialfile=default_name,
            defaultextension=".xlsx", filetypes=[("Excel-файлы", "*.xlsx")],
        )
        if not destination:
            return
        generate.configure(state="disabled")
        check_act.configure(state="disabled")
        status.set("Читаю акт и сверяю его с финансовыми отчётами WB…")

        def work_act():
            try:
                actual_path = check_wb_reconciliation_act(pdf_path, wb_token.get().strip(), destination)
                root.after(0, lambda path=actual_path: complete(
                    f"Таблица сверки сохранена: {path}", open_path=path))
            except Exception as exc:
                error_text = f"Ошибка проверки акта: {exc}"
                root.after(0, lambda text=error_text: complete(text, error=True))

        threading.Thread(target=work_act, daemon=True).start()

    generate.configure(command=start)
    check_act.configure(command=start_act_check)
    root.mainloop()


def main():
    try:
        run_desktop_app()
    except Exception as exc:
        print(f"Окно интерфейса недоступно: {exc}")
        run_console()


if __name__ == "__main__":
    main()
