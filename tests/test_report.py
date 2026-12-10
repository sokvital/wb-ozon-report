import json
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook

import wb_ozon_report as report


def test_ozon_api_accrual_is_converted_to_existing_accrual_columns():
    rows = report._ozon_rows_from_accrual(
        {
            "posting": {
                "products": [
                    {
                        "sku": 123,
                        "offer_id": "item-1",
                        "quantity": 2,
                        "commission": {
                            "seller_price": {"amount": "1000"},
                            "sale_commission": {"amount": "-150"},
                        },
                        "delivery": {"services": [{"type_id": 7, "accrued": {"amount": "-50"}}]},
                    }
                ]
            }
        },
        {7: "Логистика"},
        "2026-12-01",
    )

    result = pd.DataFrame(rows)
    assert set(result["Группа услуг"]) == {"Продажи", "Вознаграждение Ozon", "Услуги доставки"}
    assert result.loc[result["Группа услуг"] == "Продажи", "Количество"].iloc[0] == 2
    assert result["Сумма итого, руб."].sum() == 800


def test_categorize_sales_and_advertising():
    assert report.categorize(
        {"Группа услуг": "Продажи", "Тип начисления": "Выручка"}
    ) == "Выручка"
    assert report.categorize(
        {"Группа услуг": "Продвижение и реклама", "Тип начисления": "Оплата за клик"}
    ) == "Реклама: клик"
    assert report.categorize(
        {"Группа услуг": "Неизвестная группа", "Тип начисления": "Неизвестный тип"}
    ) == "Прочее"


def test_normalize_ozon_converts_values_and_sku():
    source = pd.DataFrame(
        {
            "Группа услуг": [" Продажи ", None],
            "Тип начисления": ["Выручка", "Логистика"],
            "Артикул": [" art-1 ", None],
            "SKU": [123.0, None],
            "Количество": ["2", "bad"],
            "Сумма итого, руб.": ["100.50", None],
        }
    )

    result = report.normalize_ozon(source)

    assert result["SKU"].tolist() == ["123", ""]
    assert result["Количество"].tolist() == [2.0, 0.0]
    assert result["Сумма итого, руб."].tolist() == [100.5, 0.0]
    assert result["Артикул"].tolist() == ["art-1", ""]
    assert result["Статья"].tolist() == ["Выручка", "Прочее"]


def test_period_helpers_return_sorted_date_range_and_fallback():
    dates = pd.DataFrame({"Дата начисления": ["2026-02-10", "2026-01-03"]})
    wb_dates = pd.DataFrame({"Дата продажи": ["2026-02-10", "2026-01-03"]})

    assert report.period_from_ozon(dates) == "03.01.2026-10.02.2026"
    assert report.period_from_ozon(pd.DataFrame()) == "период_не_определён"
    assert report.period_from_wb(wb_dates) == "03.01.2026-10.02.2026"
    assert report.period_from_wb(pd.DataFrame()) == "период_не_определён"


def test_load_config_cleans_invalid_costs(tmp_path, monkeypatch):
    config_path = tmp_path / "config.json"
    config_path.write_text(
        json.dumps(
            {
                "tax_rate": 7,
                "unit_cost": {"valid": "12.5", "zero": 0, "negative": -1, "bad": "x"},
            }
        ),
        encoding="utf-8",
    )
    monkeypatch.setattr(report, "CONFIG_FILE", str(config_path))

    result = report.load_config()

    assert result == {"tax_rate": 7, "unit_cost": {"valid": 12.5}}


def test_safe_save_writes_workbook_and_detects_excel_lock(tmp_path):
    output = tmp_path / "report.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = "ok"

    actual_path = report.safe_save(workbook, output)

    assert actual_path == output
    assert output.exists()
    assert report.is_open_in_excel(output) is False

    lock_file = output.with_name("~$" + output.name)
    lock_file.touch()
    try:
        assert report.is_open_in_excel(output) is True
    finally:
        lock_file.unlink()

    saved = load_workbook(output, read_only=True)
    assert saved.active["A1"].value == "ok"
    saved.close()


def test_detect_report_type_identifies_ozon_and_wildberries(tmp_path):
    ozon_path = tmp_path / "ozon.xlsx"
    ozon_book = Workbook()
    ozon_book.active.title = "Начисления"
    ozon_book.save(ozon_path)

    wb_path = tmp_path / "wb.xlsx"
    wb_book = Workbook()
    sheet = wb_book.active
    sheet.append(["Номер поставки", "Обоснование для оплаты"])
    sheet.append(["123", "Продажа"])
    wb_book.save(wb_path)

    assert report.detect_report_type(str(ozon_path)) == "ozon"
    assert report.detect_report_type(str(wb_path)) == "wb"
    assert report.detect_report_type(str(tmp_path / "missing.xlsx")) is None


def test_build_ozon_articles_aggregates_sales_and_costs():
    source = pd.DataFrame(
        {
            "SKU": ["100", "100"],
            "Артикул": ["item", "item"],
            "Группа услуг": ["Продажи", "Вознаграждение Ozon"],
            "Тип начисления": ["Выручка", "Комиссия"],
            "Количество": [2, 0],
            "Сумма итого, руб.": [1000, -150],
            "Статья": ["Выручка", "Вознаграждение Ozon"],
        }
    )

    result = report.build_ozon_articles(source).iloc[0]

    assert result["Продажи, шт"] == 2
    assert result["Выручка"] == 1000
    assert result["Вознаграждение Ozon"] == -150
    assert result["ИТОГО к выплате"] == 850


def test_build_ozon_articles_calculates_api_coinvest_from_prices():
    source = pd.DataFrame(
        {
            "SKU": ["100", "100"], "Артикул": ["item", "item"],
            "Группа услуг": ["Продажи", "Продажи"],
            "Тип начисления": ["Выручка", "Выручка"],
            "Количество": [1, 2], "Сумма итого, руб.": [1000, 2000],
            "Статья": ["Выручка", "Выручка"],
            "Цена продавца API": [1000, 1000], "Цена на сайте API": [800, 900],
        }
    )

    result = report.build_ozon_articles(source).iloc[0]

    assert result["Цена продавца API"] == 1000
    assert round(result["Цена на сайте API"], 2) == round(2600 / 3, 2)
    assert round(result["Соинвест Ozon, % API"], 2) == round((1000 - 2600 / 3) * 100 / 1000, 2)


def test_build_ozon_articles_keeps_catalog_item_without_sales():
    source = pd.DataFrame(
        {
            "SKU": ["100"], "Артикул": ["not-sold"], "Группа услуг": ["Каталог"],
            "Тип начисления": [""], "Количество": [0], "Сумма итого, руб.": [0],
            "Статья": ["Прочее"],
        }
    )

    result = report.build_ozon_articles(source).iloc[0]

    assert result["Артикул"] == "not-sold"
    assert result["Продажи, шт"] == 0
    assert result["ИТОГО к выплате"] == 0


def test_build_ozon_articles_assigns_catalog_article_to_sales_by_sku():
    source = pd.DataFrame(
        {
            "SKU": ["123", "123"], "Артикул": ["", "article-1"],
            "Группа услуг": ["Продажи", "Каталог"],
            "Тип начисления": ["Выручка", ""], "Количество": [2, 0],
            "Сумма итого, руб.": [1000, 0], "Статья": ["Выручка", "Прочее"],
        }
    )

    result = report.build_ozon_articles(source)

    assert len(result) == 1
    assert result.iloc[0]["Артикул"] == "article-1"
    assert result.iloc[0]["Продажи, шт"] == 2


def test_build_wb_articles_net_sales_and_payout():
    source = pd.DataFrame(
        {
            "Код номенклатуры": ["10", "10"],
            "Артикул поставщика": ["item", "item"],
            "Предмет": ["Товар", "Товар"],
            "Обоснование для оплаты": ["Продажа", "Возврат"],
            "Тип документа": ["Продажа", "Возврат"],
            "Кол-во": [3, 1],
            "Вайлдберриз реализовал Товар (Пр)": [3000, 1000],
            "К перечислению Продавцу за реализованный Товар": [2500, 800],
        }
    )

    result = report.build_wb_articles(source).iloc[0]

    assert result["Продажи, шт"] == 2
    assert result["Продажи валовые, шт"] == 3
    assert result["Пр (выручка)"] == 2000
    assert result["К перечислению"] == 1700
    assert result["Итого к оплате"] == 1700


def test_build_wb_articles_keeps_catalog_item_without_finance_columns():
    source = pd.DataFrame(
        {
            "Предмет": ["Товар"], "Код номенклатуры": [123],
            "Артикул поставщика": ["not-sold"], "Тип документа": [""],
            "Обоснование для оплаты": [""], "Кол-во": [0],
        },
        index=[10],
    )

    result = report.build_wb_articles(source).iloc[0]

    assert result["Артикул"] == "not-sold"
    assert result["Продажи, шт"] == 0
