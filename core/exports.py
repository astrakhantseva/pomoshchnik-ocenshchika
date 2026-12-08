"""Выгрузка результатов в Excel и Word.

Шаг 5. Книга из двух листов: «Аналоги» — все найденные объявления,
«Расчет» — только отмеченные, с живыми формулами корректировок и весов.
Шаг 6. Справка Word: сведения об объекте и источнике, аналоги с фото,
результат расчёта и оговорка.
Шаг 8. Лист «Аренда»: объявления об аренде, приведённые к рублям
за м² в месяц, и средняя ставка формулой.
"""

from __future__ import annotations

import io
import logging
import re
import statistics
from datetime import datetime
from pathlib import Path
from typing import TYPE_CHECKING, Sequence

import requests
from docx import Document
from docx.enum.table import (
    WD_CELL_VERTICAL_ALIGNMENT,
    WD_TABLE_ALIGNMENT,
)
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Protection,
    Side,
)

if TYPE_CHECKING:
    from core.rosreestr import ObjectCard
    from core.yandex import Offer, RentOffer, RentResult, SearchResult

logger = logging.getLogger("appraiser")

XLSX_MIME = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
DOCX_MIME = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
)

PHOTO_PLACEHOLDER = (
    Path(__file__).resolve().parent.parent / "assets" / "photo_unavailable.png"
)
_PHOTO_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Referer": "https://realty.yandex.ru/",
}

MONEY_FORMAT = '#,##0 "₽"'
AREA_FORMAT = '0.0 "м²"'
PERCENT_FORMAT = '0.0" "%'
DATE_FORMAT = "DD.MM.YYYY"
DATETIME_FORMAT = "DD.MM.YYYY HH:MM"
WEIGHT_FORMAT = "0.00"
COUNT_FORMAT = "0"

_HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
_TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
#: Заливка ячеек, которые заполняет оценщик (доработка 2).
_INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
#: Полосатые строки таблиц, чтобы книга читалась глазом (доработка 7).
_STRIPE_FILL = PatternFill("solid", fgColor="F4F7FB")
#: Цвета вкладок листов.
_TAB_COLORS = {
    "Аналоги": "808080",
    "Описания": "A6A6A6",
    "Сравнительный подход": "2E75B6",
    "Аренда": "2F9E8F",
    "Ставка капитализации": "548235",
    "Доходный подход": "C55A11",
    "Согласование": "1F3864",
}
_SIDE = Side(style="thin", color="BFBFBF")
_BORDER = Border(left=_SIDE, right=_SIDE, top=_SIDE, bottom=_SIDE)
_HEADER_FONT = Font(bold=True)
_LINK_FONT = Font(color="0563C1", underline="single")
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT = Alignment(horizontal="left", vertical="top", wrap_text=True)
_RIGHT = Alignment(horizontal="right", vertical="center")


def excel_filename(cad_number: str, when: datetime | None = None) -> str:
    """Имя файла по шаблону ТЗ, но без двоеточий — они запрещены в Windows."""
    when = when or datetime.now()
    safe_number = re.sub(r'[\\/:*?"<>|]+', "_", cad_number or "объект")
    return f"Аналоги_и_расчет_{safe_number}_{when:%Y-%m-%d}.xlsx"


def build_excel(
    card: "ObjectCard",
    segment: str,
    result: "SearchResult",
    all_offers: Sequence["Offer"],
    visible_offers: Sequence["Offer"],
    selected_offers: Sequence["Offer"],
    selected_map: dict[str, bool],
    tolerance: int,
    rent: "RentResult | None" = None,
    rent_offers: Sequence["RentOffer"] = (),
    rent_manual_rate: float | None = None,
) -> bytes:
    """Собрать книгу Excel и вернуть её содержимое."""
    if not selected_offers:
        raise ValueError("Не отмечено ни одного аналога")

    workbook = Workbook()
    sheet_all = workbook.active
    sheet_all.title = "Аналоги"
    sheet_description = workbook.create_sheet("Описания")
    sheet_calc = workbook.create_sheet("Сравнительный подход")
    sheet_rent = workbook.create_sheet("Аренда")
    sheet_capital = workbook.create_sheet("Ставка капитализации")
    sheet_income = workbook.create_sheet("Доходный подход")
    sheet_agreement = workbook.create_sheet("Согласование")

    _fill_analogues(
        sheet_all,
        result,
        all_offers,
        visible_offers,
        selected_map,
    )
    _fill_descriptions(sheet_description, result, all_offers)

    comparison_ref = (
        "'Сравнительный подход'!"
        + _fill_calculation(
            sheet_calc,
            card,
            segment,
            result,
            selected_offers,
            tolerance,
        )
    )
    rent_rate_ref = (
        "'Аренда'!"
        + _fill_rent(
            sheet_rent,
            card,
            segment,
            rent,
            rent_offers,
            rent_manual_rate,
        )
    )
    capital_ref = (
        "'Ставка капитализации'!"
        + _fill_capitalization(
            sheet_capital,
            card,
            selected_offers,
            rent_offers,
        )
    )
    income_ref = (
        "'Доходный подход'!"
        + _fill_income(sheet_income, card, rent_rate_ref, capital_ref)
    )
    _fill_agreement(sheet_agreement, card, comparison_ref, income_ref)

    for name, color in _TAB_COLORS.items():
        if name in workbook.sheetnames:
            workbook[name].sheet_properties.tabColor = color

    workbook.calculation.fullCalcOnLoad = True
    workbook.active = workbook.sheetnames.index("Сравнительный подход")

    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def _fill_descriptions(
    sheet,
    result: "SearchResult",
    all_offers: Sequence["Offer"],
) -> None:
    """Лист «Описания»: текст объявления и признаки из него.

    Доработка 7 (мостик к навыку ``harakteristiki``). Навык читает
    первые шесть колонок: №, адрес, ссылка, дата, текст, новостройка.
    Дальше идут признаки с догадками из текста — их читает глаз
    оценщика, а не скрипт.
    """
    from core import features

    headers = [
        "№",
        "Адрес",
        "Ссылка",
        "Дата обращения",
        "Текст объявления",
        "Новостройка",
        "Состояние",
        "Отдельный вход",
        "Витрины",
        "Класс",
        "Коммуникации",
        "Парковка",
        "Мебель",
        "Аренда",
        "НДС",
        "Коммунальные",
    ]
    _write_header(sheet, 1, headers, height=44)

    found = [
        features.extract_features(offer.description)
        for offer in all_offers
    ]

    for index, (offer, items) in enumerate(zip(all_offers, found), start=1):
        row = index + 1
        _write_int(sheet.cell(row=row, column=1), index)
        _write_text(sheet.cell(row=row, column=2), offer.address)
        _write_link(sheet.cell(row=row, column=3), offer.url)

        date_cell = sheet.cell(row=row, column=4)
        date_cell.value = result.fetched_at
        date_cell.number_format = DATETIME_FORMAT
        date_cell.alignment = _CENTER

        text_cell = sheet.cell(row=row, column=5)
        text_cell.value = _truncate(offer.description, 1500) or "нет текста"
        text_cell.alignment = _LEFT

        _write_text(sheet.cell(row=row, column=6), "нет данных", center=True)

        values = features.by_factor(items)
        for column, factor in zip(
            range(7, 17),
            (
                "Состояние",
                "Отдельный вход",
                "Витрины",
                "Класс",
                "Коммуникации",
                "Парковка",
                "Мебель",
                "Аренда",
                "НДС",
                "Коммунальные",
            ),
        ):
            _write_text(
                sheet.cell(row=row, column=column),
                values.get(factor, "—"),
                center=True,
            )

        for column in range(1, len(headers) + 1):
            sheet.cell(row=row, column=column).border = _BORDER
        sheet.row_dimensions[row].height = 60

    _stripe(sheet, 2, len(all_offers) + 1, len(headers))

    sheet.freeze_panes = "A2"
    for column, width in {
        "A": 5,
        "B": 30,
        "C": 14,
        "D": 18,
        "E": 70,
        "F": 14,
        "G": 16,
        "H": 14,
        "I": 10,
        "J": 12,
        "K": 16,
        "L": 12,
        "M": 12,
        "N": 12,
        "O": 12,
        "P": 14,
    }.items():
        sheet.column_dimensions[column].width = width


def _stripe(sheet, first_row: int, last_row: int, columns: int) -> None:
    """Чередование заливки строк — читать таблицу легче."""
    for row in range(first_row, last_row + 1):
        if (row - first_row) % 2 == 0:
            continue
        for column in range(1, columns + 1):
            cell = sheet.cell(row=row, column=column)
            if cell.fill is None or cell.fill.fgColor.rgb in (None, "00000000"):
                cell.fill = _STRIPE_FILL


def _fill_analogues(
    sheet,
    result: "SearchResult",
    all_offers: Sequence["Offer"],
    visible_offers: Sequence["Offer"],
    selected_map: dict[str, bool],
) -> None:
    """Лист «Аналоги»: все найденные объявления."""
    headers = [
        "№",
        "Ссылка",
        "Адрес",
        "Площадь, м²",
        "Цена, ₽",
        "Цена за м², ₽",
        "Этаж",
        "Дата публикации",
        "Дата обращения",
        "В расчёте",
    ]
    _write_header(sheet, 1, headers)

    visible_urls = {offer.url for offer in visible_offers}
    ordered = list(visible_offers)
    ordered.extend(
        offer for offer in all_offers if offer.url not in visible_urls
    )

    for index, offer in enumerate(ordered, start=1):
        row = index + 1
        in_calculation = (
            offer.url in visible_urls
            and selected_map.get(offer.url, True)
        )

        _write_int(sheet.cell(row=row, column=1), index)
        _write_link(sheet.cell(row=row, column=2), offer.url)
        _write_text(sheet.cell(row=row, column=3), offer.address)
        _write_number(
            sheet.cell(row=row, column=4), offer.area, AREA_FORMAT
        )
        _write_number(
            sheet.cell(row=row, column=5), offer.price, MONEY_FORMAT
        )
        _write_number(
            sheet.cell(row=row, column=6),
            offer.price_per_m2,
            MONEY_FORMAT,
        )
        _write_text(sheet.cell(row=row, column=7), offer.floor, center=True)

        published = _parse_datetime(offer.published_at)
        published_cell = sheet.cell(row=row, column=8)
        if published is not None:
            published_cell.value = published
            published_cell.number_format = DATE_FORMAT
            published_cell.alignment = _CENTER
        else:
            _write_text(published_cell, offer.published_at or "—", center=True)

        fetched_cell = sheet.cell(row=row, column=9)
        fetched_cell.value = result.fetched_at
        fetched_cell.number_format = DATETIME_FORMAT
        fetched_cell.alignment = _CENTER

        _write_text(
            sheet.cell(row=row, column=10),
            "да" if in_calculation else "нет",
            center=True,
        )

        for column in range(1, len(headers) + 1):
            sheet.cell(row=row, column=column).border = _BORDER
        sheet.row_dimensions[row].height = 32

    _stripe(sheet, 2, len(ordered) + 1, len(headers))

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:J{len(ordered) + 1}"
    for column, width in {
        "A": 6,
        "B": 16,
        "C": 42,
        "D": 12,
        "E": 16,
        "F": 16,
        "G": 10,
        "H": 16,
        "I": 18,
        "J": 12,
    }.items():
        sheet.column_dimensions[column].width = width


def _fill_calculation(
    sheet,
    card: "ObjectCard",
    segment: str,
    result: "SearchResult",
    selected_offers: Sequence["Offer"],
    tolerance: int,
) -> str:
    """Лист «Расчет» по раскладке Приложения А.

    Возвращает адрес ячейки с ориентиром стоимости — на неё ссылается
    лист «Согласование».
    """
    count = len(selected_offers)
    first_row = 10
    last_row = first_row + count - 1
    weight = 1 / count

    sheet.merge_cells("A1:K1")
    title = sheet["A1"]
    title.value = "Расчёт ориентира стоимости"
    title.font = Font(bold=True, size=14)
    title.alignment = Alignment(horizontal="left", vertical="center")
    sheet.row_dimensions[1].height = 26

    _write_info_label(sheet["A2"], "Кадастровый номер")
    _write_info_value(sheet["B2"], card.cad_number)

    _write_info_label(sheet["A3"], "Адрес объекта")
    sheet.merge_cells("B3:K3")
    _write_info_value(sheet["B3"], card.address)
    sheet["B3"].alignment = _LEFT
    sheet.row_dimensions[3].height = 30

    _write_info_label(sheet["A4"], "Площадь, м²")
    _write_number(sheet["B4"], card.area, AREA_FORMAT)
    _write_info_label(sheet["D4"], "Назначение")
    _write_info_value(sheet["E4"], _purpose(card))

    _write_info_label(sheet["A5"], "Сегмент")
    _write_info_value(sheet["B5"], segment)
    _write_info_label(sheet["D5"], "Источник данных")
    _write_info_value(sheet["E5"], "Яндекс.Недвижимость")

    _write_info_label(sheet["A6"], "Ссылка на выдачу")
    sheet.merge_cells("B6:K6")
    _write_link(sheet["B6"], result.search_url, text="Открыть поиск")
    sheet["B6"].alignment = Alignment(vertical="center")

    _write_info_label(sheet["A7"], "Дата обращения")
    sheet["B7"].value = result.fetched_at
    sheet["B7"].number_format = DATETIME_FORMAT
    sheet["B7"].alignment = Alignment(vertical="center")
    _write_info_label(sheet["D7"], "Допуск")
    if tolerance == result.tolerance:
        tolerance_text = f"±{tolerance} %"
    else:
        tolerance_text = f"±{tolerance} % (сбор ±{result.tolerance} %)"
    _write_info_value(sheet["E7"], tolerance_text)

    # Единая корректировка на торг на весь подход: вводится один раз,
    # в таблице подставляется ссылкой (доработка 2).
    sheet.merge_cells("A8:C8")
    _write_info_label(sheet["A8"], "Корректировка на торг, %")
    torg_input = sheet.cell(row=8, column=4)
    torg_input.number_format = PERCENT_FORMAT
    torg_input.alignment = _CENTER
    torg_input.fill = _INPUT_FILL
    torg_input.border = _BORDER
    torg_input.protection = Protection(locked=False)

    sheet.merge_cells("G8:K8")
    hint = sheet.cell(
        row=8,
        column=7,
        value="Жёлтые ячейки — ввод оценщика",
    )
    hint.font = Font(italic=True)
    hint.alignment = Alignment(horizontal="left", vertical="center")

    headers = [
        "№",
        "Адрес",
        "Ссылка",
        "Площадь, м²",
        "Цена, ₽",
        "Цена за м², ₽",
        "Корректировка на торг, %",
        "Корректировка на площадь, %",
        "Скорректированная цена за м², ₽",
        "Вес",
        "Вклад, ₽",
        "Сумма модулей корректировок, %",
    ]
    _write_header(sheet, 9, headers, height=48)

    for index, offer in enumerate(selected_offers):
        row = first_row + index

        _write_int(sheet.cell(row=row, column=1), index + 1)
        _write_text(sheet.cell(row=row, column=2), offer.address)
        _write_link(sheet.cell(row=row, column=3), offer.url)
        _write_number(
            sheet.cell(row=row, column=4), offer.area, AREA_FORMAT
        )
        _write_number(
            sheet.cell(row=row, column=5), offer.price, MONEY_FORMAT
        )
        _write_number(
            sheet.cell(row=row, column=6),
            offer.price_per_m2,
            MONEY_FORMAT,
        )

        correction_torg = sheet.cell(row=row, column=7)
        # Доработка 2: торг один на подход, в строке — ссылка на ячейку D8.
        correction_torg.value = "=$D$8"
        correction_torg.number_format = PERCENT_FORMAT
        correction_torg.alignment = _CENTER

        correction_area = sheet.cell(row=row, column=8)
        correction_area.value = 0.0
        correction_area.number_format = PERCENT_FORMAT
        correction_area.alignment = _CENTER
        correction_area.protection = Protection(locked=False)

        corrected = sheet.cell(row=row, column=9)
        corrected.value = f"=F{row}*(1+G{row})*(1+H{row})"
        corrected.number_format = MONEY_FORMAT
        corrected.alignment = _RIGHT

        # Доработка 5: сумма модулей корректировок (|торг| + |площадь|).
        modules = sheet.cell(row=row, column=12)
        modules.value = f"=ABS(G{row})+ABS(H{row})"
        modules.number_format = PERCENT_FORMAT
        modules.alignment = _CENTER

        # Вес по обратной сумме модулей корректировок (навык
        # raschet-soglasovanie). Ячейка разблокирована: оценщик может
        # перебить вес вручную, тогда формула в ней заменится числом.
        weight_cell = sheet.cell(row=row, column=10)
        weight_cell.value = (
            f'=IFERROR((1/(1+L{row}))'
            f'/SUMPRODUCT(1/(1+$L${first_row}:$L${last_row})),"")'
        )
        weight_cell.number_format = WEIGHT_FORMAT
        weight_cell.alignment = _CENTER
        weight_cell.protection = Protection(locked=False)

        contribution = sheet.cell(row=row, column=11)
        contribution.value = f"=IFERROR(I{row}*J{row},0)"
        contribution.number_format = MONEY_FORMAT
        contribution.alignment = _RIGHT

        for column in range(1, len(headers) + 1):
            sheet.cell(row=row, column=column).border = _BORDER
        sheet.row_dimensions[row].height = 44

    total_row = last_row + 2

    def total_label(row: int, label: str) -> None:
        sheet.merge_cells(
            start_row=row, start_column=1, end_row=row, end_column=2
        )
        cell = sheet.cell(row=row, column=1, value=label)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        for column in (1, 2):
            styled = sheet.cell(row=row, column=column)
            styled.fill = _TOTAL_FILL
            styled.border = _BORDER

    def total_value(row: int, column: int, value, number_format: str):
        cell = sheet.cell(row=row, column=column, value=value)
        cell.number_format = number_format
        cell.fill = _TOTAL_FILL
        cell.border = _BORDER
        cell.alignment = _RIGHT
        return cell

    total_label(total_row, "Количество аналогов")
    total_value(
        total_row,
        3,
        f"=COUNT(J{first_row}:J{last_row})",
        COUNT_FORMAT,
    )

    total_label(total_row + 1, "Сумма весов")
    total_value(
        total_row + 1,
        10,
        f"=SUM(J{first_row}:J{last_row})",
        WEIGHT_FORMAT,
    )

    total_label(total_row + 2, "Суммарный вклад")
    total_value(
        total_row + 2,
        11,
        f"=SUM(K{first_row}:K{last_row})",
        MONEY_FORMAT,
    )

    total_label(total_row + 3, "Средневзвешенная цена за м²")
    total_value(
        total_row + 3,
        3,
        f"=IFERROR(K{total_row + 2}/J{total_row + 1},0)",
        MONEY_FORMAT,
    )

    total_label(total_row + 4, "Площадь объекта, м²")
    total_value(total_row + 4, 3, card.area or 0, AREA_FORMAT)

    total_label(total_row + 5, "Ориентир стоимости")
    total_value(
        total_row + 5,
        3,
        f"=C{total_row + 3}*C{total_row + 4}",
        MONEY_FORMAT,
    )

    total_label(total_row + 6, "Округлённый ориентир")
    rounded = total_value(
        total_row + 6,
        3,
        f"=ROUND(C{total_row + 5}/10000,0)*10000",
        MONEY_FORMAT,
    )
    rounded.font = Font(bold=True)

    sheet.freeze_panes = "A10"
    for column, width in {
        "A": 6,
        "B": 38,
        "C": 22,
        "D": 20,
        "E": 15,
        "F": 15,
        "G": 18,
        "H": 22,
        "I": 24,
        "J": 8,
        "K": 15,
        "L": 28,
    }.items():
        sheet.column_dimensions[column].width = width

    _stripe(sheet, first_row, last_row, 12)
    _fill_thresholds(sheet, first_row, last_row, total_row + 8)

    _fill_homogeneity(
        sheet,
        first_row,
        last_row,
        total_row + 14,
    )
    _add_price_chart(sheet, first_row, last_row, total_row + 24)

    sheet.protection.sheet = True
    sheet.protection.selectLockedCells = False
    sheet.protection.selectUnlockedCells = False

    return f"C{total_row + 5}"


def _add_price_chart(
    sheet,
    first_row: int,
    last_row: int,
    anchor_row: int,
) -> None:
    """Диаграмма цен аналогов: до и после корректировок (доработка 7)."""
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Цены аналогов, ₽ за м²: до и после корректировок"
    chart.y_axis.title = "₽ за м²"
    chart.x_axis.title = "Аналог"
    chart.add_data(
        Reference(sheet, min_col=6, min_row=9, max_row=last_row),
        titles_from_data=True,
    )
    chart.add_data(
        Reference(sheet, min_col=9, min_row=9, max_row=last_row),
        titles_from_data=True,
    )
    chart.set_categories(
        Reference(sheet, min_col=2, min_row=first_row, max_row=last_row)
    )
    chart.width = 24
    chart.height = 10
    chart.legend.position = "b"
    chart.gapWidth = 60
    sheet.add_chart(chart, f"A{anchor_row}")


def _fill_thresholds(
    sheet,
    first_row: int,
    last_row: int,
    block_row: int,
) -> None:
    """Пороги корректировок (доработка 5, навык raschet-soglasovanie).

    Одна корректировка сверх 25 % или сумма модулей сверх 40 % не
    запрещены: программа считает, сколько таких аналогов, и решает
    оценщик.
    """
    sheet.merge_cells(
        start_row=block_row, start_column=1, end_row=block_row, end_column=2
    )
    title = sheet.cell(row=block_row, column=1, value="Пороги корректировок")
    title.font = Font(bold=True, size=12)
    title.alignment = Alignment(horizontal="left", vertical="center")
    sheet.row_dimensions[block_row].height = 24

    single_row = block_row + 1
    total_row = block_row + 2
    count_single_row = block_row + 3
    count_total_row = block_row + 4

    for row, label in (
        (single_row, "Порог отдельной корректировки, %"),
        (total_row, "Порог суммы модулей, %"),
    ):
        sheet.merge_cells(
            start_row=row, start_column=1, end_row=row, end_column=2
        )
        cell = sheet.cell(row=row, column=1, value=label)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        for column in (1, 2):
            styled = sheet.cell(row=row, column=column)
            styled.fill = _TOTAL_FILL
            styled.border = _BORDER

    single = sheet.cell(row=single_row, column=3, value=0.25)
    single.number_format = PERCENT_FORMAT
    single.alignment = _CENTER
    single.fill = _INPUT_FILL
    single.border = _BORDER
    single.protection = Protection(locked=False)

    total = sheet.cell(row=total_row, column=3, value=0.40)
    total.number_format = PERCENT_FORMAT
    total.alignment = _CENTER
    total.fill = _INPUT_FILL
    total.border = _BORDER
    total.protection = Protection(locked=False)

    for row, label, formula in (
        (
            count_single_row,
            "Аналогов с корректировкой сверх порога",
            f"=SUMPRODUCT(--(ABS(G{first_row}:G{last_row})>C{single_row}))",
        ),
        (
            count_total_row,
            "Аналогов с суммой модулей сверх порога",
            f"=SUMPRODUCT(--(L{first_row}:L{last_row}>C{total_row}))",
        ),
    ):
        sheet.merge_cells(
            start_row=row, start_column=1, end_row=row, end_column=2
        )
        cell = sheet.cell(row=row, column=1, value=label)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        for column in (1, 2):
            styled = sheet.cell(row=row, column=column)
            styled.border = _BORDER
        value = sheet.cell(row=row, column=3)
        value.value = formula
        value.number_format = COUNT_FORMAT
        value.alignment = _CENTER
        value.border = _BORDER


def _fill_homogeneity(
    sheet,
    first_row: int,
    last_row: int,
    block_row: int,
) -> None:
    """Блок однородности выборки по цене за м² (доработка 3).

    Два столбца — до корректировок (цена за м², столбец F) и после
    (скорректированная цена за м², столбец I). Среднее, медиана, размах
    и коэффициент вариации — формулами. Порог коэффициента вариации
    вводит оценщик; пока он пуст, надписи «большой разброс» нет.
    """
    sheet.merge_cells(
        start_row=block_row, start_column=1, end_row=block_row, end_column=4
    )
    title = sheet.cell(
        row=block_row,
        column=1,
        value="Однородность выборки по цене за м²",
    )
    title.font = Font(bold=True, size=12)
    title.alignment = Alignment(horizontal="left", vertical="center")
    sheet.row_dimensions[block_row].height = 24

    threshold_row = block_row + 1
    sheet.merge_cells(
        start_row=threshold_row,
        start_column=1,
        end_row=threshold_row,
        end_column=2,
    )
    _write_info_label(
        sheet.cell(row=threshold_row, column=1),
        "Порог коэффициента вариации, %",
    )
    threshold = sheet.cell(row=threshold_row, column=3)
    _write_input(threshold, PERCENT_FORMAT)
    # Доработка 5: порог по умолчанию 33 % (решение заказчика), оценщик
    # может перебить.
    threshold.value = 0.33

    header_row = block_row + 2
    for column, text in (
        (3, "До корректировок"),
        (4, "После корректировок"),
    ):
        cell = sheet.cell(row=header_row, column=column, value=text)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = _CENTER
        cell.border = _BORDER

    rows = (
        (block_row + 3, "Среднее, ₽/м²", "AVERAGE", MONEY_FORMAT),
        (block_row + 4, "Медиана, ₽/м²", "MEDIAN", MONEY_FORMAT),
        (block_row + 5, "Размах, ₽/м²", "RANGE", MONEY_FORMAT),
        (
            block_row + 6,
            "Коэффициент вариации, %",
            "CV",
            PERCENT_FORMAT,
        ),
    )

    for row, label, _, _ in rows:
        sheet.merge_cells(
            start_row=row, start_column=1, end_row=row, end_column=2
        )
        label_cell = sheet.cell(row=row, column=1, value=label)
        label_cell.font = Font(bold=True)
        label_cell.alignment = Alignment(horizontal="left", vertical="center")
        for column in (1, 2):
            styled = sheet.cell(row=row, column=column)
            styled.fill = _TOTAL_FILL
            styled.border = _BORDER

    ranges = (
        (3, f"F{first_row}:F{last_row}", "C"),
        (4, f"I{first_row}:I{last_row}", "D"),
    )

    for column, source, letter in ranges:
        for row, _, kind, number_format in rows:
            if kind == "AVERAGE":
                formula = f'=IFERROR(AVERAGE({source}),"")'
            elif kind == "MEDIAN":
                formula = f'=IFERROR(MEDIAN({source}),"")'
            elif kind == "RANGE":
                formula = (
                    f'=IFERROR(MAX({source})-MIN({source}),"")'
                )
            else:
                # STDEV — стандартное отклонение по выборке (n−1).
                formula = (
                    f'=IFERROR(STDEV({source})/AVERAGE({source}),"")'
                )
            cell = sheet.cell(row=row, column=column, value=formula)
            cell.number_format = number_format
            cell.alignment = _RIGHT
            cell.fill = _TOTAL_FILL
            cell.border = _BORDER

        verdict_row = block_row + 7
        verdict = sheet.cell(
            row=verdict_row,
            column=column,
            value=(
                f'=IF(OR($C${threshold_row}="",{letter}{block_row + 6}=""),"",'
                f'IF({letter}{block_row + 6}>$C${threshold_row},'
                f'"большой разброс",""))'
            ),
        )
        verdict.font = Font(bold=True, color="C00000")
        verdict.alignment = _CENTER
        verdict.border = _BORDER


def _fill_rent(
    sheet,
    card: "ObjectCard",
    segment: str,
    rent: "RentResult | None",
    offers: Sequence["RentOffer"],
    manual_rate: float | None,
) -> str:
    """Лист «Аренда»: объявления, приведённые к рублям за м² в месяц.

    Возвращает адрес ячейки со средней ставкой — на неё ссылается
    лист «Доходный подход».
    """
    sheet.merge_cells("A1:H1")
    title = sheet["A1"]
    title.value = "Аренда для доходного подхода"
    title.font = Font(bold=True, size=14)
    title.alignment = Alignment(horizontal="left", vertical="center")
    sheet.row_dimensions[1].height = 26

    _write_info_label(sheet["A2"], "Кадастровый номер")
    _write_info_value(sheet["B2"], card.cad_number)

    _write_info_label(sheet["A3"], "Адрес объекта")
    sheet.merge_cells("B3:H3")
    _write_info_value(sheet["B3"], card.address)
    sheet["B3"].alignment = _LEFT
    sheet.row_dimensions[3].height = 30

    _write_info_label(sheet["A4"], "Площадь, м²")
    _write_number(sheet["B4"], card.area, AREA_FORMAT)
    _write_info_label(sheet["D4"], "Сегмент")
    _write_info_value(sheet["E4"], segment)

    _write_info_label(sheet["A5"], "Ссылка на выдачу")
    sheet.merge_cells("B5:H5")
    if rent is None:
        _write_info_value(sheet["B5"], "—")
    else:
        _write_link(sheet["B5"], rent.search_url, text="Открыть поиск")
    sheet["B5"].alignment = Alignment(vertical="center")

    _write_info_label(sheet["A6"], "Дата обращения")
    if rent is None:
        _write_info_value(sheet["B6"], "—")
    else:
        sheet["B6"].value = rent.fetched_at
        sheet["B6"].number_format = DATETIME_FORMAT
        sheet["B6"].alignment = Alignment(vertical="center")
    _write_info_label(sheet["D6"], "Допуск")
    _write_info_value(
        sheet["E6"], f"±{rent.tolerance} %" if rent is not None else "—"
    )

    if offers:
        return _fill_rent_table(sheet, offers)
    return _fill_rent_manual(sheet, manual_rate)


def _fill_rent_table(sheet, offers: Sequence["RentOffer"]) -> str:
    """Таблица объявлений об аренде и средняя ставка формулой."""
    headers = [
        "№",
        "Ссылка",
        "Адрес",
        "Площадь, м²",
        "Ставка, ₽/мес",
        "Ставка за м² в месяц, ₽",
        "Этаж",
        "Как указана цена",
    ]
    _write_header(sheet, 8, headers, height=48)

    first_row = 9
    for index, offer in enumerate(offers):
        row = first_row + index
        _write_int(sheet.cell(row=row, column=1), index + 1)
        _write_link(sheet.cell(row=row, column=2), offer.url)
        _write_text(sheet.cell(row=row, column=3), offer.address)
        _write_number(
            sheet.cell(row=row, column=4), offer.area, AREA_FORMAT
        )
        _write_number(
            sheet.cell(row=row, column=5),
            offer.price_per_month,
            MONEY_FORMAT,
        )
        _write_number(
            sheet.cell(row=row, column=6),
            offer.rate_per_m2_month,
            MONEY_FORMAT,
        )
        _write_text(sheet.cell(row=row, column=7), offer.floor, center=True)
        _write_text(sheet.cell(row=row, column=8), offer.price_basis)

        for column in range(1, len(headers) + 1):
            sheet.cell(row=row, column=column).border = _BORDER
        sheet.row_dimensions[row].height = 32

    last_row = first_row + len(offers) - 1
    _stripe(sheet, first_row, last_row, len(headers) + 2)
    count_row = last_row + 2

    _rent_total_label(sheet, count_row, "Количество объявлений")
    count_cell = sheet.cell(
        row=count_row, column=3, value=f"=COUNT(A{first_row}:A{last_row})"
    )
    count_cell.number_format = COUNT_FORMAT
    count_cell.alignment = _RIGHT

    _rent_total_label(sheet, count_row + 1, "Средняя ставка за м² в месяц")
    average = sheet.cell(
        row=count_row + 1,
        column=3,
        value=f"=IFERROR(AVERAGE(F{first_row}:F{last_row}),0)",
    )
    average.number_format = MONEY_FORMAT
    average.alignment = _RIGHT
    average.font = Font(bold=True)

    sheet.freeze_panes = "A9"
    _set_rent_widths(sheet)

    return f"C{count_row + 1}"


def _fill_rent_manual(sheet, manual_rate: float | None) -> str:
    """Ставка введена оценщиком вручную либо аренда не получена."""
    if manual_rate:
        _rent_total_label(sheet, 8, "Ставка аренды, ₽/м² в месяц", columns=5)
        rate_cell = sheet.cell(row=8, column=6)
        _write_number(rate_cell, float(manual_rate), MONEY_FORMAT)
        rate_cell.fill = _TOTAL_FILL
        rate_cell.border = _BORDER
        note = sheet.cell(row=8, column=8, value="введена вручную")
        note.alignment = _CENTER
        note.border = _BORDER
        average_formula = "=IFERROR(F8,0)"
    else:
        sheet.merge_cells("A8:H8")
        cell = sheet.cell(
            row=8,
            column=1,
            value="Объявления об аренде не получены, ставка не введена.",
        )
        cell.font = Font(italic=True)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.fill = _TOTAL_FILL
        cell.border = _BORDER
        average_formula = "=0"

    _rent_total_label(sheet, 10, "Количество объявлений")
    count_cell = sheet.cell(row=10, column=3, value=0)
    count_cell.number_format = COUNT_FORMAT
    count_cell.alignment = _RIGHT

    _rent_total_label(sheet, 11, "Средняя ставка за м² в месяц")
    average = sheet.cell(row=11, column=3, value=average_formula)
    average.number_format = MONEY_FORMAT
    average.alignment = _RIGHT
    average.font = Font(bold=True)

    _set_rent_widths(sheet)

    return "C11"


def _rent_total_label(sheet, row: int, label: str, columns: int = 2) -> None:
    """Подпись итоговой строки с заливкой и рамкой."""
    if columns > 1:
        sheet.merge_cells(
            start_row=row, start_column=1, end_row=row, end_column=columns
        )
    cell = sheet.cell(row=row, column=1, value=label)
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    for column in range(1, columns + 1):
        styled = sheet.cell(row=row, column=column)
        styled.fill = _TOTAL_FILL
        styled.border = _BORDER


def _set_rent_widths(sheet) -> None:
    for column, width in {
        "A": 6,
        "B": 16,
        "C": 42,
        "D": 13,
        "E": 16,
        "F": 22,
        "G": 10,
        "H": 26,
    }.items():
        sheet.column_dimensions[column].width = width


def _write_input(cell, number_format: str) -> None:
    """Жёлтая ячейка: значение вводит оценщик."""
    cell.number_format = number_format
    cell.alignment = _CENTER
    cell.fill = _INPUT_FILL
    cell.border = _BORDER
    cell.protection = Protection(locked=False)


def _fill_capitalization(
    sheet,
    card: "ObjectCard",
    sale_offers: Sequence["Offer"],
    rent_offers: Sequence["RentOffer"],
) -> str:
    """Лист «Ставка капитализации»: рыночная экстракция по парам.

    Доработка 5 (навык ``dohodnyy-podhod``). Пары «продажа — аренда»
    собираются в Python (``core.extraction``), а доходность, границы
    выбросов, статистика и ставка капитализации считаются формулами:
    оценщик видит, из чего вышло число.
    """
    from core import extraction

    result = extraction.extract(sale_offers, rent_offers)

    sheet.merge_cells("A1:G1")
    title = sheet["A1"]
    title.value = "Ставка капитализации — рыночная экстракция"
    title.font = Font(bold=True, size=14)
    title.alignment = Alignment(horizontal="left", vertical="center")
    sheet.row_dimensions[1].height = 26

    _write_info_label(sheet["A2"], "Кадастровый номер")
    _write_info_value(sheet["B2"], card.cad_number)

    _write_info_label(sheet["A3"], "Адрес объекта")
    sheet.merge_cells("B3:G3")
    _write_info_value(sheet["B3"], card.address)
    sheet["B3"].alignment = _LEFT
    sheet.row_dimensions[3].height = 30

    _write_info_label(sheet["A4"], "Площадь, м²")
    _write_number(sheet["B4"], card.area, AREA_FORMAT)

    _write_info_label(sheet["A6"], "Торг продажи, %")
    torg_sale = sheet["B6"]
    torg_sale.value = 0.0
    _write_input(torg_sale, PERCENT_FORMAT)

    _write_info_label(sheet["A7"], "Торг аренды, %")
    torg_rent = sheet["B7"]
    torg_rent.value = 0.0
    _write_input(torg_rent, PERCENT_FORMAT)

    note = sheet["A8"]
    note.value = (
        "Валовая доходность пары = ставка аренды × 12 / цена продажи, "
        "обе величины приведены к одной основе через торг. "
        f"Уровень пар: {result.level}. Выбросы (вне Q1 − 1,5·IQR … "
        "Q3 + 1,5·IQR) в расчёт не идут."
    )
    note.font = Font(italic=True)
    note.alignment = Alignment(horizontal="left", vertical="center")
    sheet.merge_cells("A8:G8")

    headers = [
        "№",
        "Уровень",
        "Адрес",
        "Ставка аренды, ₽/м² в месяц",
        "Цена продажи, ₽/м²",
        "Валовая доходность, %",
        "Доходность в расчёт, %",
    ]
    _write_header(sheet, 10, headers, height=48)

    first_row = 11
    rows = list(result.pairs)
    if result.level == "сегмент" or not rows:
        rents = [
            offer.rate_per_m2_month
            for offer in rent_offers
            if offer.rate_per_m2_month > 0
        ]
        sales = [
            offer.price_per_m2 for offer in sale_offers if offer.price_per_m2 > 0
        ]
        if rents and sales:
            rows = [
                extraction.Pair(
                    level="сегмент",
                    address="медианы по сегменту",
                    rent_rate=statistics.median(rents),
                    sale_price=statistics.median(sales),
                    rent_count=len(rents),
                    sale_count=len(sales),
                )
            ]

    last_row = first_row + max(len(rows) - 1, 0)
    block = last_row + 2

    lower_row = block + 2
    upper_row = block + 3

    for index, pair in enumerate(rows):
        row = first_row + index
        _write_int(sheet.cell(row=row, column=1), index + 1)
        _write_text(sheet.cell(row=row, column=2), pair.level, center=True)
        _write_text(sheet.cell(row=row, column=3), pair.address)
        _write_number(
            sheet.cell(row=row, column=4), pair.rent_rate, MONEY_FORMAT
        )
        _write_number(
            sheet.cell(row=row, column=5), pair.sale_price, MONEY_FORMAT
        )
        value = sheet.cell(row=row, column=6)
        value.value = f"=(D{row}*(1+$B$7)*12)/(E{row}*(1+$B$6))"
        value.number_format = PERCENT_FORMAT
        value.alignment = _RIGHT

        in_calc = sheet.cell(row=row, column=7)
        in_calc.value = (
            f'=IF(OR(F{row}<$C${lower_row},F{row}>$C${upper_row}),"",F{row})'
        )
        in_calc.number_format = PERCENT_FORMAT
        in_calc.alignment = _RIGHT

        for column in range(1, len(headers) + 1):
            sheet.cell(row=row, column=column).border = _BORDER
        sheet.row_dimensions[row].height = 32

    if not rows:
        sheet.merge_cells(
            start_row=first_row, start_column=1, end_row=first_row, end_column=7
        )
        empty = sheet.cell(
            row=first_row,
            column=1,
            value=(
                "Пар «продажа — аренда» не найдено: экстракция невозможна, "
                "ставку капитализации введите вручную."
            ),
        )
        empty.font = Font(italic=True)
        empty.alignment = Alignment(horizontal="left", vertical="center")
        empty.border = _BORDER

    def row_label(row: int, label: str) -> None:
        sheet.merge_cells(
            start_row=row, start_column=1, end_row=row, end_column=2
        )
        cell = sheet.cell(row=row, column=1, value=label)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        for column in (1, 2):
            styled = sheet.cell(row=row, column=column)
            styled.fill = _TOTAL_FILL
            styled.border = _BORDER

    def row_value(row: int, formula: str, number_format: str):
        cell = sheet.cell(row=row, column=3, value=formula)
        cell.number_format = number_format
        cell.alignment = _RIGHT
        cell.fill = _TOTAL_FILL
        cell.border = _BORDER
        return cell

    raw_span = f"F{first_row}:F{last_row}"
    calc_span = f"G{first_row}:G{last_row}"

    row_label(block, "Первый квартиль доходности (Q1)")
    row_value(block, f'=IFERROR(QUARTILE({raw_span},1),"")', PERCENT_FORMAT)

    row_label(block + 1, "Третий квартиль доходности (Q3)")
    row_value(block + 1, f'=IFERROR(QUARTILE({raw_span},3),"")', PERCENT_FORMAT)

    row_label(lower_row, "Нижняя граница (Q1 − 1,5·IQR)")
    row_value(
        lower_row, f"=IFERROR(C{block}-1.5*(C{block + 1}-C{block}),\"\")",
        PERCENT_FORMAT,
    )

    row_label(upper_row, "Верхняя граница (Q3 + 1,5·IQR)")
    row_value(
        upper_row, f"=IFERROR(C{block + 1}+1.5*(C{block + 1}-C{block}),\"\")",
        PERCENT_FORMAT,
    )

    count_row = upper_row + 1
    row_label(count_row, "Пар в расчёте")
    row_value(count_row, f"=COUNT({calc_span})", COUNT_FORMAT)

    mean_row = count_row + 1
    row_label(mean_row, "Средняя валовая доходность")
    row_value(mean_row, f'=IFERROR(AVERAGE({calc_span}),"")', PERCENT_FORMAT)

    median_row = mean_row + 1
    row_label(median_row, "Медиана валовой доходности")
    median_cell = row_value(
        median_row, f'=IFERROR(MEDIAN({calc_span}),"")', PERCENT_FORMAT
    )
    median_cell.font = Font(bold=True)

    cv_row = median_row + 1
    row_label(cv_row, "Коэффициент вариации")
    row_value(
        cv_row,
        f'=IFERROR(STDEV({calc_span})/AVERAGE({calc_span}),"")',
        PERCENT_FORMAT,
    )

    vrm_row = cv_row + 1
    row_label(vrm_row, "ВРМ (1 / медиана)")
    row_value(vrm_row, f'=IFERROR(1/C{median_row},"")', WEIGHT_FORMAT)

    ratio_row = vrm_row + 1
    row_label(ratio_row, "ЧОД / ПВД с листа «Доходный подход»")
    row_value(
        ratio_row,
        "=IFERROR('Доходный подход'!B11/'Доходный подход'!B7,\"\")",
        PERCENT_FORMAT,
    )

    capital_row = ratio_row + 1
    row_label(capital_row, "Ставка капитализации K = медиана × ЧОД/ПВД")
    capital = row_value(
        capital_row,
        f'=IFERROR(C{median_row}*C{ratio_row},"")',
        PERCENT_FORMAT,
    )
    capital.font = Font(bold=True)

    for column, width in {
        "A": 36,
        "B": 12,
        "C": 40,
        "D": 20,
        "E": 20,
        "F": 20,
        "G": 22,
    }.items():
        sheet.column_dimensions[column].width = width

    sheet.protection.sheet = True
    sheet.protection.selectLockedCells = False
    sheet.protection.selectUnlockedCells = False

    return f"C{capital_row}"


def _fill_income(
    sheet,
    card: "ObjectCard",
    rent_rate_ref: str,
    capital_ref: str,
) -> str:
    """Лист «Доходный подход»: капитализация операционного дохода.

    Доработка 2. Ставка аренды приходит ссылкой с листа «Аренда»,
    остальные входы — жёлтые ячейки оценщика. Единственная
    корректировка — на торг.

    Доработка 5: ставка капитализации по умолчанию берётся с листа
    «Ставка капитализации» (рыночная экстракция), но её можно
    перебить своей — тогда считается своя.
    """
    sheet.merge_cells("A1:B1")
    title = sheet["A1"]
    title.value = "Доходный подход"
    title.font = Font(bold=True, size=14)
    title.alignment = Alignment(horizontal="left", vertical="center")
    sheet.row_dimensions[1].height = 26

    _write_info_label(sheet["A2"], "Кадастровый номер")
    _write_info_value(sheet["B2"], card.cad_number)

    _write_info_label(sheet["A3"], "Адрес объекта")
    _write_info_value(sheet["B3"], card.address)
    sheet["B3"].alignment = _LEFT
    sheet.row_dimensions[3].height = 30

    _write_info_label(sheet["A4"], "Площадь, м²")
    _write_number(sheet["B4"], card.area, AREA_FORMAT)

    _write_info_label(sheet["A6"], "Ставка аренды, ₽ за м² в месяц")
    rate = sheet["B6"]
    rate.value = "=" + rent_rate_ref
    rate.number_format = MONEY_FORMAT
    rate.alignment = _RIGHT

    _write_info_label(sheet["A7"], "Годовой валовой доход (ПВД), ₽")
    gross = sheet["B7"]
    gross.value = "=IFERROR(B6*12*B4,0)"
    gross.number_format = MONEY_FORMAT
    gross.alignment = _RIGHT

    _write_info_label(sheet["A8"], "Потери на недозагрузку, %")
    _write_input(sheet["B8"], PERCENT_FORMAT)

    _write_info_label(sheet["A9"], "Действительный валовой доход (ДВД), ₽")
    effective = sheet["B9"]
    effective.value = "=IFERROR(B7*(1-B8),0)"
    effective.number_format = MONEY_FORMAT
    effective.alignment = _RIGHT

    _write_info_label(sheet["A10"], "Операционные расходы, % от ДВД")
    _write_input(sheet["B10"], PERCENT_FORMAT)

    _write_info_label(sheet["A11"], "Чистый операционный доход (ЧОД), ₽")
    net = sheet["B11"]
    net.value = "=IFERROR(B9*(1-B10),0)"
    net.number_format = MONEY_FORMAT
    net.alignment = _RIGHT

    _write_info_label(
        sheet["A12"], "Своя ставка капитализации, % (необязательно)"
    )
    _write_input(sheet["B12"], PERCENT_FORMAT)

    _write_info_label(sheet["A13"], "Ставка капитализации, %")
    capital = sheet["B13"]
    capital.value = f'=IF(B12<>"",B12,{capital_ref})'
    capital.number_format = PERCENT_FORMAT
    capital.alignment = _CENTER

    _write_info_label(sheet["A14"], "Стоимость до корректировки, ₽")
    before = sheet["B14"]
    # Без дохода (ставка аренды не получена) стоимость пустая, а не нулевая:
    # иначе ноль молча уйдёт в согласование.
    before.value = '=IF(N(B13)=0,"",IFERROR(B11/B13,""))'
    before.number_format = MONEY_FORMAT
    before.alignment = _RIGHT

    _write_info_label(sheet["A15"], "Корректировка на торг, %")
    _write_input(sheet["B15"], PERCENT_FORMAT)

    _write_info_label(sheet["A16"], "Стоимость доходного подхода, ₽")
    total = sheet["B16"]
    total.value = '=IFERROR(B14*(1+B15),"")'
    total.number_format = MONEY_FORMAT
    total.alignment = _RIGHT
    total.font = Font(bold=True)
    total.border = _BORDER

    hint = sheet["A18"]
    hint.value = (
        "Жёлтые ячейки — ввод оценщика. Корректировка одна — на торг."
    )
    hint.font = Font(italic=True)
    hint.alignment = Alignment(horizontal="left", vertical="center")

    sheet.column_dimensions["A"].width = 52
    sheet.column_dimensions["B"].width = 24
    sheet.column_dimensions["C"].width = 4
    sheet.protection.sheet = True
    sheet.protection.selectLockedCells = False
    sheet.protection.selectUnlockedCells = False

    return "B16"


def _fill_agreement(
    sheet,
    card: "ObjectCard",
    comparison_ref: str,
    income_ref: str,
) -> None:
    """Лист «Согласование»: веса подходов и итоговая стоимость.

    Доработка 2. Стоимости приходят ссылками на листы «Расчет» и
    «Доходный подход», веса вводит оценщик. Если сумма весов не 100 %,
    рядом появляется надпись, а итог остаётся пустым.
    """
    sheet.merge_cells("A1:D1")
    title = sheet["A1"]
    title.value = "Согласование результатов"
    title.font = Font(bold=True, size=14)
    title.alignment = Alignment(horizontal="left", vertical="center")
    sheet.row_dimensions[1].height = 26

    _write_info_label(sheet["A2"], "Кадастровый номер")
    _write_info_value(sheet["B2"], card.cad_number)

    _write_info_label(sheet["A3"], "Адрес объекта")
    sheet.merge_cells("B3:D3")
    _write_info_value(sheet["B3"], card.address)
    sheet["B3"].alignment = _LEFT
    sheet.row_dimensions[3].height = 30

    _write_info_label(sheet["A4"], "Площадь, м²")
    _write_number(sheet["B4"], card.area, AREA_FORMAT)

    _write_header(
        sheet,
        6,
        ["Подход", "Стоимость, ₽", "Вес, %"],
        height=32,
    )

    _write_text(sheet["A7"], "Сравнительный подход")
    comparison = sheet["B7"]
    comparison.value = "=" + comparison_ref
    comparison.number_format = MONEY_FORMAT
    comparison.alignment = _RIGHT
    _write_input(sheet["C7"], PERCENT_FORMAT)

    _write_text(sheet["A8"], "Доходный подход")
    income = sheet["B8"]
    income.value = "=" + income_ref
    income.number_format = MONEY_FORMAT
    income.alignment = _RIGHT
    _write_input(sheet["C8"], PERCENT_FORMAT)

    for row in (7, 8):
        for column in (1, 2, 3):
            sheet.cell(row=row, column=column).border = _BORDER

    _write_info_label(sheet["A10"], "Сумма весов")
    weights = sheet["B10"]
    weights.value = "=SUM(C7:C8)"
    weights.number_format = PERCENT_FORMAT
    weights.alignment = _CENTER
    weights.font = Font(bold=True)
    weights.border = _BORDER

    sheet.merge_cells("C10:D10")
    warning = sheet["C10"]
    warning.value = (
        '=IF(COUNT(C7:C8)=0,"",'
        'IF(ROUND(B10,6)<>1,"сумма весов не равна 100 %",""))'
    )
    warning.font = Font(bold=True, color="C00000")
    warning.alignment = Alignment(horizontal="left", vertical="center")

    _write_info_label(
        sheet["A12"], "Итоговая стоимость (точное значение), ₽"
    )
    exact = sheet["B12"]
    exact.value = (
        '=IF(ROUND($B$10,6)<>1,"",'
        'IFERROR($B$7*$C$7+$B$8*$C$8,""))'
    )
    exact.number_format = MONEY_FORMAT
    exact.alignment = _RIGHT
    exact.border = _BORDER

    _write_info_label(
        sheet["A13"], "Итоговая стоимость, округлённая до тысяч, ₽"
    )
    rounded = sheet["B13"]
    rounded.value = '=IF(B12="","",ROUND(B12/1000,0)*1000)'
    rounded.number_format = MONEY_FORMAT
    rounded.alignment = _RIGHT
    rounded.font = Font(bold=True)
    rounded.border = _BORDER

    hint = sheet["A15"]
    hint.value = (
        "Жёлтые ячейки — ввод оценщика. "
        "Сумма весов должна быть равна 100 %."
    )
    hint.font = Font(italic=True)
    hint.alignment = Alignment(horizontal="left", vertical="center")

    for column, width in {
        "A": 44,
        "B": 24,
        "C": 14,
        "D": 26,
    }.items():
        sheet.column_dimensions[column].width = width

    sheet.protection.sheet = True
    sheet.protection.selectLockedCells = False
    sheet.protection.selectUnlockedCells = False


def _write_header(sheet, row: int, headers: Sequence[str], height: int = 32):
    for column, value in enumerate(headers, start=1):
        cell = sheet.cell(row=row, column=column, value=value)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = _CENTER
        cell.border = _BORDER
    sheet.row_dimensions[row].height = height


def _write_info_label(cell, value: str) -> None:
    cell.value = value
    cell.font = Font(bold=True)
    cell.alignment = Alignment(vertical="center")


def _write_info_value(cell, value) -> None:
    cell.value = value if value not in (None, "") else "—"
    cell.alignment = Alignment(vertical="center")


def _write_text(cell, value, center: bool = False) -> None:
    cell.value = value if value not in (None, "") else "—"
    cell.alignment = _CENTER if center else _LEFT


def _write_int(cell, value: int) -> None:
    cell.value = value
    cell.number_format = COUNT_FORMAT
    cell.alignment = _CENTER


def _write_number(cell, value, number_format: str) -> None:
    cell.value = value
    cell.number_format = number_format
    cell.alignment = _RIGHT


def _write_link(cell, url: str, text: str = "Открыть") -> None:
    cell.value = text
    if url:
        cell.hyperlink = url
        cell.font = _LINK_FONT
    cell.alignment = _CENTER


def _purpose(card: "ObjectCard") -> str:
    parts = [part for part in (card.purpose, card.object_type) if part]
    return " / ".join(parts) if parts else "—"


def _parse_datetime(value: str | None) -> datetime | None:
    text = (value or "").strip()
    if not text:
        return None
    try:
        parsed = datetime.fromisoformat(text.replace("Z", "+00:00"))
    except ValueError:
        return None
    if parsed.tzinfo is not None:
        parsed = parsed.replace(tzinfo=None)
    return parsed

def word_filename(cad_number: str, when: datetime | None = None) -> str:
    """Имя файла справки Word, без двоеточий в кадастровом номере."""
    when = when or datetime.now()
    safe_number = re.sub(r'[\\/:*?"<>|]+', "_", cad_number or "объект")
    return f"Справка_{safe_number}_{when:%Y-%m-%d}.docx"


def build_word(
    card: "ObjectCard",
    segment: str,
    segment_source: str,
    result: "SearchResult",
    all_offers: Sequence["Offer"],
    selected_offers: Sequence["Offer"],
    tolerance: int,
    prepared_at: datetime | None = None,
) -> bytes:
    """Собрать справку Word и вернуть её содержимое."""
    if not selected_offers:
        raise ValueError("Не отмечено ни одного аналога")

    prepared_at = prepared_at or datetime.now()
    document = Document()

    _setup_document(document)
    _write_title(document, card, segment, prepared_at)
    _write_object_section(document, card, segment, segment_source)
    _write_source_section(
        document,
        result,
        tolerance,
        all_offers,
        selected_offers,
    )
    _write_methodology(document, segment, tolerance)
    _write_analogues(document, selected_offers, result)
    _write_result(document, selected_offers, card)
    _write_disclaimer(document)

    buffer = io.BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def _setup_document(document) -> None:
    section = document.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)
    section.header_distance = Cm(1.0)
    section.footer_distance = Cm(1.0)

    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.15
    _set_style_fonts(normal)

    for name, size in (("Heading 1", 14), ("Heading 2", 12)):
        style = document.styles[name]
        style.font.name = "Times New Roman"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.paragraph_format.space_before = Pt(12)
        style.paragraph_format.space_after = Pt(6)
        _set_style_fonts(style)

    settings = document.settings.element
    update_fields = OxmlElement("w:updateFields")
    update_fields.set(qn("w:val"), "true")
    settings.append(update_fields)

    _add_page_numbers(section)


def _set_style_fonts(style) -> None:
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attribute in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attribute), "Times New Roman")


def _add_page_numbers(section) -> None:
    paragraph = section.footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    prefix = paragraph.add_run("Стр. ")
    prefix.font.name = "Times New Roman"
    prefix.font.size = Pt(9)

    begin_run = paragraph.add_run()
    begin_run.font.name = "Times New Roman"
    begin_run.font.size = Pt(9)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    begin_run._r.append(begin)
    begin_run._r.append(instruction)
    begin_run._r.append(separate)

    value = paragraph.add_run("1")
    value.font.name = "Times New Roman"
    value.font.size = Pt(9)

    end_run = paragraph.add_run()
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    end_run._r.append(end)


def _write_title(document, card: "ObjectCard", segment: str, prepared_at: datetime) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title = paragraph.add_run("Справка по аналогам")
    title.bold = True
    title.font.name = "Times New Roman"
    title.font.size = Pt(16)
    title.font.color.rgb = RGBColor(0, 0, 0)
    paragraph.paragraph_format.space_after = Pt(8)

    for line in (
        f"Кадастровый номер: {card.cad_number}",
        f"Адрес: {card.address}",
        f"Дата и время подготовки: {_format_datetime(prepared_at)}",
        f"Сегмент: {segment}",
    ):
        item = document.add_paragraph(line)
        item.alignment = WD_ALIGN_PARAGRAPH.CENTER
        item.paragraph_format.space_after = Pt(2)


def _write_object_section(
    document,
    card: "ObjectCard",
    segment: str,
    segment_source: str,
) -> None:
    document.add_heading("1. Сведения об объекте", level=1)
    rows = [
        ("Кадастровый номер", card.cad_number),
        ("Адрес", card.address),
        ("Площадь", _format_area(card.area)),
        ("Назначение", _purpose(card)),
        ("Кадастровая стоимость", _format_money(card.cost_value)),
        ("Сегмент", f"{segment} ({segment_source})"),
        (
            "Источник и дата получения",
            f"НСПД, получено {_format_datetime(card.fetched_at)}",
        ),
    ]
    _add_info_table(document, rows)


def _write_source_section(
    document,
    result: "SearchResult",
    tolerance: int,
    all_offers: Sequence["Offer"],
    selected_offers: Sequence["Offer"],
) -> None:
    document.add_heading("2. Источник данных об аналогах", level=1)

    if tolerance == result.tolerance:
        tolerance_text = f"±{tolerance} %"
    else:
        tolerance_text = f"±{tolerance} % (сбор ±{result.tolerance} %)"

    rows = [
        ("Сайт", "Яндекс.Недвижимость"),
        ("Ссылка на выдачу", None),
        ("Дата и время обращения", _format_datetime(result.fetched_at)),
        ("Сегмент", result.segment),
        ("Допуск по площади", tolerance_text),
        ("Найдено объявлений", str(len(all_offers))),
        ("Отобрано для расчёта", str(len(selected_offers))),
    ]
    _add_info_table(
        document,
        rows,
        links={1: (result.search_url, "Открыть поисковую выдачу")},
    )


def _write_methodology(document, segment: str, tolerance: int) -> None:
    document.add_heading("3. Методика (кратко)", level=1)
    text = (
        f"Аналоги отбирались по сегменту «{segment}» и площади в пределах "
        f"±{tolerance} % от площади объекта. "
        "По умолчанию строки отсортированы так: сначала аналоги на той же "
        "улице, затем по близости площади и по возрастанию цены за м². "
        "В расчёт включены только отмеченные аналоги. "
        "В Excel-расчёте к цене за м² применяются корректировки «на торг» "
        "и «на площадь», веса по умолчанию равны 1/N. "
        "Средневзвешенная цена за м² определяется делением суммарного "
        "вклада на сумму весов. "
        "Ориентир стоимости — средневзвешенная цена за м², умноженная "
        "на площадь объекта; результат округляется до 10 000 ₽. "
        "В справке приведён расчёт при нулевых корректировках и равных "
        "весах; итоговое суждение о стоимости формирует оценщик."
    )
    paragraph = document.add_paragraph(text)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)


def _write_analogues(
    document,
    selected_offers: Sequence["Offer"],
    result: "SearchResult",
) -> None:
    document.add_page_break()
    document.add_heading("4. Аналоги", level=1)

    for index, offer in enumerate(selected_offers, start=1):
        heading = document.add_heading(f"Аналог {index}", level=2)
        heading.paragraph_format.keep_with_next = True
        rows = [
            ("Цена", _format_money(offer.price)),
            ("Площадь", _format_area(offer.area)),
            ("Цена за м²", _format_price_per_m2(offer.price_per_m2)),
            ("Этаж", offer.floor or "—"),
            ("Адрес", offer.address),
            ("Ссылка", None),
            ("Дата обращения", _format_datetime(result.fetched_at)),
            ("В расчёте", "да"),
        ]
        _add_info_table(
            document,
            rows,
            links={5: (offer.url, "Открыть объявление")},
        )

        _add_photos(document, offer.images)

        paragraph = document.add_paragraph()
        label = paragraph.add_run("Текст объявления: ")
        label.bold = True
        paragraph.add_run(_truncate(offer.description))
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        link_paragraph = document.add_paragraph()
        link_paragraph.add_run("Ссылка: ")
        _add_hyperlink(
            link_paragraph,
            offer.url,
            "Открыть объявление",
        )


def _write_result(
    document,
    selected_offers: Sequence["Offer"],
    card: "ObjectCard",
) -> None:
    document.add_page_break()
    document.add_heading("5. Результат расчёта", level=1)

    count = len(selected_offers)
    average = sum(offer.price_per_m2 for offer in selected_offers) / count
    area = card.area or 0
    estimate = average * area
    rounded = int(estimate / 10_000 + 0.5) * 10_000

    rows = [
        ("Средняя цена за м²", _format_price_per_m2(average)),
        ("Средневзвешенная цена за м²", _format_price_per_m2(average)),
        ("Ориентир стоимости", _format_money(estimate)),
        ("Округлённый ориентир", _format_money(rounded)),
    ]
    _add_info_table(document, rows)

    note = document.add_paragraph(
        "Расчёт приведён при нулевых корректировках и равных весах."
    )
    note.runs[0].italic = True


def _write_disclaimer(document) -> None:
    document.add_heading("6. Оговорка", level=1)
    text = (
        "Настоящая справка подготовлена для внутреннего использования "
        "оценщиком как вспомогательный материал. Она не является отчётом "
        "об оценке недвижимости в смысле Федерального закона от 29.07.1998 "
        "№ 135-ФЗ «Об оценочной деятельности в Российской Федерации». "
        "Итоговое суждение о стоимости объекта формирует оценщик."
    )
    paragraph = document.add_paragraph(text)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)


def _prevent_row_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = OxmlElement("w:cantSplit")
    tr_pr.append(cant_split)


def _add_info_table(
    document,
    rows: Sequence[tuple[str, object]],
    links: dict[int, tuple[str, str]] | None = None,
    label_width=Cm(4.2),
    value_width=Cm(12.4),
):
    links = links or {}
    table = document.add_table(rows=len(rows), cols=2)
    table.style = "Table Grid"
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for row_index, (label, value) in enumerate(rows):
        row = table.rows[row_index]
        _prevent_row_split(row)
        for column_index, (text, bold) in enumerate(
            ((label, True), (value, False))
        ):
            cell = row.cells[column_index]
            cell.width = label_width if column_index == 0 else value_width
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(0)

            if column_index == 1 and row_index in links:
                url, link_text = links[row_index]
                _add_hyperlink(paragraph, url, link_text)
            else:
                run = paragraph.add_run(
                    str(text) if text not in (None, "") else "—"
                )
                run.font.name = "Times New Roman"
                run.font.size = Pt(11)
                if bold:
                    run.bold = True

    for column, width in zip(table.columns, (label_width, value_width)):
        column.width = width

    document.add_paragraph()
    return table


def _add_photos(document, image_urls: Sequence[str]) -> None:
    downloaded = []
    for url in list(image_urls)[:3]:
        downloaded.append(_download_image(url))

    images = downloaded if any(downloaded) else [None]

    count = len(images)
    if count >= 3:
        image_width = Cm(5.2)
        cell_width = Cm(5.4)
    else:
        image_width = Cm(8.0)
        cell_width = Cm(8.2)

    table = document.add_table(rows=1, cols=count)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _prevent_row_split(table.rows[0])
    for column in table.columns:
        column.width = cell_width

    for index, data in enumerate(images):
        cell = table.cell(0, index)
        cell.width = cell_width
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_after = Pt(0)

        if not _insert_photo(paragraph, data, image_width):
            caption = cell.add_paragraph("Фото недоступно")
            caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
            caption.paragraph_format.space_after = Pt(0)
            for run in caption.runs:
                run.italic = True
                run.font.size = Pt(8)

    document.add_paragraph()


def _insert_photo(paragraph, data: bytes | None, width) -> bool:
    if data:
        try:
            paragraph.add_run().add_picture(io.BytesIO(data), width=width)
            return True
        except Exception:
            logger.warning("Не удалось вставить фото в Word", exc_info=True)

    try:
        if PHOTO_PLACEHOLDER.is_file():
            paragraph.add_run().add_picture(
                str(PHOTO_PLACEHOLDER),
                width=width,
            )
    except Exception:
        logger.warning("Не удалось вставить заглушку фото", exc_info=True)
    return False


def _download_image(url: str) -> bytes | None:
    if not url:
        return None
    try:
        response = requests.get(
            url,
            headers=_PHOTO_HEADERS,
            timeout=20,
        )
    except requests.RequestException as exc:
        logger.warning("Фото не скачалось (%s): %s", url, exc)
        return None

    if response.status_code != 200:
        logger.warning("Фото %s: HTTP %s", url, response.status_code)
        return None

    data = response.content
    if not (
        data.startswith(b"\xff\xd8")
        or data.startswith(b"\x89PNG\r\n\x1a\n")
    ):
        logger.warning("Фото %s: неподдерживаемый формат", url)
        return None
    return data


def _add_hyperlink(paragraph, url: str, text: str) -> None:
    if not url:
        return
    part = paragraph.part
    relationship_id = part.relate_to(
        url,
        RT.HYPERLINK,
        is_external=True,
    )

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relationship_id)

    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")

    rfonts = OxmlElement("w:rFonts")
    for attribute in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attribute), "Times New Roman")
    rpr.append(rfonts)

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rpr.append(color)

    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "22")
    rpr.append(size)

    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    rpr.append(underline)

    run.append(rpr)

    text_element = OxmlElement("w:t")
    text_element.text = text
    text_element.set(qn("xml:space"), "preserve")
    run.append(text_element)

    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def _format_money(value) -> str:
    if value is None:
        return "—"
    text = f"{value:,.2f}".replace(",", "\u00a0").replace(".", ",")
    if text.endswith(",00"):
        text = text[:-3]
    return f"{text} ₽"


def _format_area(value) -> str:
    if value is None:
        return "—"
    return f"{value:.1f}".replace(".", ",") + " м²"


def _format_price_per_m2(value) -> str:
    if value is None:
        return "—"
    return f"{round(value):,}".replace(",", "\u00a0") + " ₽/м²"


def _format_datetime(value: datetime | None) -> str:
    if value is None:
        return "—"
    return value.strftime("%d.%m.%Y %H:%M")


def _truncate(text: str | None, limit: int = 1500) -> str:
    value = (text or "").strip()
    if not value:
        return "Текст объявления не указан."
    if len(value) <= limit:
        return value
    return value[: limit - 1].rstrip() + "…"
