"""Помощник оценщика — точка входа Streamlit.

Шаг 1: карточка объекта недвижимости по кадастровому номеру
и понятные сообщения об ошибках.
Шаг 2: сегмент объекта и подбор аналогов с Яндекс.Недвижимости.
Шаг 3: допуск площади, отбор аналогов и сводка.
Шаг 4: карта объекта и аналогов на Leaflet.
Шаг 5: выгрузка книги Excel.
Шаг 6: справка Word с фотографиями.
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, replace
from datetime import datetime
from html import escape
from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components

from core import (
    book_check,
    cadastral,
    errors,
    exports,
    features,
    map as map_view,
    selection,
    yandex,
)
from core.rosreestr import ObjectCard, RosreestrError, fetch_object_card

BASE_DIR = Path(__file__).resolve().parent
LOG_PATH = BASE_DIR / "appraiser.log"

NBSP = "\u00a0"


def _configure_logging() -> logging.Logger:
    """Писать технические подробности в appraiser.log рядом с программой."""
    logger = logging.getLogger("appraiser")
    logger.setLevel(logging.INFO)
    if not any(isinstance(item, logging.FileHandler) for item in logger.handlers):
        handler = logging.FileHandler(LOG_PATH, encoding="utf-8")
        handler.setFormatter(
            logging.Formatter("%(asctime)s %(levelname)s %(message)s")
        )
        logger.addHandler(handler)
    return logger


logger = _configure_logging()


def format_money(value: float | None) -> str:
    """Деньги: разряды через неразрывный пробел, знак ₽, копейки по наличию."""
    if value is None:
        return "—"
    text = f"{value:,.2f}".replace(",", NBSP).replace(".", ",")
    if text.endswith(",00"):
        text = text[:-3]
    return f"{text} ₽"


def format_area(value: float | None) -> str:
    """Площадь: один знак после запятой, м²."""
    if value is None:
        return "—"
    return f"{value:.1f}".replace(".", ",") + " м²"


def format_price_per_m2(value: float | None) -> str:
    """Цена за м²: целое число рублей."""
    if value is None:
        return "—"
    return f"{round(value):,}".replace(",", NBSP) + " ₽/м²"


def format_rate_per_m2_month(value: float | None) -> str:
    """Ставка аренды за м²: целое число рублей в месяц."""
    if value is None:
        return "—"
    return f"{round(value):,}".replace(",", NBSP) + " ₽/м² в месяц"


def format_datetime(value: datetime) -> str:
    """Дата и время: ДД.ММ.ГГГГ ЧЧ:ММ."""
    return value.strftime("%d.%m.%Y %H:%M")


def format_purpose(card: ObjectCard) -> str:
    """Назначение и тип объекта одной строкой."""
    parts = [part for part in (card.purpose, card.object_type) if part]
    return " / ".join(parts) if parts else "—"


def render_card(card: ObjectCard) -> None:
    """Карточка объекта на экране."""
    with st.container(border=True):
        st.subheader("Карточка объекта")
        st.markdown(f"**Адрес:** {card.address or '—'}")

        left, right = st.columns(2)
        with left:
            st.markdown(f"**Площадь:** {format_area(card.area)}")
            st.markdown(f"**Назначение:** {format_purpose(card)}")
        with right:
            st.markdown(f"**Кадастровая стоимость:** {format_money(card.cost_value)}")
            st.markdown(f"**Кадастровый номер:** {card.cad_number}")

        st.caption(
            f"Источник: НСПД, получено {format_datetime(card.fetched_at)}"
        )

        if card.area is None:
            st.warning(errors.NO_AREA)


def render_summary(summary: selection.Summary) -> None:
    """Сводка под таблицей: отмечено, средняя цена, ориентир."""
    first, second, third = st.columns(3)

    with first:
        count_value = (
            f"{summary.selected_count} из {summary.visible_count}"
            if summary.selected_count
            else "—"
        )
        st.metric("Отмечено", count_value)

    with second:
        average_value = (
            format_price_per_m2(summary.average_price_per_m2)
            if summary.average_price_per_m2 is not None
            else "—"
        )
        st.metric("Средняя цена за м²", average_value)

    with third:
        estimate_value = (
            format_money(summary.rounded_estimate)
            if summary.rounded_estimate is not None
            else "—"
        )
        st.metric("Ориентир стоимости", estimate_value)
        if summary.estimate is not None:
            st.caption(f"Без округления: {format_money(summary.estimate)}")

    if summary.selected_count == 0:
        st.warning(errors.NO_SELECTED)
    elif summary.selected_count <= 2:
        st.warning(errors.few_analogues(summary.selected_count))


def _offer_note(offer: yandex.Offer, same_street_urls: set[str]) -> str:
    """Пометки в таблице: та же улица, нет координат."""
    notes = []
    if offer.url in same_street_urls:
        notes.append("Та же улица")
    if offer.latitude is None or offer.longitude is None:
        notes.append("нет координат")
    return "; ".join(notes)


def _object_map_label(card: ObjectCard) -> str:
    """Подпись объекта на карте; цена за м² — кадастровая.

    Красный цвет и подсказка отличают объект от аналогов, поэтому
    слово «Объект» в подписи не нужно: она остаётся компактной.
    """
    price = card.cost_index
    if price is None and card.cost_value and card.area:
        price = card.cost_value / card.area

    if price:
        return escape(format_price_per_m2(price))
    return "<b>Объект</b>"


def _object_popup(card: ObjectCard) -> str:
    price = card.cost_index
    if price is None and card.cost_value and card.area:
        price = card.cost_value / card.area

    lines = [
        "<b>Объект оценки</b>",
        escape(card.address or "—"),
        f"Площадь: {escape(format_area(card.area))}",
        f"Кадастровая стоимость: {escape(format_money(card.cost_value))}",
    ]
    if price:
        lines.append(
            f"Кадастровая цена за м²: "
            f"{escape(format_price_per_m2(price))}"
        )
    lines.append(f"Кадастровый номер: {escape(card.cad_number)}")
    return "<div class='popup'>" + "<br>".join(lines) + "</div>"


def _offer_popup(offer: yandex.Offer) -> str:
    url = escape(offer.url, quote=True)
    lines = [
        f"<b>{escape(format_money(offer.price))}</b> · "
        f"{escape(format_area(offer.area))}",
        escape(format_price_per_m2(offer.price_per_m2)),
        f"Этаж: {escape(offer.floor)}",
        escape(offer.address),
        (
            f"<a href='{url}' target='_blank' "
            "rel='noopener noreferrer'>Открыть объявление</a>"
        ),
    ]
    return "<div class='popup'>" + "<br>".join(lines) + "</div>"


def _render_full_texts(
    card: ObjectCard,
    segment: str,
    result: yandex.SearchResult,
    selected_offers: list[yandex.Offer],
    results: dict,
    cache_key: str,
) -> None:
    """Кнопка «Подгрузить полные тексты» для отмеченных аналогов.

    Доработка 8. В выдаче описание обрезано до ~250 символов, поэтому
    характеристики берутся из полного текста страницы объявления.
    """
    key = f"full_texts_{card.cad_number}_{segment}"
    texts = st.session_state.get(key)
    if not isinstance(texts, dict):
        texts = {}
        st.session_state[key] = texts

    short = [offer for offer in selected_offers if offer.url not in texts]
    if not short:
        if texts:
            st.caption(f"Полные тексты загружены: {len(texts)}.")
        return

    if st.button(
        f"Подгрузить полные тексты ({len(short)})",
        key=f"full_texts_button_{card.cad_number}_{segment}",
        help=(
            "Открывает страницу каждого отмеченного объявления и забирает "
            "полный текст. Около двух секунд на объявление."
        ),
    ):
        with st.spinner("Загружаю полные тексты объявлений…"):
            loaded = yandex.fetch_full_descriptions(short)
        if not loaded:
            st.info(
                "Полные тексты получить не удалось — останутся короткие "
                "описания из выдачи."
            )
            return
        texts.update(loaded)
        results[cache_key] = replace(
            result,
            offers=tuple(
                replace(
                    offer,
                    description=texts.get(offer.url, offer.description),
                )
                for offer in result.offers
            ),
        )
        st.rerun()

    st.caption(
        "Описания в выдаче обрезаны; кнопка загружает полный текст "
        "со страницы объявления — он идёт в «Описания» и в Word."
    )


def render_map(
    card: ObjectCard,
    offers: list[yandex.Offer],
    selected_map: dict[str, bool],
) -> None:
    """Карта объекта и видимых аналогов."""
    st.subheader("Карта")

    markers: list[map_view.MapMarker] = []

    if card.coordinates:
        lat, lon = map_view.epsg3857_to_wgs84(*card.coordinates)
        markers.append(
            map_view.MapMarker(
                lat,
                lon,
                _object_map_label(card),
                _object_popup(card),
                "object",
            )
        )

    without_coords = 0
    for offer in offers:
        if offer.latitude is None or offer.longitude is None:
            without_coords += 1
            continue

        kind = (
            "selected"
            if selected_map.get(offer.url, True)
            else "unselected"
        )
        markers.append(
            map_view.MapMarker(
                offer.latitude,
                offer.longitude,
                escape(format_price_per_m2(offer.price_per_m2)),
                _offer_popup(offer),
                kind,
            )
        )

    if not markers:
        st.info("Нет координат для карты.")
        return

    components.html(
        map_view.build_map_html(markers),
        height=620,
        scrolling=False,
    )
    st.caption(
        "Красный — объект оценки (кадастровая цена за м²), "
        "синий — аналоги в расчёте, серый — снятые с расчёта."
    )
    if not card.coordinates:
        st.caption(
            "В карточке объекта нет координат — показаны только аналоги."
        )
    if without_coords:
        st.caption(
            f"Аналогов без координат: {without_coords} — "
            "на карту не нанесены."
        )


def _expected_for_check(
    card: ObjectCard,
    selected_offers: list[yandex.Offer],
    rent_offers: list[yandex.RentOffer],
    manual_rate: float | None,
) -> dict[str, float]:
    """Что должна показать свежесобранная книга: числа для автопроверки.

    Считаем по данным Python независимо от формул Excel — если разойдутся,
    значит формула книги врёт.
    """
    expected: dict[str, float] = {}

    count = len(selected_offers)
    if count:
        average = sum(offer.price_per_m2 for offer in selected_offers) / count
        expected["средневзвешенная цена"] = average
        expected["ориентир стоимости"] = average * (card.area or 0)
        expected["сумма весов аналогов"] = 1.0

    rates = [offer.rate_per_m2_month for offer in rent_offers]
    if not rates and manual_rate:
        rates = [manual_rate]
    if rates:
        rate = sum(rates) / len(rates)
        expected["средняя ставка аренды"] = rate

        gross = rate * 12 * (card.area or 0)
        expected["ПВД"] = gross
        # Пустые проценты недозагрузки и расходов дают ЧОД = ПВД.
        expected["ЧОД"] = gross

        from core import extraction

        found = extraction.extract(selected_offers, rent_offers)
        if found.median_yield:
            expected["медиана доходности"] = found.median_yield
            # Своя ставка не введена, ЧОД/ПВД = 1 → ставка равна медиане.
            expected["ставка капитализации"] = found.median_yield
            expected["стоимость доходного подхода"] = (
                gross / found.median_yield
            )

    expected["сумма весов подходов"] = 0.0
    return expected


def render_excel_export(
    card: ObjectCard,
    segment: str,
    result: yandex.SearchResult,
    visible_offers: list[yandex.Offer],
    selected_offers: list[yandex.Offer],
    selected_map: dict[str, bool],
    tolerance: int,
    rent: "RentView | None" = None,
) -> None:
    """Кнопка выгрузки книги Excel."""
    st.divider()
    st.subheader("Выгрузка Excel")
    filename = exports.excel_filename(card.cad_number, datetime.now())

    if not selected_offers:
        st.info("Выгрузка недоступна: не отмечено ни одного аналога.")
        st.download_button(
            "Скачать Excel",
            data=b"",
            file_name=filename,
            mime=exports.XLSX_MIME,
            disabled=True,
            key=f"excel_{card.cad_number}_{segment}",
        )
        return

    try:
        data = exports.build_excel(
            card=card,
            segment=segment,
            result=result,
            all_offers=result.offers,
            visible_offers=visible_offers,
            selected_offers=selected_offers,
            selected_map=selected_map,
            tolerance=tolerance,
            rent=rent.result if rent else None,
            rent_offers=rent.selected if rent else (),
            rent_manual_rate=rent.manual_rate if rent else None,
        )
    except Exception:
        logger.exception("Не удалось собрать книгу Excel")
        st.error(errors.UNEXPECTED)
        return

    st.download_button(
        "Скачать Excel",
        data=data,
        file_name=filename,
        mime=exports.XLSX_MIME,
        key=f"excel_{card.cad_number}_{segment}",
    )

    check_key = f"book_check_{card.cad_number}_{segment}"
    if st.button(
        "Проверить формулы книги",
        key=f"check_{card.cad_number}_{segment}",
        help=(
            "Пересчитает книгу в LibreOffice и сверит числа с расчётом "
            "программы. Занимает 10–20 секунд."
        ),
    ):
        with st.spinner("Пересчитываю книгу в LibreOffice…"):
            estimated = _expected_for_check(
                card,
                selected_offers,
                list(rent.selected) if rent else [],
                rent.manual_rate if rent else None,
            )
            outcome = book_check.check(data, estimated)
        st.session_state[check_key] = outcome

    stored = st.session_state.get(check_key)
    if stored is not None:
        if stored.ok:
            st.success(f"Формулы сходятся с расчётом. {stored.note}")
        elif stored.problems:
            st.error(
                "Расхождения в книге:\n- " + "\n- ".join(stored.problems)
            )
        else:
            st.info(stored.note)

    st.caption(
        "Лист «Аналоги» — все найденные объявления, «Описания» — тексты "
        "объявлений и признаки из них, «Сравнительный подход» — "
        "расчёт по аналогам, «Аренда» — объявления об аренде и средняя "
        "ставка, «Ставка капитализации» — экстракция по парам «продажа — "
        "аренда», «Доходный подход» — расчёт капитализацией, "
        "«Согласование» — веса подходов и итоговая стоимость. "
        "Торг вводится одной жёлтой ячейкой D8 на листе «Сравнительный "
        "подход», веса подходов — на листе «Согласование»."
    )


def render_word_export(
    card: ObjectCard,
    segment: str,
    segment_source: str,
    result: yandex.SearchResult,
    selected_offers: list[yandex.Offer],
    tolerance: int,
) -> None:
    """Подготовка и скачивание справки Word."""
    st.divider()
    st.subheader("Выгрузка Word")

    if not selected_offers:
        st.info("Выгрузка недоступна: не отмечено ни одного аналога.")
        st.download_button(
            "Скачать Word",
            data=b"",
            file_name=exports.word_filename(card.cad_number, datetime.now()),
            mime=exports.DOCX_MIME,
            disabled=True,
            key=f"word_{card.cad_number}_{segment}",
        )
        return

    word_key = "|".join(
        (
            card.cad_number,
            segment,
            str(tolerance),
            result.fetched_at.isoformat(),
            ",".join(offer.url for offer in selected_offers),
        )
    )
    prepared = st.session_state.get("word_prepared")
    if isinstance(prepared, dict) and prepared.get("key") == word_key:
        data = prepared.get("data")
    elif st.button(
        "Подготовить Word",
        key=f"prepare_word_{card.cad_number}_{segment}",
        help=(
            "Соберёт справку с фотографиями; это может занять "
            "несколько секунд."
        ),
    ):
        with st.spinner("Готовлю справку Word…"):
            try:
                data = exports.build_word(
                    card=card,
                    segment=segment,
                    segment_source=segment_source,
                    result=result,
                    all_offers=result.offers,
                    selected_offers=selected_offers,
                    tolerance=tolerance,
                )
            except Exception:
                logger.exception("Не удалось собрать справку Word")
                st.error(errors.UNEXPECTED)
                return
        st.session_state["word_prepared"] = {
            "key": word_key,
            "data": data,
        }
    else:
        st.caption(
            "Справка с фотографиями собирается по кнопке: сначала "
            "«Подготовить Word», затем «Скачать Word»."
        )
        return

    st.download_button(
        "Скачать Word",
        data=data,
        file_name=exports.word_filename(card.cad_number, datetime.now()),
        mime=exports.DOCX_MIME,
        key=f"word_{card.cad_number}_{segment}",
    )
    st.caption(
        "Справка — внутренний рабочий документ, не отчёт по 135-ФЗ."
    )


@dataclass(frozen=True)
class RentView:
    """Что блок аренды отдаёт в выгрузку Excel."""

    result: yandex.RentResult | None = None
    selected: tuple[yandex.RentOffer, ...] = ()
    manual_rate: float | None = None


def _render_manual_rent(card: ObjectCard, segment: str) -> RentView:
    """Поле ручного ввода ставки, когда объявления получить не удалось."""
    st.markdown("**Ставка аренды вводится вручную**")
    rate = st.number_input(
        "Ставка аренды, ₽ за м² в месяц",
        min_value=0.0,
        value=None,
        step=10.0,
        format="%.2f",
        key=f"rent_manual_{card.cad_number}_{segment}",
        help=(
            "Введите рыночную ставку аренды за квадратный метр в месяц. "
            "Она попадёт на лист «Аренда» с пометкой «введена вручную»."
        ),
    )

    manual = float(rate) if rate else None
    if manual:
        st.metric(
            "Средняя ставка за м² в месяц",
            format_rate_per_m2_month(manual),
        )
        st.caption("Ставка введена вручную.")
    return RentView(manual_rate=manual)


def render_rent(card: ObjectCard, segment: str, city: str) -> RentView:
    """Второй подбор: объявления об аренде для доходного подхода."""
    st.divider()
    st.subheader("Аренда для доходного подхода")
    st.caption(
        "Второй подбор: объявления об аренде того же сегмента и той же "
        f"площади, что у продажи (допуск ±{yandex.DEFAULT_TOLERANCE} %)."
    )

    tolerance = yandex.DEFAULT_TOLERANCE
    cache_key = f"{card.cad_number}|{segment}|{tolerance}"

    results = st.session_state.get("rent_results")
    if not isinstance(results, dict):
        results = {}
        st.session_state["rent_results"] = results

    errors_by_key = st.session_state.get("rent_errors")
    if not isinstance(errors_by_key, dict):
        errors_by_key = {}
        st.session_state["rent_errors"] = errors_by_key

    result = results.get(cache_key)
    if result is None:
        message = errors_by_key.get(cache_key)
        if message is None:
            with st.spinner("Загружаю объявления об аренде…"):
                try:
                    result = yandex.fetch_rents(
                        cad_number=card.cad_number,
                        segment=segment,
                        area=card.area,
                        city=city,
                        tolerance=tolerance,
                    )
                except yandex.YandexError as exc:
                    errors_by_key[cache_key] = str(exc)
                    message = str(exc)
                except Exception:
                    logger.exception("Непредвиденная ошибка подбора аренды")
                    errors_by_key[cache_key] = errors.UNEXPECTED
                    message = errors.UNEXPECTED
                else:
                    results[cache_key] = result

        if result is None:
            st.warning(message or errors.UNEXPECTED)
            if st.button("Повторить", key=f"retry_rent_{cache_key}"):
                errors_by_key.pop(cache_key, None)
                st.rerun()
            return _render_manual_rent(card, segment)

    if not result.offers:
        st.warning(
            errors.RENT_PRICE_UNCLEAR
            if result.skipped_unclear
            else errors.RENT_NOT_FOUND
        )
        if result.skipped_unclear:
            st.caption(
                f"Объявлений с непонятной ценой: {result.skipped_unclear}."
            )
        if st.button("Повторить", key=f"retry_rent_empty_{cache_key}"):
            results.pop(cache_key, None)
            st.rerun()
        return _render_manual_rent(card, segment)

    st.caption(
        f"Собрано в диапазоне: {format_area(result.area_min)} – "
        f"{format_area(result.area_max)} (допуск ±{result.tolerance} %)."
    )
    st.link_button("Открыть поисковую выдачу по аренде", result.search_url)
    st.caption(f"Собрано объявлений об аренде: {len(result.offers)}")

    ordered = selection.sort_rent_offers(result.offers, card.address, card.area)

    selection_key = f"rent_selection_{card.cad_number}_{segment}"
    selected_map = st.session_state.get(selection_key)
    if not isinstance(selected_map, dict):
        selected_map = {}
        st.session_state[selection_key] = selected_map
    for offer in result.offers:
        selected_map.setdefault(offer.url, True)

    rows = [
        {
            "В расчёт": selected_map.get(offer.url, True),
            "№": number,
            "Ставка, ₽/мес": format_money(offer.price_per_month),
            "Площадь": format_area(offer.area),
            "Ставка за м² в месяц": format_rate_per_m2_month(
                offer.rate_per_m2_month
            ),
            "Этаж": offer.floor,
            "Адрес": offer.address,
            "Ссылка": offer.url,
        }
        for number, offer in enumerate(ordered, start=1)
    ]

    edited = st.data_editor(
        rows,
        hide_index=True,
        key=f"rent_editor_{card.cad_number}_{segment}",
        column_config={
            "В расчёт": st.column_config.CheckboxColumn(
                "В расчёт", default=True
            ),
            "Ссылка": st.column_config.LinkColumn(
                "Ссылка", display_text="Открыть"
            ),
        },
        disabled=[
            name for name in rows[0] if name not in ("В расчёт", "Ссылка")
        ],
    )

    records = (
        edited.to_dict("records")
        if hasattr(edited, "to_dict")
        else list(edited)
    )
    for record in records:
        url = record.get("Ссылка")
        if not isinstance(url, str) or url not in selected_map:
            continue
        value = record.get("В расчёт")
        if isinstance(value, str):
            selected_map[url] = value.strip().casefold() in ("true", "1", "да")
        else:
            selected_map[url] = bool(value)

    selected = [offer for offer in ordered if selected_map.get(offer.url, True)]
    summary = selection.summarize_rents(selected, len(ordered))

    first, second = st.columns(2)
    with first:
        count_value = (
            f"{summary.selected_count} из {summary.visible_count}"
            if summary.selected_count
            else "—"
        )
        st.metric("Отмечено объявлений об аренде", count_value)
    with second:
        st.metric(
            "Средняя ставка за м² в месяц",
            format_rate_per_m2_month(summary.average_rate_per_m2_month),
        )

    if summary.selected_count == 0:
        st.warning(errors.RENT_NO_SELECTED)
    elif summary.selected_count <= 2:
        st.warning(errors.few_rents(summary.selected_count))

    return RentView(result=result, selected=tuple(selected))


def render_analogues(card: ObjectCard) -> None:
    """Сегмент, подбор аналогов и таблица объявлений."""
    if card.area is None:
        return

    st.divider()
    st.subheader("Аналоги")

    auto_segment = yandex.detect_segment(card)
    options = list(yandex.SEGMENTS)
    index = options.index(auto_segment) if auto_segment in options else None

    segment = st.radio(
        "Сегмент",
        options,
        index=index,
        horizontal=True,
        key=f"segment_{card.cad_number}",
    )

    if segment is None:
        st.warning(errors.segment_undefined(card.purpose))
        return

    if segment == auto_segment:
        st.caption("Сегмент определён автоматически.")
    else:
        st.caption("Сегмент выбран вручную.")
    segment_source = (
        "определён автоматически"
        if segment == auto_segment
        else "выбран вручную"
    )

    city = yandex.city_slug(yandex.city_from_address(card.address))
    if city is None:
        manual_city = st.text_input(
            "Город",
            key=f"manual_city_{card.cad_number}",
            placeholder="Например: Самара",
        )
        city = yandex.city_slug(manual_city)
        if city is None:
            st.warning(errors.CITY_NOT_DETECTED)
            return

    fetch_tolerance = yandex.DEFAULT_TOLERANCE
    cache_key = f"{card.cad_number}|{segment}|{fetch_tolerance}"

    results = st.session_state.get("yandex_results")
    if results is None:
        results = {}
        st.session_state["yandex_results"] = results

    errors_by_key = st.session_state.get("yandex_errors")
    if errors_by_key is None:
        errors_by_key = {}
        st.session_state["yandex_errors"] = errors_by_key

    if cache_key in results:
        result = results[cache_key]
    elif cache_key in errors_by_key:
        st.error(errors_by_key[cache_key])
        if st.button("Повторить", key=f"retry_{cache_key}"):
            errors_by_key.pop(cache_key, None)
            st.rerun()
        return
    else:
        with st.spinner("Загружаю объявления с Яндекс.Недвижимости…"):
            try:
                result = yandex.fetch_offers(
                    cad_number=card.cad_number,
                    segment=segment,
                    area=card.area,
                    city=city,
                    tolerance=fetch_tolerance,
                )
            except yandex.YandexError as exc:
                errors_by_key[cache_key] = str(exc)
                st.error(str(exc))
                if st.button("Повторить", key=f"retry_{cache_key}"):
                    errors_by_key.pop(cache_key, None)
                    st.rerun()
                return
            except Exception:
                logger.exception("Непредвиденная ошибка подбора аналогов")
                errors_by_key[cache_key] = errors.UNEXPECTED
                st.error(errors.UNEXPECTED)
                if st.button("Повторить", key=f"retry_{cache_key}"):
                    errors_by_key.pop(cache_key, None)
                    st.rerun()
                return
        results[cache_key] = result

    st.caption(
        f"Собрано в диапазоне: {format_area(result.area_min)} – "
        f"{format_area(result.area_max)} (допуск ±{result.tolerance} %)."
    )
    st.link_button("Открыть поисковую выдачу", result.search_url)

    if not result.offers:
        st.warning(errors.no_analogues(result.tolerance))
        return

    st.caption(f"Собрано объявлений: {len(result.offers)}")
    if result.excluded_counts:
        reasons = ", ".join(
            f"{reason} — {count}" for reason, count in result.excluded_counts
        )
        st.caption(
            f"Отсеяно при отборе: {len(result.excluded)} ({reasons}). "
            "Причины записаны в appraiser.log."
        )

    tolerance = st.slider(
        "Допуск по площади, %",
        min_value=selection.MIN_TOLERANCE,
        max_value=selection.MAX_TOLERANCE,
        value=selection.DEFAULT_TOLERANCE,
        step=1,
        key=f"tolerance_{card.cad_number}_{segment}",
        help=(
            "Фильтр по площади применяется сразу. Сбор выполнялся "
            "в диапазоне ±20 %."
        ),
    )

    sort_option = st.selectbox(
        "Сортировка",
        selection.SORT_OPTIONS,
        key=f"sort_{card.cad_number}_{segment}",
        help=(
            "По умолчанию: сначала аналоги на той же улице, затем "
            "по близости площади и цене за м²."
        ),
    )

    visible = selection.filter_offers(result.offers, card.area, tolerance)
    if not visible:
        st.warning(errors.no_analogues(tolerance))
        return

    selection_key = f"selection_{card.cad_number}_{segment}"
    selected_map = st.session_state.get(selection_key)
    if not isinstance(selected_map, dict):
        selected_map = {}
        st.session_state[selection_key] = selected_map
    for offer in result.offers:
        selected_map.setdefault(offer.url, True)

    ordered = selection.sort_offers(
        visible, card.address, card.area, sort_option
    )
    same_street_urls = {
        offer.url
        for offer in ordered
        if selection.same_street(offer.address, card.address)
    }

    rows = [
        {
            "В расчёт": selected_map.get(offer.url, True),
            "№": number,
            "Цена": format_money(offer.price),
            "Площадь": format_area(offer.area),
            "Цена за м²": format_price_per_m2(offer.price_per_m2),
            "Этаж": offer.floor,
            "Адрес": offer.address,
            "Особенности": features.summarize(
                features.extract_features(offer.description)
            ),
            "Метка": _offer_note(offer, same_street_urls),
            "Ссылка": offer.url,
        }
        for number, offer in enumerate(ordered, start=1)
    ]

    editor_key = (
        f"editor_{card.cad_number}_{segment}_{tolerance}_{sort_option}"
    )
    view_key = f"editor_view_{card.cad_number}_{segment}"
    current_view = (
        f"{tolerance}|{sort_option}|{result.fetched_at.isoformat()}"
    )
    if st.session_state.get(view_key) != current_view:
        # При смене допуска, сортировки или выборки старые правки
        # редактора к другим строкам не должны перекрывать отметки.
        st.session_state.pop(editor_key, None)
        st.session_state[view_key] = current_view

    edited = st.data_editor(
        rows,
        hide_index=True,
        key=editor_key,
        column_config={
            "В расчёт": st.column_config.CheckboxColumn(
                "В расчёт", default=True
            ),
            "Метка": st.column_config.TextColumn("Метка"),
            "Ссылка": st.column_config.LinkColumn(
                "Ссылка", display_text="Открыть"
            ),
        },
        disabled=[
            name for name in rows[0] if name not in ("В расчёт", "Ссылка")
        ],
    )

    records = (
        edited.to_dict("records")
        if hasattr(edited, "to_dict")
        else list(edited)
    )
    for record in records:
        url = record.get("Ссылка")
        if not isinstance(url, str) or url not in selected_map:
            continue
        value = record.get("В расчёт")
        if isinstance(value, str):
            selected_map[url] = value.strip().casefold() in ("true", "1", "да")
        else:
            selected_map[url] = bool(value)

    selected_offers = [
        offer for offer in ordered if selected_map.get(offer.url, True)
    ]
    render_summary(selection.summarize(selected_offers, len(ordered), card.area))
    _render_full_texts(card, segment, result, selected_offers, results, cache_key)
    render_map(card, ordered, selected_map)
    rent_view = render_rent(card, segment, city)
    render_excel_export(
        card,
        segment,
        result,
        ordered,
        selected_offers,
        selected_map,
        tolerance,
        rent=rent_view,
    )
    render_word_export(
        card,
        segment,
        segment_source,
        result,
        selected_offers,
        tolerance,
    )


def _search(raw: str) -> None:
    """Нормализовать номер, получить карточку и запомнить результат."""
    st.session_state["error"] = None
    st.session_state["card"] = None
    st.session_state["recognized"] = None
    st.session_state["entered"] = raw
    # Новый поиск — новая выборка аналогов, новые попытки запросов
    # и сброс сегмента, допуска, сортировки и отметок.
    st.session_state["yandex_results"] = {}
    st.session_state["yandex_errors"] = {}
    st.session_state["rent_results"] = {}
    st.session_state["rent_errors"] = {}
    st.session_state.pop("word_prepared", None)
    for key in list(st.session_state.keys()):
        if key.startswith(
            (
                "segment_",
                "tolerance_",
                "sort_",
                "editor_",
                "selection_",
                "manual_city_",
                "rent_",
                "retry_rent_",
            )
        ):
            del st.session_state[key]

    try:
        number = cadastral.normalize_and_validate(raw)
        st.session_state["recognized"] = number

        card = fetch_object_card(number)
        st.session_state["card"] = card
        logger.info("Карточка получена: %s", number)
    except cadastral.CadastralNumberError as exc:
        st.session_state["error"] = str(exc)
        logger.info("Номер не принят: %r (%s)", raw, exc)
    except RosreestrError as exc:
        st.session_state["error"] = str(exc)
        logger.info("Карточка не получена: %r (%s)", raw, exc)
    except Exception:
        st.session_state["error"] = errors.UNEXPECTED
        logger.exception("Непредвиденная ошибка при поиске карточки")


def main() -> None:
    st.set_page_config(
        page_title="Помощник оценщика",
        page_icon="🏢",
        layout="wide",
    )
    st.title("Помощник оценщика")
    st.caption("Карточка объекта недвижимости и подбор аналогов")

    with st.form("search_form"):
        raw = st.text_input(
            "Кадастровый номер",
            placeholder="77:01:0001001:1234",
            help=(
                "Например: 77:01:0001001:1234. Пробелы, точки, "
                "дефисы и слэши допускаются."
            ),
        )
        submitted = st.form_submit_button("Найти", type="primary")

    if submitted:
        _search(raw)

    error = st.session_state.get("error")
    if error:
        st.error(error)

    card = st.session_state.get("card")
    if card is not None:
        recognized = st.session_state.get("recognized")
        entered = st.session_state.get("entered") or ""
        if recognized and entered.strip() != recognized:
            st.caption(f"Распознан номер: {recognized}")
        render_card(card)
        render_analogues(card)


try:
    main()
except Exception:
    logger.exception("Непредвиденная ошибка интерфейса")
    st.error(errors.UNEXPECTED)
