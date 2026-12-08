"""Отбор аналогов, сортировка и сводка.

Шаг 3. Чистая логика без Streamlit: фильтр по допуску площади,
нормализация улиц, сортировка и расчёт средней цены за м²
и ориентира стоимости.
"""

from __future__ import annotations

import re
import statistics
from dataclasses import dataclass
from typing import TYPE_CHECKING, Sequence

if TYPE_CHECKING:
    from core.yandex import Offer, RentOffer

DEFAULT_TOLERANCE = 20
MIN_TOLERANCE = 5
MAX_TOLERANCE = 50

SORT_OPTIONS = (
    "По умолчанию",
    "Цена: по возрастанию",
    "Цена: по убыванию",
    "Площадь: по возрастанию",
    "Площадь: по убыванию",
    "Цена за м²: по возрастанию",
    "Цена за м²: по убыванию",
)

#: Тип улицы перед названием: «ул. Учебная», «проспект Кирова».
_STREET_TYPE_PREFIX = re.compile(
    r"^\s*(?:ул\.?|улица|проспект|пр-т|пр-кт|просп\.?|шоссе|ш\.|"
    r"переулок|пер\.|проезд|пр-д|бульвар|б-р|набережная|наб\.|"
    r"площадь|пл\.|тупик|туп\.|аллея)\s+",
    re.IGNORECASE,
)

#: Тип улицы после названия: «Ташкентская улица», «6-я просека».
_STREET_TYPE_SUFFIX = re.compile(
    r"\s+(?:улица|проспект|шоссе|переулок|проезд|бульвар|набережная|"
    r"площадь|тупик|аллея|просека)\s*$",
    re.IGNORECASE,
)

#: Слова типа улицы, которые убираются при сравнении названий.
_STREET_TYPE_TOKENS = re.compile(
    r"\b(?:улица|ул|проспект|пр-т|пр-кт|просп|шоссе|ш|переулок|пер|"
    r"проезд|пр-д|бульвар|б-р|набережная|наб|площадь|пл|тупик|туп|"
    r"аллея|просека)\b\.?",
    re.IGNORECASE,
)

#: Компоненты адреса, которые не являются улицей.
_SKIP_COMPONENT_WORDS = (
    "область",
    "край",
    "республика",
    "федерация",
    "район",
    "город",
    "г.",
    "посёлок",
    "поселок",
    "пгт",
    "село",
    "деревня",
    "микрорайон",
    "мкр",
)


@dataclass(frozen=True)
class Summary:
    """Итоги отбора."""

    selected_count: int
    visible_count: int
    average_price_per_m2: float | None
    estimate: float | None
    rounded_estimate: float | None


def street_component(address: str) -> str:
    """Выделить из адреса компонент с названием улицы."""
    parts = [part.strip() for part in (address or "").split(",") if part.strip()]

    for part in parts:
        if _STREET_TYPE_PREFIX.match(part) or _STREET_TYPE_SUFFIX.search(part):
            return part

    for part in parts:
        normalized = part.casefold()
        if any(word in normalized for word in _SKIP_COMPONENT_WORDS):
            continue
        return part

    return parts[0] if parts else ""


def normalize_street_name(value: str) -> str:
    """Название улицы без типа, регистра, лишних пробелов и пунктуации."""
    text = (value or "").casefold().replace("ё", "е")
    text = _STREET_TYPE_TOKENS.sub(" ", text)
    text = re.sub(r"[^a-zа-я0-9-]+", " ", text)
    return re.sub(r"\s+", " ", text).strip(" -")


def normalize_street(address: str) -> str:
    """Нормализованное название улицы из адреса."""
    return normalize_street_name(street_component(address))


def same_street(offer_address: str, object_address: str) -> bool:
    """Совпадает ли улица объявления с улицей объекта."""
    offer = normalize_street(offer_address)
    obj = normalize_street(object_address)
    return bool(offer and obj and offer == obj)


def area_deviation(area: float, object_area: float) -> float:
    """Отклонение площади объявления от площади объекта, проценты."""
    if not object_area or object_area <= 0:
        return float("inf")
    return abs(area - object_area) / object_area * 100


def filter_offers(
    offers: Sequence["Offer"],
    object_area: float,
    tolerance: int = DEFAULT_TOLERANCE,
) -> list["Offer"]:
    """Оставить объявления в пределах допуска площади."""
    return [
        offer
        for offer in offers
        if area_deviation(offer.area, object_area) <= tolerance + 1e-9
    ]


def sort_offers(
    offers: Sequence["Offer"],
    object_address: str,
    object_area: float,
    option: str = "По умолчанию",
) -> list["Offer"]:
    """Отсортировать аналоги.

    По умолчанию: сначала та же улица, затем близость площади,
    затем цена за м² по возрастанию.
    """
    items = list(offers)

    if option == "Цена: по возрастанию":
        return sorted(items, key=lambda offer: (offer.price, offer.url))
    if option == "Цена: по убыванию":
        return sorted(items, key=lambda offer: (offer.price, offer.url), reverse=True)
    if option == "Площадь: по возрастанию":
        return sorted(items, key=lambda offer: (offer.area, offer.url))
    if option == "Площадь: по убыванию":
        return sorted(items, key=lambda offer: (offer.area, offer.url), reverse=True)
    if option == "Цена за м²: по возрастанию":
        return sorted(items, key=lambda offer: (offer.price_per_m2, offer.url))
    if option == "Цена за м²: по убыванию":
        return sorted(
            items,
            key=lambda offer: (offer.price_per_m2, offer.url),
            reverse=True,
        )

    return sorted(
        items,
        key=lambda offer: (
            not same_street(offer.address, object_address),
            area_deviation(offer.area, object_area),
            offer.price_per_m2,
            offer.url,
        ),
    )


def summarize(
    selected_offers: Sequence["Offer"],
    visible_count: int,
    object_area: float,
) -> Summary:
    """Средняя цена за м² и ориентир стоимости по отмеченным аналогам."""
    selected_count = len(selected_offers)
    if selected_count == 0:
        return Summary(0, visible_count, None, None, None)

    average = sum(offer.price_per_m2 for offer in selected_offers) / selected_count

    if not object_area or object_area <= 0:
        return Summary(selected_count, visible_count, average, None, None)

    estimate = average * object_area
    # Округление до 10 000 ₽ вверх при ровно половине (как ROUND в Excel).
    rounded = int(estimate / 10_000 + 0.5) * 10_000
    return Summary(selected_count, visible_count, average, estimate, rounded)


# --- Шаг 8. Аренда для доходного подхода --------------------------------


@dataclass(frozen=True)
class RentSummary:
    """Итоги отбора объявлений об аренде."""

    selected_count: int
    visible_count: int
    average_rate_per_m2_month: float | None


def sort_rent_offers(
    offers: Sequence["RentOffer"],
    object_address: str,
    object_area: float,
) -> list["RentOffer"]:
    """Порядок аренды: та же улица, затем близость площади, затем ставка."""
    return sorted(
        offers,
        key=lambda offer: (
            not same_street(offer.address, object_address),
            area_deviation(offer.area, object_area),
            offer.rate_per_m2_month,
            offer.url,
        ),
    )


def summarize_rents(
    selected_offers: Sequence["RentOffer"],
    visible_count: int,
) -> RentSummary:
    """Средняя ставка аренды за м² в месяц по отмеченным объявлениям."""
    selected_count = len(selected_offers)
    if selected_count == 0:
        return RentSummary(0, visible_count, None)

    average = (
        sum(offer.rate_per_m2_month for offer in selected_offers)
        / selected_count
    )
    return RentSummary(selected_count, visible_count, average)


# --- Доработка 5. Отсев аналогов ----------------------------------------

#: Причины отсева и правила (из навыка otbor-analogov и segment.json
#: нежилого; (допущение) применимы ко всем нашим сегментам).
_SCREEN_RULES = (
    (
        "готовый арендный бизнес",
        re.compile(
            r"готов\w*\s+(?:арендн\w+\s+)?бизнес|арендн\w+\s+бизнес"
            r"|прода\w+\s+с\s+арендатор|продаж\w+\s+с\s+арендатор",
            re.IGNORECASE,
        ),
    ),
    (
        "доля в праве",
        re.compile(
            r"\bдол[яию]\b\s+в\s+(?:праве|помещени\w*|здани\w*)"
            r"|\d/\d\s*дол",
            re.IGNORECASE,
        ),
    ),
    (
        "гараж или машино-место",
        re.compile(
            r"машино-?мест\w*|гаражн\w+\s+бокс\w*|\bгараж\b",
            re.IGNORECASE,
        ),
    ),
    (
        "апартаменты",
        re.compile(r"апартамент\w*", re.IGNORECASE),
    ),
    (
        "новостройка или ДДУ",
        re.compile(
            r"строящ\w+|на этапе строительства|договор\w*\s+долев\w+"
            r"|\bдду\b|переуступк\w*|уступк\w+\s+прав\w*"
            r"|от застройщика|застройщик\w*|срок\w*\s+(?:сдачи|ввода)",
            re.IGNORECASE,
        ),
    ),
)

#: Множитель межквартильного размаха для отсева выбросов по цене за м².
_PRICE_IQR_FACTOR = 1.5


@dataclass(frozen=True)
class ScreeningResult:
    """Итог отсева: что осталось, что и почему выброшено."""

    offers: tuple
    excluded: tuple[tuple[str, str], ...]
    counts: tuple[tuple[str, int], ...]


def screen_offers(
    offers: Sequence,
    check_price_outliers: bool = True,
) -> ScreeningResult:
    """Отсеять объявления, которые не являются аналогами.

    Правила: готовый арендный бизнес, доля в праве, гараж или
    машино-место, апартаменты, новостройка или ДДУ, объявление без
    этажа, выбросы по цене за м² (вне Q1 − 1.5·IQR … Q3 + 1.5·IQR).
    """
    kept: list = []
    excluded: list[tuple[str, str]] = []
    counters: dict[str, int] = {}

    for offer in offers:
        text = f"{offer.address} {offer.description or ''}"
        reason = None
        for name, pattern in _SCREEN_RULES:
            if pattern.search(text):
                reason = name
                break
        if reason is None and (offer.floor or "").strip() in ("", "—"):
            reason = "не указан этаж"

        if reason is None:
            kept.append(offer)
            continue
        excluded.append((offer.address, reason))
        counters[reason] = counters.get(reason, 0) + 1

    if check_price_outliers and len(kept) >= 4:
        values = sorted(offer.price_per_m2 for offer in kept)
        quartiles = statistics.quantiles(values, n=4, method="inclusive")
        spread = quartiles[2] - quartiles[0]
        low = quartiles[0] - _PRICE_IQR_FACTOR * spread
        high = quartiles[2] + _PRICE_IQR_FACTOR * spread
        survivors = []
        for offer in kept:
            if low <= offer.price_per_m2 <= high:
                survivors.append(offer)
                continue
            excluded.append((offer.address, "выброс по цене за м²"))
            counters["выброс по цене за м²"] = (
                counters.get("выброс по цене за м²", 0) + 1
            )
        kept = survivors

    counts = tuple(sorted(counters.items(), key=lambda item: (-item[1], item[0])))
    return ScreeningResult(offers=tuple(kept), excluded=tuple(excluded), counts=counts)
