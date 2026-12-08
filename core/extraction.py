"""Рыночная экстракция ставки капитализации по парам «продажа — аренда».

Доработка 5. Взято из навыка ``dohodnyy-podhod`` (``ekstrakciya.py``),
но без справочников: торг задаёт оценщик, остальное считается по нашим
же объявлениям продажи и аренды.

Порядок уровней: пары в одном доме (улица + номер дома), затем улица,
затем сегмент целиком (медианная ставка аренды к медианной цене
продажи — это и есть ВРМ по сегменту).
"""

from __future__ import annotations

import math
import re
import statistics
from dataclasses import dataclass
from typing import Sequence

from core.selection import normalize_street

#: Сколько пар нужно, чтобы считать уровень достаточным.
MIN_PAIRS = 5

#: Множитель межквартильного размаха для отсева выбросов.
IQR_FACTOR = 1.5

_HOUSE_RE = re.compile(r"^\s*(?:\d+[а-яa-z]?(?:\s*[/к]\s*\d+[а-яa-z]?)?)")


@dataclass(frozen=True)
class Pair:
    """Пара «аренда — продажа» на одном уровне."""

    level: str
    address: str
    rent_rate: float
    sale_price: float
    rent_count: int
    sale_count: int


@dataclass(frozen=True)
class ExtractionResult:
    """Итог экстракции."""

    level: str
    pairs: tuple[Pair, ...]
    yields: tuple[float, ...]
    average_yield: float | None
    median_yield: float | None
    variation: float | None
    vrm: float | None
    dropped: int
    note: str


def house_key(address: str) -> tuple[str, str] | None:
    """Ключ дома: нормализованная улица и номер дома."""
    street = normalize_street(address)
    if not street:
        return None

    parts = [part.strip() for part in (address or "").split(",") if part.strip()]
    house = ""
    for part in reversed(parts):
        match = _HOUSE_RE.match(part)
        if match:
            house = match.group(0).strip().lower().replace(" ", "")
            break
    if not house:
        return None
    return street, house


def street_key(address: str) -> str | None:
    """Ключ улицы."""
    return normalize_street(address) or None


def _grouped(
    offers: Sequence,
    value,
    key,
) -> dict[str, list[tuple[float, str]]]:
    """Сгруппировать значения объявлений по ключу.

    Вместе со значением запоминаем исходный адрес: на листе должен
    стоять адрес как в объявлении, а не нормализованное название улицы.
    """
    result: dict[str, list[tuple[float, str]]] = {}
    for offer in offers:
        item_key = key(offer.address)
        if item_key is None:
            continue
        amount = value(offer)
        if not amount or amount <= 0:
            continue
        if isinstance(item_key, tuple):
            item_key = "|".join(item_key)
        result.setdefault(item_key, []).append((amount, offer.address))
    return result


def _pairs(
    sale_offers: Sequence,
    rent_offers: Sequence,
    level: str,
    key,
) -> list[Pair]:
    """Пары на заданном уровне: медианы цен и ставок по ключу."""
    sales = _grouped(sale_offers, lambda o: o.price_per_m2, key)
    rents = _grouped(rent_offers, lambda o: o.rate_per_m2_month, key)

    pairs: list[Pair] = []
    for item_key in sorted(sales.keys() & rents.keys()):
        sale_items = sales[item_key]
        rent_items = rents[item_key]
        pairs.append(
            Pair(
                level=level,
                address=sale_items[0][1],
                rent_rate=statistics.median([value for value, _ in rent_items]),
                sale_price=statistics.median([value for value, _ in sale_items]),
                rent_count=len(rent_items),
                sale_count=len(sale_items),
            )
        )
    return pairs


def _drop_outliers(values: Sequence[float]) -> tuple[list[float], int]:
    """Убрать выбросы вне Q1 − 1.5·IQR … Q3 + 1.5·IQR.

    Нужно минимум четыре значения, иначе разброс не оценить и ничего
    не выбрасываем.
    """
    items = [value for value in values if value > 0]
    if len(items) < 4:
        return items, 0

    ordered = sorted(items)
    quartiles = statistics.quantiles(ordered, n=4, method="inclusive")
    q1, q3 = quartiles[0], quartiles[2]
    spread = q3 - q1
    low = q1 - IQR_FACTOR * spread
    high = q3 + IQR_FACTOR * spread
    kept = [value for value in items if low <= value <= high]
    return kept, len(items) - len(kept)


def _stats(values: Sequence[float]) -> tuple[float | None, float | None, float | None]:
    """Среднее, медиана и коэффициент вариации валовой доходности."""
    items = [value for value in values if value > 0]
    if not items:
        return None, None, None
    average = statistics.mean(items)
    median = statistics.median(items)
    variation = None
    if len(items) > 1 and average:
        variation = statistics.stdev(items) / average
    return average, median, variation


#: Радиус, в котором объекты считаются сопоставимыми (метры).
GEO_RADIUS = 300.0

#: Для пар по расстоянию хватает трёх: близость компенсирует количество.
MIN_GEO_PAIRS = 3


def _distance_m(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Расстояние между точками по формуле гаверсинуса, метры."""
    radius = 6_371_000.0
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    delta_phi = math.radians(lat2 - lat1)
    delta_lambda = math.radians(lon2 - lon1)
    a = (
        math.sin(delta_phi / 2) ** 2
        + math.cos(phi1) * math.cos(phi2) * math.sin(delta_lambda / 2) ** 2
    )
    return 2 * radius * math.asin(math.sqrt(a))


def _geo_pairs(
    sale_offers: Sequence,
    rent_offers: Sequence,
    radius: float = GEO_RADIUS,
) -> list[Pair]:
    """Пары по расстоянию: каждому объявлению аренды — ближайшая продажа.

    Одно объявление используется в паре только один раз: если несколько
    аренд тянутся к одной продаже, остаётся ближайшая.
    """
    sales = [
        offer
        for offer in sale_offers
        if offer.latitude is not None and offer.longitude is not None
    ]
    rents = [
        offer
        for offer in rent_offers
        if offer.latitude is not None and offer.longitude is not None
    ]
    if not sales or not rents:
        return []

    best: dict[str, tuple[float, object, object]] = {}
    for rent in rents:
        for sale in sales:
            distance = _distance_m(
                rent.latitude, rent.longitude, sale.latitude, sale.longitude
            )
            if distance > radius:
                continue
            current = best.get(sale.url)
            if current is None or distance < current[0]:
                best[sale.url] = (distance, sale, rent)

    pairs: list[Pair] = []
    used_rents: set[str] = set()
    for distance, sale, rent in sorted(
        best.values(), key=lambda item: item[0]
    ):
        # Одно объявление аренды не может быть парой двум продажам:
        # иначе один и тот же объект считается дважды.
        if rent.url in used_rents:
            continue
        used_rents.add(rent.url)
        pairs.append(
            Pair(
                level=f"рядом (до {int(radius)} м)",
                address=sale.address,
                rent_rate=rent.rate_per_m2_month,
                sale_price=sale.price_per_m2,
                rent_count=1,
                sale_count=1,
            )
        )
    return pairs



def extract(
    sale_offers: Sequence,
    rent_offers: Sequence,
    min_pairs: int = MIN_PAIRS,
) -> ExtractionResult:
    """Посчитать валовую доходность и ВРМ по парам «продажа — аренда».

    Уровни перебираются от точного к общему: тот же дом, затем объекты
    в радиусе 300 м (по координатам), затем та же улица, затем сегмент.
    """
    if not sale_offers or not rent_offers:
        return ExtractionResult(
            level="нет данных",
            pairs=(),
            yields=(),
            average_yield=None,
            median_yield=None,
            variation=None,
            vrm=None,
            dropped=0,
            note="Нет объявлений продажи или аренды — экстракция невозможна.",
        )

    builders = (
        ("дом", lambda: _pairs(sale_offers, rent_offers, "дом", house_key), min_pairs),
        (
            f"рядом (до {int(GEO_RADIUS)} м)",
            lambda: _geo_pairs(sale_offers, rent_offers),
            MIN_GEO_PAIRS,
        ),
        ("улица", lambda: _pairs(sale_offers, rent_offers, "улица", street_key), min_pairs),
    )

    for level, build, minimum in builders:
        pairs = build()
        if len(pairs) >= minimum:
            yields = [pair.rent_rate * 12 / pair.sale_price for pair in pairs]
            kept, dropped = _drop_outliers(yields)
            average, median, variation = _stats(kept)
            return ExtractionResult(
                level=level,
                pairs=tuple(pairs),
                yields=tuple(kept),
                average_yield=average,
                median_yield=median,
                variation=variation,
                vrm=(1 / median) if median else None,
                dropped=dropped,
                note=(
                    f"Пар на уровне «{level}»: {len(pairs)}"
                    + (f", выбросов отсеяно: {dropped}" if dropped else "")
                ),
            )

    pairs = _pairs(sale_offers, rent_offers, "дом", house_key)
    if not pairs:
        pairs = _pairs(sale_offers, rent_offers, "улица", street_key)

    sale_prices = [offer.price_per_m2 for offer in sale_offers if offer.price_per_m2 > 0]
    rent_rates = [
        offer.rate_per_m2_month
        for offer in rent_offers
        if offer.rate_per_m2_month > 0
    ]
    if not sale_prices or not rent_rates:
        return ExtractionResult(
            level="нет данных",
            pairs=tuple(pairs),
            yields=(),
            average_yield=None,
            median_yield=None,
            variation=None,
            vrm=None,
            dropped=0,
            note="Нет цен или ставок для расчёта по сегменту.",
        )

    yield_value = (
        statistics.median(rent_rates) * 12 / statistics.median(sale_prices)
    )
    return ExtractionResult(
        level="сегмент",
        pairs=tuple(pairs),
        yields=(yield_value,),
        average_yield=yield_value,
        median_yield=yield_value,
        variation=None,
        vrm=(1 / yield_value) if yield_value else None,
        dropped=0,
        note=(
            "Пар на уровне дома, радиуса и улицы меньше "
            f"{min_pairs}, поэтому доходность посчитана по сегменту: "
            "медианная ставка аренды × 12 / медианная цена продажи."
        ),
    )
