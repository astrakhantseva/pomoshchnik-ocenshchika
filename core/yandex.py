"""Подбор аналогов с Яндекс.Недвижимости.

Шаг 2. Модуль собирает объявления о продаже в диапазоне площади ±20 %
и разбирает встроенное состояние страницы ``window.INITIAL_STATE``.

Шаг 8. Тем же кодом собираются объявления об аренде: тот же сегмент,
та же площадь, в адресе выдачи ``snyat`` вместо ``kupit``. Ставка
приводится к рублям за квадратный метр в месяц.
"""

from __future__ import annotations

import json
import logging
import random
import re
import time
from dataclasses import dataclass
from datetime import datetime
from functools import lru_cache
from typing import TYPE_CHECKING, Any
from urllib.parse import urlparse

import requests

from core import errors

if TYPE_CHECKING:
    from core.rosreestr import ObjectCard

logger = logging.getLogger("appraiser")

BASE_URL = "https://realty.yandex.ru"

SEGMENTS = (
    "Квартиры",
    "Офисы",
    "Торговые помещения",
    "Дома",
    "Склады",
    "Производственные",
    "Свободного назначения",
)

#: Путь выдачи для каждого сегмента (раздел «Шаг 2» технического задания).
SEGMENT_PATHS = {
    "Квартиры": "kvartira/",
    "Дома": "dom/",
    "Офисы": "kommercheskaya-nedvizhimost/ofis/",
    "Торговые помещения": "kommercheskaya-nedvizhimost/torgovoe-pomeshchenie/",
    "Склады": "kommercheskaya-nedvizhimost/sklad/",
    "Производственные": "kommercheskaya-nedvizhimost/proizvodstvennoe-pomeshchenie/",
    "Свободного назначения": (
        "kommercheskaya-nedvizhimost/pomeshchenie-svobodnogo-naznacheniya/"
    ),
}

DEFAULT_TOLERANCE = 20
MAX_OFFERS = 60
MAX_PAGES = 3
PAGE_TIMEOUT = 30
CAPTCHA_RETRIES = 3
CAPTCHA_PAUSE = 10.0

#: Сделка в адресе выдачи: продажа и аренда (шаг 8).
DEAL_SALE = "kupit"
DEAL_RENT = "snyat"

#: 19 цифр, как в примере из технического задания.
_YANDEX_UID = str(random.randint(10**18, 10**19 - 1))

#: Допущение: расширенный набор браузерных заголовков. Сокращённый набор
#: (User-Agent + Accept-Language + Cookie + Referer) на живых запросах
#: приводил к редиректу на /showcaptcha, полный — отдаёт страницу.
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": (
        "text/html,application/xhtml+xml,application/xml;q=0.9,"
        "image/avif,image/webp,image/apng,*/*;q=0.8,"
        "application/signed-exchange;v=b3;q=0.7"
    ),
    "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
    "Accept-Encoding": "gzip, deflate",
    "sec-ch-ua": '"Chromium";v="131", "Not_A Brand";v="24", "Google Chrome";v="131"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"macOS"',
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "none",
    "Sec-Fetch-User": "?1",
    "Upgrade-Insecure-Requests": "1",
    "Cookie": f"yandexuid={_YANDEX_UID}; yandex_gid=51; i=1",
    "Referer": "https://yandex.ru/",
}

_INITIAL_STATE_RE = re.compile(
    r"window\.INITIAL_STATE\s*=\s*(\{.*?\});?\s*</script>", re.S
)

_CITY_RE = re.compile(r"(?:г\.\s*о\.|г\.|город)\s*([^,]+)", re.IGNORECASE)

_CITY_SLUGS = {
    "москва": "moskva",
    "санкт-петербург": "sankt-peterburg",
    "новосибирск": "novosibirsk",
    "екатеринбург": "ekaterinburg",
    "казань": "kazan",
    "нижний новгород": "nizhniy-novgorod",
    "челябинск": "chelyabinsk",
    "самара": "samara",
    "омск": "omsk",
    "ростов-на-дону": "rostov-na-donu",
    "уфа": "ufa",
    "красноярск": "krasnoyarsk",
    "воронеж": "voronezh",
    "пермь": "perm",
    "волгоград": "volgograd",
    "краснодар": "krasnodar",
    "саратов": "saratov",
    "тюмень": "tyumen",
    "тольятти": "tolyatti",
    "ижевск": "izhevsk",
    "барнаул": "barnaul",
    "ульяновск": "ulyanovsk",
    "иркутск": "irkutsk",
    "хабаровск": "khabarovsk",
    "ярославль": "yaroslavl",
    "владивосток": "vladivostok",
    "махачкала": "makhachkala",
    "томск": "tomsk",
    "оренбург": "orenburg",
    "кемерово": "kemerovo",
    "новокузнецк": "novokuznetsk",
    "рязань": "ryazan",
    "астрахань": "astrakhan",
    "набережные челны": "naberezhnye-chelny",
    "пенза": "penza",
    "липецк": "lipetsk",
    "киров": "kirov",
    "чебоксары": "cheboksary",
    "тула": "tula",
    "калининград": "kaliningrad",
    "курск": "kursk",
    "севастополь": "sevastopol",
    "сочи": "sochi",
    "ставрополь": "stavropol",
    "тверь": "tver",
    "магнитогорск": "magnitogorsk",
    "иваново": "ivanovo",
    "брянск": "bryansk",
    "белгород": "belgorod",
    "сургут": "surgut",
    "владимир": "vladimir",
    "архангельск": "arkhangelsk",
    "чита": "chita",
    "калуга": "kaluga",
    "смоленск": "smolensk",
    "курган": "kurgan",
    "череповец": "cherepovets",
    "орел": "orel",
    "саранск": "saransk",
    "мурманск": "murmansk",
    "якутск": "yakutsk",
    "тамбов": "tambov",
    "грозный": "grozny",
    "кострома": "kostroma",
    "петрозаводск": "petrozavodsk",
    "новороссийск": "novorossiysk",
    "химки": "khimki",
    "таганрог": "taganrog",
    "сыктывкар": "syktyvkar",
    "псков": "pskov",
    "петропавловск-камчатский": "petropavlovsk-kamchatskiy",
    "южно-сахалинск": "yuzhno-sakhalinsk",
    "великий новгород": "velikiy-novgorod",
    "старый оскол": "staryy-oskol",
}

_TRANSLIT = str.maketrans(
    {
        "а": "a",
        "б": "b",
        "в": "v",
        "г": "g",
        "д": "d",
        "е": "e",
        "ё": "e",
        "ж": "zh",
        "з": "z",
        "и": "i",
        "й": "y",
        "к": "k",
        "л": "l",
        "м": "m",
        "н": "n",
        "о": "o",
        "п": "p",
        "р": "r",
        "с": "s",
        "т": "t",
        "у": "u",
        "ф": "f",
        "х": "kh",
        "ц": "ts",
        "ч": "ch",
        "ш": "sh",
        "щ": "shch",
        "ъ": "",
        "ы": "y",
        "ь": "",
        "э": "e",
        "ю": "yu",
        "я": "ya",
    }
)


class YandexError(Exception):
    """Ошибка подбора аналогов с готовым текстом для экрана."""


@dataclass(frozen=True)
class Offer:
    """Одно объявление с Яндекс.Недвижимости."""

    offer_id: str
    url: str
    price: float
    area: float
    price_per_m2: float
    floor: str
    address: str
    full_address: str
    description: str
    images: tuple[str, ...]
    published_at: str
    offer_type: str
    offer_category: str
    commercial_types: tuple[str, ...]
    latitude: float | None
    longitude: float | None


@dataclass(frozen=True)
class SearchResult:
    """Результат подбора аналогов."""

    search_url: str
    segment: str
    city_slug: str
    area: float
    area_min: float
    area_max: float
    tolerance: int
    offers: tuple[Offer, ...]
    total_items: int
    total_pages: int
    pages_loaded: int
    fetched_at: datetime
    #: Отсеянные объявления: (адрес, причина).
    excluded: tuple[tuple[str, str], ...] = ()
    #: Сколько отсеяно по каждой причине.
    excluded_counts: tuple[tuple[str, int], ...] = ()


@dataclass(frozen=True)
class RentOffer:
    """Одно объявление об аренде, приведённое к рублям за м² в месяц."""

    offer_id: str
    url: str
    price_per_month: float
    area: float
    rate_per_m2_month: float
    floor: str
    address: str
    full_address: str
    price_basis: str
    published_at: str
    latitude: float | None
    longitude: float | None


@dataclass(frozen=True)
class RentResult:
    """Результат подбора объявлений об аренде."""

    search_url: str
    segment: str
    city_slug: str
    area: float
    area_min: float
    area_max: float
    tolerance: int
    offers: tuple[RentOffer, ...]
    total_items: int
    total_pages: int
    pages_loaded: int
    skipped_unclear: int
    fetched_at: datetime


def detect_segment(card: "ObjectCard") -> str | None:
    """Определить сегмент по категории, типу и назначению объекта.

    Доработка 4: добавлены склады, производственные помещения и
    помещения свободного назначения. Нежилое назначение без
    опознавательных слов больше не относится к офисам по умолчанию —
    возвращается None («Не определено»), и сегмент выбирает оценщик:
    угадывание отправляло склад и цех в офисную выдачу.
    """
    category = (card.category or "").strip().casefold()
    object_type = (card.object_type or "").strip().casefold()
    purpose = (card.purpose or "").strip().casefold()

    is_premises = category.startswith("помещен") or object_type.startswith("помещен")
    is_building = category.startswith("здан") or object_type.startswith("здан")

    if not (is_premises or is_building):
        return None

    # Важно: «нежилое» содержит подстроку «жил», поэтому нежилое
    # назначение проверяем первым.
    if "нежил" in purpose:
        if "склад" in purpose:
            return "Склады"
        if "производств" in purpose:
            return "Производственные"
        if (
            "свободного назначения" in purpose
            or "нпсн" in purpose
        ):
            return "Свободного назначения"
        if any(word in purpose for word in ("офис", "бизнес")):
            return "Офисы"
        if any(word in purpose for word in ("торг", "магазин", "тц")):
            return "Торговые помещения"
        return None

    if "жил" in purpose:
        return "Дома" if is_building else "Квартиры"

    return None


def city_from_address(address: str) -> str | None:
    """Вытащить название города из адреса карточки."""
    match = _CITY_RE.search(address or "")
    if match is None:
        return None
    name = re.sub(r"\s+", " ", match.group(1)).strip(" ,")
    return name or None


def city_slug(name: str | None) -> str | None:
    """Город в виде, который понимает Яндекс: Самара → samara."""
    if not name:
        return None

    normalized = re.sub(r"\s+", " ", name).strip().casefold().replace("ё", "е")
    if normalized in _CITY_SLUGS:
        return _CITY_SLUGS[normalized]

    slug = normalized.translate(_TRANSLIT)
    slug = re.sub(r"[^a-z0-9-]+", "-", slug)
    slug = re.sub(r"-{2,}", "-", slug).strip("-")
    return slug or None


def build_search_url(
    city: str,
    segment: str,
    area: float,
    tolerance: int = DEFAULT_TOLERANCE,
    page: int = 1,
) -> str:
    """Собрать адрес выдачи продажи ровно в формате технического задания."""
    return build_deal_url(city, segment, area, DEAL_SALE, tolerance, page)


def build_rent_url(
    city: str,
    segment: str,
    area: float,
    tolerance: int = DEFAULT_TOLERANCE,
    page: int = 1,
) -> str:
    """Адрес выдачи аренды: тот же вид, только ``snyat`` вместо ``kupit``."""
    return build_deal_url(city, segment, area, DEAL_RENT, tolerance, page)


def build_deal_url(
    city: str,
    segment: str,
    area: float,
    deal: str,
    tolerance: int = DEFAULT_TOLERANCE,
    page: int = 1,
) -> str:
    """Адрес выдачи для сделки ``kupit`` или ``snyat``."""
    if segment not in SEGMENT_PATHS:
        raise YandexError(errors.YANDEX_UNAVAILABLE)

    area_min, area_max = area_range(area, tolerance)
    path = SEGMENT_PATHS[segment]
    return (
        f"{BASE_URL}/{city}/{deal}/{path}"
        f"?areaMin={area_min:.1f}&areaMax={area_max:.1f}&page={page}"
    )


def area_range(area: float, tolerance: int = DEFAULT_TOLERANCE) -> tuple[float, float]:
    """Границы площади объявлений, м², с округлением до десятых."""
    return (
        round(area * (1 - tolerance / 100), 1),
        round(area * (1 + tolerance / 100), 1),
    )


def fetch_offers(
    cad_number: str,
    segment: str,
    area: float,
    city: str,
    tolerance: int = DEFAULT_TOLERANCE,
) -> SearchResult:
    """Собрать до 60 объявлений (не больше трёх страниц)."""
    if not area or area <= 0:
        raise YandexError(errors.NO_AREA)

    area_min, area_max = area_range(area, tolerance)
    first_url = build_search_url(city, segment, area, tolerance, page=1)

    offers: list[Offer] = []
    seen_urls: set[str] = set()
    seen_signatures: set[tuple[str, float, float]] = set()
    total_items = 0
    total_pages = 0
    pages_loaded = 0
    state: dict[str, Any] | None = None

    for page in range(1, MAX_PAGES + 1):
        if page > 1:
            _pause()

        state = _load_state(
            build_search_url(city, segment, area, tolerance, page=page)
        )
        offers_block = state["search"]["offers"]
        entities = offers_block.get("entities") or []
        pager = offers_block.get("pager") or {}
        total_items = int(pager.get("totalItems") or 0)
        total_pages = int(pager.get("totalPages") or 0)
        pages_loaded = page

        for entity in entities:
            offer = _parse_offer(entity)
            if offer is None:
                continue
            if not (area_min - 0.05 <= offer.area <= area_max + 0.05):
                # Яндекс не всегда применяет фильтр к внешним фидам,
                # поэтому диапазон проверяем ещё и сами.
                continue
            if offer.url in seen_urls:
                continue
            signature = (offer.address.casefold(), offer.area, offer.price)
            if signature in seen_signatures:
                continue

            seen_urls.add(offer.url)
            seen_signatures.add(signature)
            offers.append(offer)
            if len(offers) >= MAX_OFFERS:
                break

        if len(offers) >= MAX_OFFERS:
            break
        if not entities:
            break
        if total_pages and page >= total_pages:
            break

    # Доработка 5: отсев мусора и выбросов (навык otbor-analogov).
    from core import selection

    screening = selection.screen_offers(offers)
    if screening.excluded:
        logger.info(
            "Отбор: %s, отсеяно %s из %s — %s",
            cad_number,
            len(screening.excluded),
            len(offers),
            ", ".join(
                f"{reason}: {count}"
                for reason, count in screening.counts
            ),
        )
        for address, reason in screening.excluded:
            logger.info("Отбор: исключено «%s» — %s", address, reason)

    logger.info(
        "Яндекс: %s, сегмент «%s», площадь %.1f–%.1f, найдено %s из %s",
        cad_number,
        segment,
        area_min,
        area_max,
        len(screening.offers),
        total_items,
    )

    return SearchResult(
        search_url=first_url,
        segment=segment,
        city_slug=city,
        area=area,
        area_min=area_min,
        area_max=area_max,
        tolerance=tolerance,
        offers=screening.offers,
        total_items=total_items,
        total_pages=total_pages,
        pages_loaded=pages_loaded,
        fetched_at=datetime.now(),
        excluded=screening.excluded,
        excluded_counts=screening.counts,
    )


def fetch_full_description(offer_id: str) -> str | None:
    """Полный текст объявления со страницы объявления.

    Доработка 8. В выдаче описание обрезано (~250 символов), на
    странице объявления лежит полный текст. Берём строго карточку
    своего объекта: на странице есть блок «похожие объявления» с
    текстами чужих объектов.
    """
    if not offer_id:
        return None

    url = f"{BASE_URL}/offer/{offer_id}"
    try:
        response = _get_session().get(url, timeout=PAGE_TIMEOUT)
    except requests.RequestException:
        logger.warning("Полный текст: не удалось запросить %s", url)
        return None

    if response.status_code != 200:
        logger.info("Полный текст: HTTP %s для %s", response.status_code, url)
        return None

    state = _parse_state(response.text)
    if not isinstance(state, dict):
        logger.info("Полный текст: нет INITIAL_STATE на %s", url)
        return None

    card = state.get("offerCard")
    if not isinstance(card, dict):
        return None
    card = card.get("card")
    if not isinstance(card, dict):
        return None

    if str(card.get("offerId") or "") != str(offer_id):
        logger.warning(
            "Полный текст: на странице %s карточка другого объекта (%s)",
            url,
            card.get("offerId"),
        )
        return None

    text = str(card.get("description") or "").strip()
    return text or None


def fetch_full_descriptions(offers: "Sequence[Offer]") -> dict[str, str]:
    """Полные тексты для списка объявлений: ссылка -> текст.

    Запрос на каждое объявление с паузой, поэтому вызывать только для
    отмеченных аналогов.
    """
    result: dict[str, str] = {}
    for index, offer in enumerate(offers):
        if index:
            _pause()
        text = fetch_full_description(offer.offer_id)
        if text and len(text) > len(offer.description or ""):
            result[offer.url] = text
    logger.info(
        "Полные тексты: загружено %s из %s",
        len(result),
        len(offers),
    )
    return result


@lru_cache(maxsize=1)
def _get_session() -> requests.Session:
    """Сессия с браузерными заголовками."""
    session = requests.Session()
    session.headers.update(HEADERS)
    return session


def _pause() -> None:
    """Пауза между запросами, как в разведке: 1,5–2 секунды."""
    time.sleep(random.uniform(1.5, 2.0))


def _load_state(url: str) -> dict[str, Any]:
    """Загрузить страницу и вернуть её INITIAL_STATE.

    Капча: до трёх повторов с паузой 10 секунд, затем
    ``YandexError`` с текстом из раздела 3.2.
    """
    for attempt in range(CAPTCHA_RETRIES + 1):
        try:
            response = _get_session().get(url, timeout=PAGE_TIMEOUT)
        except requests.Timeout as exc:
            logger.warning("Яндекс: таймаут при запросе %s", url)
            raise YandexError(errors.YANDEX_UNAVAILABLE) from exc
        except requests.ConnectionError as exc:
            logger.warning("Яндекс: нет соединения: %s", exc)
            raise YandexError(errors.NO_INTERNET) from exc
        except requests.RequestException:
            logger.exception("Яндекс: ошибка запроса %s", url)
            raise YandexError(errors.YANDEX_UNAVAILABLE) from None

        if response.status_code != 200:
            logger.warning(
                "Яндекс: HTTP %s для %s", response.status_code, url
            )
            raise YandexError(errors.YANDEX_UNAVAILABLE)

        state = _parse_state(response.text)
        is_captcha = "showcaptcha" in response.url.casefold() or not _has_offers(
            state
        )

        if not is_captcha:
            return state  # type: ignore[return-value]

        logger.info(
            "Яндекс: капча, попытка %s из %s",
            attempt + 1,
            CAPTCHA_RETRIES + 1,
        )
        if attempt < CAPTCHA_RETRIES:
            time.sleep(CAPTCHA_PAUSE)

    raise YandexError(errors.YANDEX_CAPTCHA)


def _parse_state(html: str) -> dict[str, Any] | None:
    """Разобрать window.INITIAL_STATE из HTML."""
    match = _INITIAL_STATE_RE.search(html)
    if match is None:
        return None
    try:
        state = json.loads(match.group(1))
    except ValueError:
        logger.warning("Яндекс: не удалось разобрать INITIAL_STATE")
        return None
    return state if isinstance(state, dict) else None


def _has_offers(state: dict[str, Any] | None) -> bool:
    """Есть ли в состоянии блок поисковой выдачи."""
    if not isinstance(state, dict):
        return False
    search = state.get("search")
    if not isinstance(search, dict):
        return False
    return isinstance(search.get("offers"), dict)


def _parse_offer(entity: Any) -> Offer | None:
    """Превратить элемент выдачи в Offer; неполные объявления пропускаем."""
    if not isinstance(entity, dict):
        return None

    offer_id = str(entity.get("offerId") or "").strip()
    url = _offer_url(entity.get("url"), offer_id)

    area_data = entity.get("area")
    price_data = entity.get("price")
    area = _to_float(area_data.get("value")) if isinstance(area_data, dict) else None
    price = (
        _to_float(price_data.get("value"))
        if isinstance(price_data, dict)
        else None
    )

    location = entity.get("location")
    if not isinstance(location, dict):
        location = {}
    address = str(location.get("address") or "").strip()
    full_address = str(location.get("geocoderAddress") or address).strip()

    if not url or not address or not area or not price:
        logger.info("Яндекс: пропущено неполное объявление %s", offer_id or "—")
        return None

    price_per_m2 = price / area
    source_per_m2 = (
        _to_float(price_data.get("valuePerPart"))
        if isinstance(price_data, dict)
        else None
    )
    if source_per_m2 and abs(source_per_m2 - price_per_m2) > max(
        1.0, price_per_m2 * 0.01
    ):
        logger.warning(
            "Яндекс: цена за м² не совпадает у %s: %s ≠ %s",
            offer_id,
            source_per_m2,
            round(price_per_m2),
        )

    point = location.get("point")
    if not isinstance(point, dict):
        point = {}
    latitude = _to_float(point.get("latitude"))
    longitude = _to_float(point.get("longitude"))
    if latitude is None or longitude is None:
        latitude = longitude = None

    images = _absolute_images(
        entity.get("fullImages")
        or entity.get("mainImages")
        or entity.get("origImages")
    )

    commercial = entity.get("commercial")
    if not isinstance(commercial, dict):
        commercial = {}

    return Offer(
        offer_id=offer_id,
        url=url,
        price=price,
        area=area,
        price_per_m2=price_per_m2,
        floor=_format_floor(entity.get("floorsOffered"), entity.get("floorsTotal")),
        address=address,
        full_address=full_address,
        description=str(entity.get("description") or "").strip(),
        images=images,
        published_at=str(entity.get("creationDate") or "").strip(),
        offer_type=str(entity.get("offerType") or "").strip(),
        offer_category=str(entity.get("offerCategory") or "").strip(),
        commercial_types=tuple(
            str(item) for item in (commercial.get("commercialTypes") or ())
        ),
        latitude=latitude,
        longitude=longitude,
    )


def _offer_url(raw: Any, offer_id: str) -> str | None:
    """Ссылка на объявление.

    Допущение: если внешний фид отдал только адрес главной страницы
    агентства, ссылка на неё не открывает конкретное объявление,
    поэтому ведём на карточку этого же объявления на Яндексе.
    """
    url = _absolute_url(raw)
    if url is None:
        return f"{BASE_URL}/offer/{offer_id}" if offer_id else None

    if offer_id and _is_bare_site(url):
        return f"{BASE_URL}/offer/{offer_id}"

    return url


def _is_bare_site(url: str) -> bool:
    """Адрес без пути и параметров, например http://example.ru."""
    parsed = urlparse(url)
    return parsed.path in ("", "/") and not parsed.query


def _absolute_url(value: Any) -> str | None:
    """Сделать протокол-относительный адрес полным."""
    if not value:
        return None
    text = str(value).strip()
    if text.startswith("//"):
        return "https:" + text
    if text.startswith("/"):
        return BASE_URL + text
    if text.startswith(("http://", "https://")):
        return text
    return None


def _absolute_images(values: Any) -> tuple[str, ...]:
    """Полные адреса фотографий без пустых значений."""
    if not isinstance(values, (list, tuple)):
        return ()
    result = (_absolute_url(item) for item in values)
    return tuple(item for item in result if item)


def _to_float(value: Any) -> float | None:
    """Число из ответа: бывает числом или строкой с запятой."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip().replace("\u00a0", "").replace(" ", "").replace(",", ".")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _format_floor(offered: Any, total: Any) -> str:
    """Этаж: «3 / 4» или «3», если общее число этажей неизвестно."""
    if isinstance(offered, (list, tuple)):
        parts = [str(item).strip() for item in offered if str(item).strip()]
        text = ", ".join(parts)
    elif offered is None:
        text = ""
    else:
        text = str(offered).strip()

    total_text = "" if total is None else str(total).strip()
    if text and total_text:
        return f"{text} / {total_text}"
    return text or "—"

# --- Шаг 8. Аренда для доходного подхода ---------------------------------

#: Срок, за который указана цена: сколько месяцев в этом сроке.
_RENT_PERIOD_MONTHS = {"PER_MONTH": 1, "PER_YEAR": 12}

#: За что указана цена.
_RENT_UNITS = ("WHOLE_OFFER", "SQUARE_METER")

#: Синонимы в разных полях выдачи: priceType пишет PER_OFFER / PER_METER.
_RENT_UNIT_ALIASES = {
    "WHOLE_OFFER": "WHOLE_OFFER",
    "PER_OFFER": "WHOLE_OFFER",
    "SQUARE_METER": "SQUARE_METER",
    "PER_METER": "SQUARE_METER",
}

_RENT_PERIOD_ALIASES = {
    "PER_MONTH": "PER_MONTH",
    "MONTH": "PER_MONTH",
    "PER_YEAR": "PER_YEAR",
    "YEAR": "PER_YEAR",
}

#: Подпись для листа «Аренда»: как цена была указана в объявлении.
_RENT_BASIS_TEXT = {
    ("WHOLE_OFFER", "PER_MONTH"): "за помещение, за месяц",
    ("WHOLE_OFFER", "PER_YEAR"): "за помещение, за год",
    ("SQUARE_METER", "PER_MONTH"): "за м², за месяц",
    ("SQUARE_METER", "PER_YEAR"): "за м², за год",
}


def fetch_rents(
    cad_number: str,
    segment: str,
    area: float,
    city: str,
    tolerance: int = DEFAULT_TOLERANCE,
) -> RentResult:
    """Собрать объявления об аренде: те же правила, что в ``fetch_offers``."""
    if not area or area <= 0:
        raise YandexError(errors.NO_AREA)

    area_min, area_max = area_range(area, tolerance)
    first_url = build_rent_url(city, segment, area, tolerance, page=1)

    offers: list[RentOffer] = []
    seen_urls: set[str] = set()
    seen_signatures: set[tuple[str, float, float]] = set()
    total_items = 0
    total_pages = 0
    pages_loaded = 0
    skipped_unclear = 0

    for page in range(1, MAX_PAGES + 1):
        if page > 1:
            _pause()

        state = _load_state(
            build_rent_url(city, segment, area, tolerance, page=page)
        )
        offers_block = state["search"]["offers"]
        entities = offers_block.get("entities") or []
        pager = offers_block.get("pager") or {}
        total_items = int(pager.get("totalItems") or 0)
        total_pages = int(pager.get("totalPages") or 0)
        pages_loaded = page

        for entity in entities:
            if not isinstance(entity, dict):
                continue
            offer_id = str(entity.get("offerId") or "").strip()
            area_data = entity.get("area")
            entity_area = (
                _to_float(area_data.get("value"))
                if isinstance(area_data, dict)
                else None
            )
            if not entity_area:
                continue
            if not (area_min - 0.05 <= entity_area <= area_max + 0.05):
                continue

            offer = _parse_rent_offer(entity)
            if offer is None:
                skipped_unclear += 1
                logger.info(
                    "Аренда: пропущено объявление %s — не удалось "
                    "определить, за какой срок и за что указана цена",
                    offer_id or "—",
                )
                continue
            if offer.url in seen_urls:
                continue
            signature = (
                offer.address.casefold(),
                offer.area,
                round(offer.price_per_month, 2),
            )
            if signature in seen_signatures:
                continue

            seen_urls.add(offer.url)
            seen_signatures.add(signature)
            offers.append(offer)
            if len(offers) >= MAX_OFFERS:
                break

        if len(offers) >= MAX_OFFERS:
            break
        if not entities:
            break
        if total_pages and page >= total_pages:
            break

    logger.info(
        "Аренда: %s, сегмент «%s», площадь %.1f–%.1f, найдено %s из %s, "
        "пропущено из-за непонятной цены %s",
        cad_number,
        segment,
        area_min,
        area_max,
        len(offers),
        total_items,
        skipped_unclear,
    )

    return RentResult(
        search_url=first_url,
        segment=segment,
        city_slug=city,
        area=area,
        area_min=area_min,
        area_max=area_max,
        tolerance=tolerance,
        offers=tuple(offers),
        total_items=total_items,
        total_pages=total_pages,
        pages_loaded=pages_loaded,
        skipped_unclear=skipped_unclear,
        fetched_at=datetime.now(),
    )


def _parse_rent_offer(entity: dict[str, Any]) -> RentOffer | None:
    """Объявление об аренде; без понятной цены возвращаем None."""
    offer_id = str(entity.get("offerId") or "").strip()
    url = _offer_url(entity.get("url"), offer_id)

    area_data = entity.get("area")
    area = _to_float(area_data.get("value")) if isinstance(area_data, dict) else None

    location = entity.get("location")
    if not isinstance(location, dict):
        location = {}
    address = str(location.get("address") or "").strip()
    full_address = str(location.get("geocoderAddress") or address).strip()

    if not url or not address or not area:
        return None

    price = _rent_price(entity.get("price"), area)
    if price is None:
        return None
    price_per_month, rate_per_m2_month, price_basis = price

    point = location.get("point")
    if not isinstance(point, dict):
        point = {}
    latitude = _to_float(point.get("latitude"))
    longitude = _to_float(point.get("longitude"))
    if latitude is None or longitude is None:
        latitude = longitude = None

    return RentOffer(
        offer_id=offer_id,
        url=url,
        price_per_month=price_per_month,
        area=area,
        rate_per_m2_month=rate_per_m2_month,
        floor=_format_floor(entity.get("floorsOffered"), entity.get("floorsTotal")),
        address=address,
        full_address=full_address,
        price_basis=price_basis,
        published_at=str(entity.get("creationDate") or "").strip(),
        latitude=latitude,
        longitude=longitude,
    )


def _rent_price(
    price_data: Any, area: float
) -> tuple[float, float, str] | None:
    """Привести цену объявления к рублям за месяц и за м² в месяц.

    Выдача описывает цену полями ``period`` (PER_MONTH / PER_YEAR) и
    ``unit`` (WHOLE_OFFER / SQUARE_METER); те же значения дублируются
    в ``price.pricingPeriod`` и ``price.priceType``. Если срок или
    единицу распознать не удалось, возвращаем None: ставка
    не придумывается.
    """
    if not isinstance(price_data, dict) or not area or area <= 0:
        return None

    unit, period = _rent_terms(price_data)
    if unit is None or period is None:
        return None

    value = _to_float(price_data.get("value"))
    if value is None or value <= 0:
        return None

    months = _RENT_PERIOD_MONTHS[period]
    value_per_month = value / months

    if unit == "WHOLE_OFFER":
        price_per_month = value_per_month
        rate_per_m2_month = value_per_month / area
    else:
        rate_per_m2_month = value_per_month
        price_per_month = value_per_month * area

    _check_rent_value_per_part(price_data, rate_per_m2_month, period)
    return price_per_month, rate_per_m2_month, _RENT_BASIS_TEXT[(unit, period)]


def _rent_terms(price_data: dict[str, Any]) -> tuple[str | None, str | None]:
    """Единица и срок цены в нормальном виде или (None, None)."""
    nested = price_data.get("price")
    if not isinstance(nested, dict):
        nested = {}

    unit_raw = str(
        price_data.get("unit") or nested.get("priceType") or ""
    ).strip().upper()
    period_raw = str(
        price_data.get("period") or nested.get("pricingPeriod") or ""
    ).strip().upper()

    unit = _RENT_UNIT_ALIASES.get(unit_raw)
    period = _RENT_PERIOD_ALIASES.get(period_raw)
    return unit, period


def _check_rent_value_per_part(
    price_data: dict[str, Any], rate_per_m2_month: float, period: str
) -> None:
    """Сверить ставку за м² с valuePerPart; расхождение — только в лог."""
    source = _to_float(price_data.get("valuePerPart"))
    unit_per_part = str(price_data.get("unitPerPart") or "").strip().upper()
    if source is None or unit_per_part not in ("SQUARE_METER", "PER_METER"):
        return

    expected = source / _RENT_PERIOD_MONTHS[period]
    if abs(expected - rate_per_m2_month) > max(
        1.0, rate_per_m2_month * 0.02
    ):
        logger.warning(
            "Аренда: ставка за м² не совпадает с valuePerPart: %s ≠ %s",
            round(expected),
            round(rate_per_m2_month),
        )
