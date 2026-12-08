"""Получение карточки объекта из НСПД (Росреестр).

Источник данных: открытый поиск геопортала НСПД.
Слеш на конце пути обязателен: без него сайт отвечает 403.
"""

from __future__ import annotations

import logging
import ssl
from dataclasses import dataclass
from datetime import datetime
from functools import lru_cache
from pathlib import Path
from typing import Any

import requests
from requests.adapters import HTTPAdapter

from core import errors

logger = logging.getLogger("appraiser")

#: Адрес поиска. Слеш на конце обязателен.
API_URL = "https://nspd.gov.ru/api/geoportal/v2/search/geoportal/"

#: Таймаут запроса, секунды (текст ошибки в разделе 3.2 говорит о 30 секундах).
TIMEOUT = 30

#: Допущение: браузерный User-Agent на случай изменения защиты сайта.
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "ru-RU,ru;q=0.9",
}


#: Корневой сертификат Минцифры, которым подписан сертификат nspd.gov.ru.
#: В certifi (им пользуется requests) его нет, поэтому сайт формально
#: не проходит проверку цепочки. Сертификат взят из системного хранилища
#: macOS и совпадает с тем, что присылает сам сайт.
CERT_BUNDLE = (
    Path(__file__).resolve().parent.parent
    / "assets"
    / "certs"
    / "russian_trusted_ca.pem"
)


class RosreestrError(Exception):
    """Ошибка получения карточки с готовым текстом для экрана."""


class _SystemTrustAdapter(HTTPAdapter):
    """Адаптер requests: системное хранилище плюс Russian Trusted Root CA.

    Проверка сертификата и имени хоста остаётся включённой: отключать
    её ради доступа к nspd.gov.ru нельзя.
    """

    def __init__(self, *args: Any, **kwargs: Any) -> None:
        self._ssl_context = _build_ssl_context()
        super().__init__(*args, **kwargs)

    def init_poolmanager(self, *args: Any, **kwargs: Any) -> Any:
        kwargs["ssl_context"] = self._ssl_context
        return super().init_poolmanager(*args, **kwargs)

    def proxy_manager_for(self, *args: Any, **kwargs: Any) -> Any:
        kwargs["ssl_context"] = self._ssl_context
        return super().proxy_manager_for(*args, **kwargs)


def _build_ssl_context() -> ssl.SSLContext:
    """Собрать контекст проверки TLS.

    Допущение: к системным корневым сертификатам добавляется корневой
    сертификат Минцифры из ``assets/certs``. Без него requests не доверяет
    цепочке nspd.gov.ru и сообщает об ошибке, которую легко принять
    за отсутствие интернета.
    """
    context = ssl.create_default_context()
    try:
        context.load_verify_locations(cafile=str(CERT_BUNDLE))
    except (OSError, ssl.SSLError):
        logger.exception(
            "Не удалось загрузить дополнительный корневой сертификат %s",
            CERT_BUNDLE,
        )
    return context


@lru_cache(maxsize=1)
def _get_session() -> requests.Session:
    """Сессия с проверкой TLS через системное хранилище."""
    session = requests.Session()
    session.mount("https://", _SystemTrustAdapter())
    return session



@dataclass(frozen=True)
class ObjectCard:
    """Карточка объекта недвижимости."""

    cad_number: str
    address: str
    area: float | None
    purpose: str
    object_type: str
    cost_value: float | None
    cost_index: float | None
    floor: str
    category: str
    coordinates: tuple[float, float] | None
    fetched_at: datetime


def fetch_object_card(cad_number: str) -> ObjectCard:
    """Запросить карточку по нормализованному кадастровому номеру.

    Ошибки сети, защиты сайта и отсутствие объекта превращаются в
    ``RosreestrError`` с текстом из раздела 3.2.
    """
    try:
        response = _get_session().get(
            API_URL,
            params={"query": cad_number},
            headers=HEADERS,
            timeout=TIMEOUT,
        )
    except requests.exceptions.SSLError as exc:
        logger.warning("НСПД: ошибка проверки TLS для %s: %s", cad_number, exc)
        raise RosreestrError(errors.UNEXPECTED) from exc
    except requests.Timeout as exc:
        logger.warning("НСПД: таймаут %s с при запросе %s", TIMEOUT, cad_number)
        raise RosreestrError(errors.ROSREESTR_TIMEOUT) from exc
    except requests.ConnectionError as exc:
        logger.warning("НСПД: нет соединения при запросе %s: %s", cad_number, exc)
        raise RosreestrError(errors.NO_INTERNET) from exc
    except requests.RequestException as exc:
        logger.exception("НСПД: ошибка запроса %s", cad_number)
        raise RosreestrError(errors.UNEXPECTED) from exc

    if response.status_code == 404:
        logger.info("НСПД: объект %s не найден (404)", cad_number)
        raise RosreestrError(errors.object_not_found(cad_number))

    if response.status_code != 200:
        # 403 — защита сайта; прочие коды (429, 5xx) в разделе 3.2
        # отдельного текста не имеют, поэтому используем ближайший.
        logger.warning(
            "НСПД: HTTP %s при запросе %s: %s",
            response.status_code,
            cad_number,
            response.text[:300],
        )
        raise RosreestrError(errors.ROSREESTR_ACCESS_DENIED)

    try:
        payload = response.json()
    except ValueError as exc:
        logger.warning(
            "НСПД: ответ не является JSON для %s: %s",
            cad_number,
            response.text[:300],
        )
        raise RosreestrError(errors.UNEXPECTED) from exc

    if not isinstance(payload, dict):
        logger.warning("НСПД: неожиданная структура ответа для %s", cad_number)
        raise RosreestrError(errors.UNEXPECTED)

    if payload.get("code") == 204:
        raise RosreestrError(errors.object_not_found(cad_number))

    data = payload.get("data")
    features = data.get("features") if isinstance(data, dict) else None
    feature = _find_feature(features, cad_number)
    if feature is None:
        # Поиск полнотекстовый: чужие объекты в выдаче — норма.
        logger.info("НСПД: в выдаче нет объекта %s", cad_number)
        raise RosreestrError(errors.object_not_found(cad_number))

    properties = feature.get("properties")
    if not isinstance(properties, dict):
        properties = {}
    options = properties.get("options")
    if not isinstance(options, dict):
        options = {}

    return ObjectCard(
        cad_number=str(options.get("cad_number") or cad_number).strip(),
        address=str(options.get("readable_address") or "").strip(),
        area=_to_float(options.get("area")),
        purpose=str(options.get("purpose") or "").strip(),
        object_type=str(options.get("type") or "").strip(),
        cost_value=_to_float(options.get("cost_value")),
        cost_index=_to_float(options.get("cost_index")),
        floor=_format_floor(options.get("floor")),
        category=str(properties.get("categoryName") or "").strip(),
        coordinates=_extract_point(feature.get("geometry")),
        fetched_at=datetime.now(),
    )


def _find_feature(features: Any, cad_number: str) -> dict | None:
    """Оставить только объект с точным совпадением кадастрового номера."""
    if not isinstance(features, list):
        return None

    target = cad_number.strip().casefold()
    for feature in features:
        if not isinstance(feature, dict):
            continue
        properties = feature.get("properties")
        options = properties.get("options") if isinstance(properties, dict) else None
        if not isinstance(options, dict):
            continue
        value = str(options.get("cad_number") or "").strip().casefold()
        if value == target:
            return feature
    return None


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


def _format_floor(value: Any) -> str:
    """Этаж приходит списком вида ["3/Этаж"]."""
    if isinstance(value, (list, tuple)):
        parts = [str(item).split("/")[0].strip() for item in value if str(item).strip()]
        return ", ".join(part for part in parts if part)
    if value is None:
        return ""
    return str(value).split("/")[0].strip()


def _extract_point(geometry: Any) -> tuple[float, float] | None:
    """Координаты EPSG:3857 из geometry.coordinates.

    Допущение: точку берём только из геометрии типа Point. У полигонов
    координаты контура, а не центр объекта.
    """
    if not isinstance(geometry, dict) or geometry.get("type") != "Point":
        return None

    coordinates = geometry.get("coordinates")
    if not isinstance(coordinates, (list, tuple)) or len(coordinates) < 2:
        return None
    try:
        return float(coordinates[0]), float(coordinates[1])
    except (TypeError, ValueError):
        return None
