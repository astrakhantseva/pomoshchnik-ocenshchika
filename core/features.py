"""Признаки объекта из текста объявления.

Доработка 7. Взято из навыка ``harakteristiki``: сведения берутся
только из текста объявления, с дословной цитатой; чего в тексте нет —
не выдумываем.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

#: Факторы и их признаки: (название, регулярное выражение, значение).
#: Порядок — как у факторов нежилого в навыке korrektirovki-nezhilogo.
RULES: tuple[tuple[str, str, re.Pattern[str]], ...] = tuple(
    (factor, value, re.compile(pattern, re.IGNORECASE))
    for factor, value, pattern in (
        (
            "Состояние",
            "с отделкой",
            r"с отделк|отделк\w+ (?:есть|выполнен|готова)|евроремонт|"
            r"косметическ\w+ ремонт|после ремонта|готова к работе",
        ),
        (
            "Состояние",
            "без отделки",
            r"без отделк|требует ремонта|нужен ремонт|ремонт по желанию|"
            r"чернов\w+ отделк",
        ),
        ("Отдельный вход", "есть", r"отдельн\w+ вход|вход со стороны|вход с ул"),
        ("Витрины", "есть", r"витрин"),
        ("Класс", "A/B", r"класс\s*[abав]\b|бизнес-?центр|бц\b"),
        ("Класс", "C и ниже", r"класс\s*c\b|административн\w+ здани"),
        (
            "Коммуникации",
            "все есть",
            r"все коммуникац|коммуникац\w+ (?:есть|подключен|центральн)|"
            r"электричеств\w+[^.]{0,40}вод\w+",
        ),
        ("Парковка", "есть", r"парковк|паркинг|машино-?мест"),
        ("Мебель", "есть", r"с мебелью|мебель\w* (?:есть|остает|включен)|оборудован"),
        ("Аренда", "сдаётся", r"сдает\w+|сдается|арендатор|арендн\w+ бизнес"),
        ("НДС", "с НДС", r"в т\.?\s?ч\.?\s*ндс|включая ндс|с ндс|\+\s*ндс"),
        ("НДС", "без НДС", r"без ндс|ндс не облага|усн\b"),
        (
            "Коммунальные",
            "включены",
            r"коммунальн\w+[^.]{0,40}(?:включен|входят|в стоимост)|все включено",
        ),
        (
            "Коммунальные",
            "сверх ставки",
            r"коммунальн\w+[^.]{0,40}(?:отдельно|оплачива|не включ)|"
            r"\+\s*(?:ку|к/у|коммунал)",
        ),
    )
)


@dataclass(frozen=True)
class Feature:
    """Найденный признак с цитатой."""

    factor: str
    value: str
    quote: str


def _quote(text: str, match: re.Match[str], limit: int = 90) -> str:
    """Кусок текста вокруг находки — чтобы было видно, откуда взято."""
    start = max(0, match.start() - limit // 3)
    end = min(len(text), match.end() + limit)
    fragment = re.sub(r"\s+", " ", text[start:end]).strip()
    return ("…" if start else "") + fragment + ("…" if end < len(text) else "")


def extract_features(text: str) -> list[Feature]:
    """Найти признаки в тексте объявления."""
    if not text:
        return []
    found: list[Feature] = []
    for factor, value, pattern in RULES:
        match = pattern.search(text)
        if match is None:
            continue
        found.append(Feature(factor=factor, value=value, quote=_quote(text, match)))
    return found


def summarize(features: list[Feature], limit: int = 3) -> str:
    """Короткая строка для таблицы: «Отдельный вход: есть; Мебель: есть»."""
    if not features:
        return ""
    parts = []
    for feature in features[:limit]:
        parts.append(f"{feature.factor.lower()}: {feature.value}")
    if len(features) > limit:
        parts.append(f"ещё {len(features) - limit}")
    return "; ".join(parts)


def by_factor(features: list[Feature]) -> dict[str, str]:
    """Первый найденный признак по каждому фактору."""
    result: dict[str, str] = {}
    for feature in features:
        result.setdefault(feature.factor, feature.value)
    return result
