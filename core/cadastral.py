"""Нормализация и проверка кадастрового номера.

Правила из раздела «Шаг 1» технического задания:
    * убрать пробелы (включая неразрывные), табуляции, переводы строк;
    * символы «-», «/», «;», «.» заменить на двоеточие;
    * убрать повторные и крайние двоеточия.

Допущение: пробелы и другие пробельные символы заменяются на двоеточие,
а не удаляются. Иначе номер «63 01 0643004 365» склеился бы в
«63010643004365» и проверка № 5 из задания была бы невыполнима.
"""

from __future__ import annotations

import re

from core import errors

#: Разбор номера на четыре части. Шесть-семь цифр — квартал,
#: одна-четыре цифры — номер объекта.
CADASTRAL_PATTERN = re.compile(r"^(\d{2}):(\d{1,2}):(\d{6,7}):(\d{1,4})$")

#: Разделители, которые пользователь может ввести вместо двоеточия.
_SEPARATOR_TABLE = str.maketrans({"-": ":", "/": ":", ";": ":", ".": ":"})

_WHITESPACE = re.compile(r"\s+")
_REPEATED_COLONS = re.compile(r":{2,}")


class CadastralNumberError(ValueError):
    """Ошибка ввода кадастрового номера с готовым текстом для экрана."""


def normalize(raw: str) -> str:
    """Привести ввод к виду «XX:XX:XXXXXX(X):X(X)(X)(X)».

    Пустая строка вызывает ``CadastralNumberError`` с текстом
    «Введите кадастровый номер объекта.».
    """
    text = (raw or "").strip()
    if not text:
        raise CadastralNumberError(errors.EMPTY)

    # Допущение: пробельные символы — это разделители частей номера.
    text = _WHITESPACE.sub(":", text)
    text = text.translate(_SEPARATOR_TABLE)
    text = _REPEATED_COLONS.sub(":", text).strip(":")
    return text


def validate(normalized: str) -> str:
    """Проверить формат номера и код региона (01–99)."""
    match = CADASTRAL_PATTERN.match(normalized)
    if match is None:
        raise CadastralNumberError(errors.BAD_FORMAT)

    region = int(match.group(1))
    if not 1 <= region <= 99:
        raise CadastralNumberError(errors.region_not_found(match.group(1)))

    return normalized


def normalize_and_validate(raw: str) -> str:
    """Нормализовать и проверить ввод одной операцией."""
    return validate(normalize(raw))
