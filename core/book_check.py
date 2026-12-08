"""Автопроверка книги: пересчёт в LibreOffice и сверка с расчётом на Python.

Доработка 6 (навык ``raschet-soglasovanie``, скрипт ``proverit_formuly.py``).
Смысл: формулы книги должны давать те же числа, что программа посчитала
на Python. Проверка ничего не меняет в книге — она пересчитывает копию.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from dataclasses import dataclass

from openpyxl import load_workbook

#: Где обычно лежит LibreOffice.
SOFFICE_CANDIDATES = (
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
)

#: Что проверяем: ключ -> (лист, подпись в столбце A, столбец значения).
CHECKS = {
    "средневзвешенная цена": (
        "Сравнительный подход",
        "Средневзвешенная цена за м²",
        "C",
    ),
    "ориентир стоимости": ("Сравнительный подход", "Ориентир стоимости", "C"),
    "сумма весов аналогов": ("Сравнительный подход", "Сумма весов", "J"),
    "средняя ставка аренды": ("Аренда", "Средняя ставка за м² в месяц", "C"),
    "медиана доходности": ("Ставка капитализации", "Медиана валовой доходности", "C"),
    "ПВД": ("Доходный подход", "Годовой валовой доход (ПВД), ₽", "B"),
    "ЧОД": ("Доходный подход", "Чистый операционный доход (ЧОД), ₽", "B"),
    "стоимость доходного подхода": (
        "Доходный подход",
        "Стоимость доходного подхода, ₽",
        "B",
    ),
    "сумма весов подходов": ("Согласование", "Сумма весов", "B"),
    "ставка капитализации": (
        "Ставка капитализации",
        "Ставка капитализации K = медиана × ЧОД/ПВД",
        "C",
    ),
}


@dataclass(frozen=True)
class CheckResult:
    """Итог автопроверки."""

    ok: bool
    checks: int
    problems: tuple[str, ...]
    note: str


def find_soffice() -> str | None:
    """Путь к LibreOffice или None."""
    for path in SOFFICE_CANDIDATES:
        if os.path.exists(path):
            return path
    return shutil.which("soffice")


def recalculate(data: bytes) -> dict[str, object]:
    """Пересчитать книгу в LibreOffice и вернуть значения проверяемых ячеек."""
    soffice = find_soffice()
    if soffice is None:
        raise RuntimeError(
            "LibreOffice не найден — формулы проверить нечем."
        )

    with tempfile.TemporaryDirectory() as folder:
        source = os.path.join(folder, "книга.xlsx")
        with open(source, "wb") as fh:
            fh.write(data)
        out = os.path.join(folder, "пересчёт")
        os.makedirs(out, exist_ok=True)
        subprocess.run(
            [
                soffice,
                "--headless",
                "--calc",
                "--convert-to",
                "xlsx",
                "--outdir",
                out,
                source,
            ],
            check=True,
            capture_output=True,
            timeout=240,
        )
        converted = os.path.join(out, "книга.xlsx")
        book = load_workbook(converted, data_only=True)

        values: dict[str, object] = {}
        for key, (sheet_name, label, column) in CHECKS.items():
            sheet = book[sheet_name] if sheet_name in book.sheetnames else None
            if sheet is None:
                continue
            row = _find_row(sheet, label)
            if row is None:
                continue
            values[key] = sheet[f"{column}{row}"].value
        return values


def _find_row(sheet, label: str) -> int | None:
    """Строка, в столбце A которой стоит подпись (точное совпадение)."""
    for row in range(1, sheet.max_row + 1):
        if str(sheet.cell(row=row, column=1).value or "").strip() == label:
            return row
    return None


def check(data: bytes, expected: dict[str, float]) -> CheckResult:
    """Сверить формулы книги с ожидаемыми числами."""
    if find_soffice() is None:
        return CheckResult(
            ok=False,
            checks=0,
            problems=(),
            note=(
                "LibreOffice не найден — формулы не проверить. "
                "Откройте книгу в Excel и сверьте итог."
            ),
        )

    try:
        values = recalculate(data)
    except (subprocess.SubprocessError, OSError, RuntimeError) as exc:
        return CheckResult(
            ok=False,
            checks=0,
            problems=(),
            note=f"Не удалось пересчитать книгу: {exc}",
        )

    problems: list[str] = []
    checks = 0
    for key, want in expected.items():
        got = values.get(key)
        checks += 1
        if got is None or isinstance(got, str):
            problems.append(f"{key}: в книге «{got}», ждали {want}")
            continue
        limit = 1e-6 * max(1.0, abs(float(want)))
        if abs(float(got) - float(want)) > limit:
            problems.append(
                f"{key}: в книге {float(got):,.2f}, ждали {float(want):,.2f}"
            )

    return CheckResult(
        ok=not problems,
        checks=checks,
        problems=tuple(problems),
        note=f"Проверено значений: {checks}.",
    )


def main() -> int:
    """Печать пересчитанных значений (для проверки вручную)."""
    import sys

    if len(sys.argv) != 2:
        print("Использование: python -m core.book_check <файл.xlsx>")
        return 2
    data = open(sys.argv[1], "rb").read()
    for key, value in recalculate(data).items():
        print(f"  {key:32s} {value}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
