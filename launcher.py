"""Запуск программы «Помощник оценщика».

Проверяет Python, создаёт credentials.toml, проверяет уже запущенный
Streamlit, при необходимости запускает его без консоли и открывает браузер.
"""

from __future__ import annotations

import os
import shlex
import shutil
import socket
import subprocess
import sys
import time
import urllib.error
import urllib.request
import webbrowser
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
APP_PATH = BASE_DIR / "app.py"
LOG_PATH = BASE_DIR / "appraiser.log"
#: Вывод самого Streamlit пишем отдельно: раньше он шёл в appraiser.log
#: и перекрывал записи нашего логгера на Windows (доработка 6).
SERVER_LOG_PATH = BASE_DIR / "streamlit.log"
PYTHON_URL = "https://www.python.org/downloads/"
SHORTCUT_DESCRIPTION = (
    "Помощник оценщика: карточка объекта, аналоги, аренда и книга Excel"
)
PORTS = (8501, 8502, 8503)
HEALTH_TIMEOUT = 30.0

STATUS_PYTHON = "Проверяю Python…"
STATUS_ALREADY = "Программа уже запущена, открываю браузер…"
STATUS_STARTING = "Запускаю программу…"
STATUS_BROWSER = "Открываю браузер…"
STATUS_DONE = (
    "Готово. Окно запуска можно закрыть, программа продолжает работать."
)
STATUS_NO_PYTHON = "Python не найден. Установите Python 3.11 или новее"


def status(message: str) -> None:
    """Показать статус по-русски и записать его в лог."""
    print(message, flush=True)
    try:
        with LOG_PATH.open("a", encoding="utf-8") as log:
            log.write(
                f"{datetime.now():%d.%m.%Y %H:%M:%S} {message}\n"
            )
    except OSError:
        pass


def _run(command: list[str], timeout: float = 10.0) -> int | None:
    try:
        result = subprocess.run(
            command,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=timeout,
        )
    except (OSError, subprocess.SubprocessError):
        return None
    return result.returncode


def _version_supported(python: Path) -> bool:
    code = (
        "import sys; "
        "raise SystemExit(0 if sys.version_info >= (3, 11) else 1)"
    )
    return _run([str(python), "-c", code]) == 0


def has_dependencies(python: str) -> bool:
    probe = "import streamlit, requests, openpyxl, docx"
    return _run([python, "-c", probe], timeout=30.0) == 0


def detect_python() -> str | None:
    """Найти Python 3.11+; предпочесть окружение, где есть Streamlit."""
    candidates: list[Path] = [
        BASE_DIR / ".venv" / "bin" / "python",
        BASE_DIR / ".venv" / "Scripts" / "python.exe",
        Path(sys.executable),
    ]
    for name in ("python3", "python"):
        found = shutil.which(name)
        if found:
            candidates.append(Path(found))

    seen: set[str] = set()
    fallback: str | None = None
    for candidate in candidates:
        key = str(candidate)
        if key in seen:
            continue
        seen.add(key)
        if not candidate.is_file() or not _version_supported(candidate):
            continue
        if fallback is None:
            fallback = key
        if has_dependencies(key):
            return key
    return fallback


def ensure_credentials(home: Path | None = None) -> Path:
    """Создать ~/.streamlit/credentials.toml, чтобы Streamlit не спрашивал почту."""
    base = Path(home) if home is not None else Path.home()
    path = base / ".streamlit" / "credentials.toml"
    if path.exists():
        return path
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text('[general]\nemail = ""\n', encoding="utf-8")
    except OSError:
        status(
            "Не удалось создать credentials.toml; "
            "Streamlit может спросить почту."
        )
    return path


def health(port: int) -> bool:
    """Проверить GET /_stcore/health: ответ «ok» означает работающий Streamlit."""
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open(
            f"http://127.0.0.1:{port}/_stcore/health",
            timeout=1.5,
        ) as response:
            body = response.read().strip().lower()
            return response.status == 200 and body == b"ok"
    except (urllib.error.URLError, OSError, ValueError):
        return False


def port_free(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            sock.bind(("127.0.0.1", port))
        except OSError:
            return False
    return True


def find_running_port() -> int | None:
    for port in PORTS:
        if health(port):
            return port
    return None


def find_free_port() -> int | None:
    for port in PORTS:
        if port_free(port):
            return port
    return None


def start_server(python: str, port: int) -> subprocess.Popen:
    command = [
        python,
        "-m",
        "streamlit",
        "run",
        str(APP_PATH),
        "--server.headless",
        "true",
        "--server.address",
        "127.0.0.1",
        "--server.port",
        str(port),
    ]
    environment = os.environ.copy()
    environment["STREAMLIT_SERVER_HEADLESS"] = "true"
    environment["STREAMLIT_BROWSER_GATHER_USAGE_STATS"] = "false"

    kwargs: dict = {}
    if os.name == "nt":
        flags = 0
        for name in ("CREATE_NO_WINDOW", "DETACHED_PROCESS"):
            flags |= getattr(subprocess, name, 0)
        kwargs["creationflags"] = flags
    else:
        kwargs["start_new_session"] = True

    try:
        log = SERVER_LOG_PATH.open("ab")
    except OSError:
        log = subprocess.DEVNULL

    try:
        process = subprocess.Popen(
            command,
            cwd=str(BASE_DIR),
            stdout=log,
            stderr=subprocess.STDOUT,
            env=environment,
            **kwargs,
        )
    finally:
        if log is not subprocess.DEVNULL:
            log.close()
    return process


def wait_for_health(
    process: subprocess.Popen,
    port: int,
    timeout: float = HEALTH_TIMEOUT,
) -> bool:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if health(port):
            return True
        if process.poll() is not None:
            return False
        time.sleep(0.5)
    return False


def open_url(url: str) -> bool:
    try:
        opened = webbrowser.open(url)
    except Exception:
        opened = False
    if not opened:
        print(f"Откройте в браузере вручную: {url}", flush=True)
    return opened


def create_desktop_shortcut(desktop: Path | None = None) -> Path | None:
    """Создать ярлык на рабочем столе, если его ещё нет."""
    if sys.platform == "darwin":
        return _mac_shortcut(desktop)
    if os.name == "nt":
        return _windows_shortcut(desktop)
    return None


def _mac_shortcut(desktop: Path | None) -> Path | None:
    target = BASE_DIR / "start_mac.command"
    if not target.is_file():
        return None

    desktop_dir = Path(desktop) if desktop is not None else Path.home() / "Desktop"
    if not desktop_dir.is_dir():
        return None

    shortcut = desktop_dir / "start_mac.command"
    if shortcut.exists():
        return shortcut

    content = f"#!/bin/bash\nexec {shlex.quote(str(target))}\n"
    try:
        shortcut.write_text(content, encoding="utf-8")
        shortcut.chmod(0o755)
    except OSError:
        status("Не удалось создать ярлык на рабочем столе.")
        return None

    status(f"Ярлык на рабочем столе: {shortcut}")
    return shortcut


def _ps_quote(value: str) -> str:
    return "'" + str(value).replace("'", "''") + "'"


def _windows_shortcut(desktop: Path | None) -> Path | None:
    target = BASE_DIR / "start_windows.bat"
    # Отдельный файл иконки для ярлыка: при замене того же файла Windows
    # не обновляет кэш значков и ярлык остаётся «пустым» (доработка 8).
    icon = BASE_DIR / "assets" / "icon_shortcut.ico"
    if not icon.is_file():
        icon = BASE_DIR / "assets" / "icon.ico"
    if not target.is_file():
        return None

    if desktop is not None:
        path_expression = (
            f"Join-Path {_ps_quote(str(desktop))} 'Помощник оценщика.lnk'"
        )
    else:
        path_expression = (
            "Join-Path ([Environment]::GetFolderPath('Desktop')) "
            "'Помощник оценщика.lnk'"
        )

    script = (
        f"$path = {path_expression};"
        "$ws = New-Object -ComObject WScript.Shell;"
        "$s = $ws.CreateShortcut($path);"
        f"$s.TargetPath = {_ps_quote(str(target))};"
        f"$s.WorkingDirectory = {_ps_quote(str(BASE_DIR))};"
        f"$s.IconLocation = {_ps_quote(str(icon))};"
        f"$s.Description = {_ps_quote(SHORTCUT_DESCRIPTION)};"
        # Окно запуска свёрнуто: на столе ярлык ведёт себя как программа,
        # а не как консоль. Затем — сброс кэша значков Windows.
        "$s.WindowStyle = 7;"
        "$s.Save();"
        "ie4uinit.exe -show;"
    )
    try:
        result = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                script,
            ],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=20,
        )
    except (OSError, subprocess.SubprocessError):
        status("Не удалось создать ярлык на рабочем столе.")
        return None

    if result.returncode != 0:
        status("Не удалось создать ярлык на рабочем столе.")
        return None
    status("Ярлык «Помощник оценщика» создан на рабочем столе.")
    return None


def main() -> int:
    status(STATUS_PYTHON)

    python = detect_python()
    if python is None:
        print(STATUS_NO_PYTHON, flush=True)
        print(PYTHON_URL, flush=True)
        open_url(PYTHON_URL)
        return 1

    if not has_dependencies(python):
        status(
            "Не установлены зависимости. Выполните: "
            "python -m pip install -r requirements.txt"
        )
        return 1

    ensure_credentials()
    create_desktop_shortcut()

    running_port = find_running_port()
    if running_port is not None:
        status(STATUS_ALREADY)
        open_url(f"http://127.0.0.1:{running_port}")
        return 0

    port = find_free_port()
    if port is None:
        status(
            "Не удалось запустить программу: порты 8501–8503 заняты."
        )
        return 1

    status(STATUS_STARTING)
    process = start_server(python, port)
    if not wait_for_health(process, port):
        status(
            "Не удалось запустить программу. "
            "Подробности в файле appraiser.log."
        )
        return 1

    status(STATUS_BROWSER)
    open_url(f"http://127.0.0.1:{port}")
    status(STATUS_DONE)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
