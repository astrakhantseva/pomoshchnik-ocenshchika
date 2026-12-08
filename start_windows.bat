@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

set "PYTHON="
if exist ".venv\Scripts\python.exe" set "PYTHON=.venv\Scripts\python.exe"
if not defined PYTHON (
    where python >nul 2>&1 && set "PYTHON=python"
)
if not defined PYTHON (
    where py >nul 2>&1 && set "PYTHON=py -3"
)

if not defined PYTHON (
    call :no_python
    exit /b 1
)

%PYTHON% -c "import sys; raise SystemExit(0 if sys.version_info >= (3,11) else 1)" >nul 2>&1
if errorlevel 1 (
    call :no_python
    exit /b 1
)

%PYTHON% launcher.py
if errorlevel 1 (
    echo.
    echo Программа не запустилась. Подробности в файле appraiser.log.
    pause
    exit /b 1
)

echo.
echo Окно можно закрыть, программа продолжает работать.
timeout /t 5 >nul
endlocal
exit /b 0

:no_python
echo Python не найден. Установите Python 3.11 или новее
echo https://www.python.org/downloads/
start "" "https://www.python.org/downloads/"
pause
exit /b 1
