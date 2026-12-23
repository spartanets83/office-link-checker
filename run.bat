@echo off
chcp 65001 >nul
setlocal

rem Запуск программы без сборки .exe — чтобы быстро попробовать.
cd /d "%~dp0"

where python >nul 2>&1
if errorlevel 1 (
    echo [!] Python не найден. Установите его с python.org, отметив "Add to PATH".
    pause
    exit /b 1
)

if not exist ".venv" (
    echo Первый запуск: готовлю окружение...
    python -m venv .venv || goto :error
    call ".venv\Scripts\activate.bat"
    python -m pip install --quiet --upgrade pip
    python -m pip install --quiet -r requirements.txt || goto :error
) else (
    call ".venv\Scripts\activate.bat"
)

start "" pythonw main.py
exit /b 0

:error
echo [!] Не удалось подготовить окружение.
pause
exit /b 1
