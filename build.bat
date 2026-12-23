@echo off
chcp 65001 >nul
setlocal

rem ============================================================
rem  Сборка LinkChecker.exe  (запускать на Windows)
rem  Нужен установленный Python 3.9+ с галочкой "Add to PATH".
rem ============================================================

cd /d "%~dp0"

where python >nul 2>&1
if errorlevel 1 (
    echo.
    echo [!] Python не найден. Установите его с python.org
    echo     и обязательно отметьте "Add python.exe to PATH".
    echo.
    pause
    exit /b 1
)

echo.
echo [1/4] Создаю рабочее окружение...
if not exist ".venv" (
    python -m venv .venv || goto :error
)

echo [2/4] Устанавливаю библиотеки...
call ".venv\Scripts\activate.bat" || goto :error
python -m pip install --upgrade pip --quiet
python -m pip install --quiet -r requirements.txt || goto :error
python -m pip install --quiet pyinstaller || goto :error

echo [3/4] Собираю LinkChecker.exe (это займёт 1-2 минуты)...
pyinstaller --noconfirm --clean --onefile --windowed ^
    --name LinkChecker ^
    --icon assets\icon.ico ^
    --hidden-import win32com.client ^
    --hidden-import pythoncom ^
    --hidden-import pywintypes ^
    --exclude-module numpy ^
    --exclude-module pandas ^
    --exclude-module matplotlib ^
    --exclude-module PIL ^
    main.py || goto :error

echo [4/4] Готово.
echo.
echo     Программа: "%cd%\dist\LinkChecker.exe"
echo     Этот файл можно скопировать на любой компьютер с Windows,
echo     Python на нём уже не нужен.
echo.
pause
exit /b 0

:error
echo.
echo [!] Сборка прервана. Текст ошибки — выше.
echo.
pause
exit /b 1
