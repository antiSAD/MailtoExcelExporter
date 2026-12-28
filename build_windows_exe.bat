@echo off
setlocal
chcp 65001 >nul
title Сборка приложения Экспорт почты в Excel

cd /d "%~dp0"

echo ==========================================
echo   Экспорт почты в Excel - сборка EXE
echo ==========================================
echo.

if not exist "MailruExcelExporter.py" (
    echo ОШИБКА: Не найден MailruExcelExporter.py.
    echo Распакуйте все файлы ZIP в одну папку.
    pause
    exit /b 1
)
if not exist "app_icon.ico" (
    echo ОШИБКА: Не найден app_icon.ico.
    echo Распакуйте полный комплект ZIP.
    pause
    exit /b 1
)

set "PYTHON_CMD="
where py >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=py"

if not defined PYTHON_CMD (
    where python >nul 2>nul
    if not errorlevel 1 set "PYTHON_CMD=python"
)

if not defined PYTHON_CMD (
    echo ОШИБКА: Python не найден.
    echo Установите Python 3.10 или новее и включите добавление в PATH.
    pause
    exit /b 1
)

echo Используется:
%PYTHON_CMD% --version
if errorlevel 1 (
    echo ОШИБКА: Не удалось запустить Python.
    pause
    exit /b 1
)

echo.
echo Установка зависимостей...
%PYTHON_CMD% -m pip install --upgrade pip
if errorlevel 1 (
    echo ОШИБКА: Не удалось обновить pip.
    pause
    exit /b 1
)
%PYTHON_CMD% -m pip install --upgrade openpyxl pyinstaller
if errorlevel 1 (
    echo ОШИБКА: Не удалось установить зависимости.
    pause
    exit /b 1
)

echo.
echo Сборка EXE...
%PYTHON_CMD% -m PyInstaller --noconfirm --clean --onefile --windowed --name "Экспорт почты в Excel" --icon "app_icon.ico" --add-data "app_icon.ico;." --add-data "app_icon.png;." "MailruExcelExporter.py"
if errorlevel 1 (
    echo ОШИБКА: Сборка не завершилась. Проверьте сообщения выше.
    pause
    exit /b 1
)

if not exist "dist\Экспорт почты в Excel.exe" (
    echo ОШИБКА: EXE-файл не найден после сборки.
    pause
    exit /b 1
)

echo.
echo ГОТОВО!
echo Файл: "%~dp0dist\Экспорт почты в Excel.exe"
echo.
pause
endlocal
