@echo off
chcp 65001 >nul
title Конвертер табеля

if "%~1"=="" (
    echo.
    echo   Перетащите присланный файл табеля .xlsx на этот значок.
    echo.
    pause
    exit /b
)

echo.
echo   Обрабатываю: %~nx1
echo.
python "%~dp0tabel_convert.py" "%~1"

if errorlevel 1 (
    echo.
    echo   Не получилось. Текст ошибки выше.
)
echo.
pause
