@echo off
rem Двойной щелчок открывает табло салона в браузере. Для Windows. Пока окно открыто, табло работает.
cd /d "%~dp0"
chcp 65001 >nul
where py >nul 2>nul
if not errorlevel 1 (
  py -3 tablo\server.py
  goto konec
)
where python >nul 2>nul
if not errorlevel 1 (
  python tablo\server.py
  goto konec
)
echo.
echo   На этом компьютере не найден Python.
echo   Откройте эту папку в Claude и напишите: "Табло не запускается" - Claude поможет поставить Python.
echo.
:konec
pause
