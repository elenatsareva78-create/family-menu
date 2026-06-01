@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Установка зависимостей (один раз)...
echo При медленном интернете установка может занять несколько минут.
echo.

call "%~dp0ensure-deps.bat"
if errorlevel 1 (
    echo.
    echo Ошибка установки. См. подсказки выше.
    pause
    exit /b 1
)

if not exist config.json copy config.json.example config.json

where py >nul 2>&1 && (
  py -3 input_sync.py ensure
) || (
  python input_sync.py ensure
)

echo.
echo Готово. Откройте ПОРЯДОК-ДЕЙСТВИЙ.txt
pause
