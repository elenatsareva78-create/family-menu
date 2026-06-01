@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ========================================
echo  МЕНЮ ЧЕРЕЗ GEMINI API (запасной путь)
echo ========================================
echo.
echo  Основной путь — см. ПОРЯДОК-ДЕЙСТВИЙ.txt
echo.
echo  1-ввести-данные.xlsx  -^>  2-скопировать-запрос-для-ии.bat
echo  -^>  3-записать-меню.bat  -^>  4-меню-на-неделю.xlsx
echo.
pause

if not exist "config.json" (
    echo  Нет config.json — скопируйте из config.json.example
    pause
    exit /b 1
)

call "%~dp0ensure-deps.bat"
if errorlevel 1 pause & exit /b 1

where py >nul 2>&1 && (
  py -3 menu_generator.py
) || (
  python menu_generator.py
)
if errorlevel 1 pause
