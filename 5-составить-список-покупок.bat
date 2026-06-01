@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ========================================
echo  ШАГ 5: составить список покупок
echo ========================================
echo.
echo  Запускайте ТОЛЬКО если меню в файле 4 вас устраивает.
echo  (отдельной кнопки «меню OK» нет — вы сами решаете)
echo.

call "%~dp0ensure-deps.bat"
if errorlevel 1 pause & exit /b 1

where py >nul 2>&1 && (
  py -3 menu_generator.py --pokupki
) || (
  python menu_generator.py --pokupki
)

if errorlevel 1 pause
