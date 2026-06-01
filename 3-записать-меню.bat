@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ========================================
echo  ШАГ 3: записать меню в файл 4
echo ========================================
echo.
echo  Перед этим:
echo    1-ввести-данные.xlsx  — JSON в жёлтой ячейке, Ctrl+S
echo    Закройте Excel (файлы 1 и 4)!
echo.
echo  Нажмите любую клавишу для записи...
echo.
pause

call "%~dp0ensure-deps.bat"
if errorlevel 1 pause & exit /b 1

where py >nul 2>&1 && (
  py -3 input_sync.py sync
) || (
  python input_sync.py sync
)

where py >nul 2>&1 && (
  py -3 menu_generator.py --from-file
) || (
  python menu_generator.py --from-file
)

if errorlevel 1 (
  pause
  exit /b 1
)

echo.
echo  Готово! Откройте 4-меню-на-неделю.xlsx и проверьте меню.
echo  Если всё ок — шаг 5: 5-составить-список-покупок.bat
echo.
pause
