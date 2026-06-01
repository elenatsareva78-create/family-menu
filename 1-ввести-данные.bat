@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ========================================
echo  ШАГ 1: ввести данные
echo ========================================
echo.
echo  Откроется Excel: 1-ввести-данные.xlsx
echo  Пишите только в ЖЁЛТЫЕ ячейки.
echo.

call "%~dp0ensure-deps.bat"
if errorlevel 1 pause & exit /b 1

where py >nul 2>&1 && (
  py -3 input_sync.py ensure
) || (
  python input_sync.py ensure
)

if exist "4-меню-на-неделю.xlsx" (
  where py >nul 2>&1 && (
    py -3 input_sync.py update-dates
  ) || (
    python input_sync.py update-dates
  )
)

if not exist "1-ввести-данные.xlsx" (
  echo.
  echo  Файл 1-ввести-данные.xlsx не найден.
  echo  Если у вас остался 0-ввод-данных.xlsx — запустите этот bat ещё раз
  echo  или переименуйте вручную в 1-ввести-данные.xlsx
  pause
  exit /b 1
)

start "" "1-ввести-данные.xlsx"
