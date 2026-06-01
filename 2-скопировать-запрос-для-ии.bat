@echo off

chcp 65001 >nul

cd /d "%~dp0"

echo ========================================

echo  ШАГ 2: скопировать запрос для ИИ

echo ========================================

echo.

echo  1. Даты подставятся в файл 1 автоматически

echo  2. Откроется 2-скопировать-запрос-для-ии.txt

echo  3. Ctrl+A, Ctrl+C — вставьте в чат с ИИ

echo.



call "%~dp0ensure-deps.bat"

if errorlevel 1 goto :fail



echo.

echo  [1/3] Переименовываю старые файлы, если нужно...

where py >nul 2>&1 && (

  py -3 input_sync.py ensure

) || (

  python input_sync.py ensure

)



if not exist "4-меню-на-неделю.xlsx" (

  if exist "МЕНЮ НА НЕДЕЛЮ ИТОГ.xlsx" (

    echo  Переименовываю МЕНЮ НА НЕДЕЛЮ ИТОГ.xlsx ...

    ren "МЕНЮ НА НЕДЕЛЮ ИТОГ.xlsx" "4-меню-на-неделю.xlsx"

  )

)



if not exist "4-меню-на-неделю.xlsx" (

  echo.

  echo  НЕ НАЙДЕН файл 4-меню-на-неделю.xlsx

  echo  Скачайте таблицу из Google и положите в эту папку.

  echo  Имя файла должно быть: 4-меню-на-неделю.xlsx

  goto :fail

)



if not exist "1-ввести-данные.xlsx" (

  echo.

  echo  НЕ НАЙДЕН 1-ввести-данные.xlsx

  echo  Сначала запустите 1-ввести-данные.bat

  goto :fail

)



echo.

echo  [2/3] Подставляю даты и собираю запрос...

echo        Закройте Excel файл 1, если он открыт!

echo.

where py >nul 2>&1 && (

  py -3 input_sync.py prepare-request

) || (

  python input_sync.py prepare-request

)

if errorlevel 1 goto :fail



if not exist "2-скопировать-запрос-для-ии.txt" (

  echo.

  echo  Файл 2-скопировать-запрос-для-ии.txt не создан.

  goto :fail

)



echo.

echo  [3/3] Открываю txt для копирования...

start "" "2-скопировать-запрос-для-ии.txt"

echo.

echo  Готово! Ctrl+A, Ctrl+C — вставьте в чат.

echo  Ответ JSON — в файл 1, затем: 3-записать-меню.bat

echo.

pause

exit /b 0



:fail

echo.

echo  ОШИБКА. Частые причины:

echo  - Excel «1-ввести-данные.xlsx» открыт — закройте и запустите снова

echo  - нет файла 4-меню-на-неделю.xlsx в папке

echo  - не заполнены ОСТАТКИ в файле 1

echo  - Python не установлен — запустите 0-установить-программу.bat

echo.

pause

exit /b 1

