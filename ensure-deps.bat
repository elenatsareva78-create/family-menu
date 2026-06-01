@echo off

setlocal

cd /d "%~dp0"



where py >nul 2>&1 && (

  set "PY=py -3"

) || (

  set "PY=python"

)



%PY% -c "import openpyxl" >nul 2>&1

if not errorlevel 1 exit /b 0



set "PIP_OPTS=--default-timeout=300 --retries=15 --no-cache-dir"



echo.

echo Устанавливаю openpyxl (интернет может быть медленным)...

echo.



echo [1/4] pypi.org, таймаут 5 мин...

%PY% -m pip install %PIP_OPTS% -r requirements.txt

if not errorlevel 1 goto :verify



echo.

echo [2/4] зеркало Tsinghua (Китай)...

%PY% -m pip install %PIP_OPTS% -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple --trusted-host pypi.tuna.tsinghua.edu.cn

if not errorlevel 1 goto :verify



echo.

echo [3/4] зеркало Aliyun (Китай)...

%PY% -m pip install %PIP_OPTS% -r requirements.txt -i https://mirrors.aliyun.com/pypi/simple/ --trusted-host mirrors.aliyun.com

if not errorlevel 1 goto :verify



echo.

echo [4/4] локальные файлы wheels\ (если скачали вручную)...

if exist "wheels\*.whl" (

  %PY% -m pip install %PIP_OPTS% wheels\*.whl

  if not errorlevel 1 goto :verify

)



echo.

echo ========================================

echo  НЕ УДАЛОСЬ СКАЧАТЬ openpyxl

echo ========================================

echo.

echo Попробуйте в cmd (любая команда, которая сработает):

echo   %PY% -m pip install openpyxl --default-timeout=300 --retries=15

echo.

echo Или офлайн:

echo   1. Создайте папку wheels в этой директории

echo   2. Скачайте .whl с телефона / другой сети:

echo      https://pypi.org/project/openpyxl/#files

echo      https://pypi.org/project/et-xmlfile/#files

echo   3. Положите файлы в wheels\

echo   4. Запустите 0-установить-программу.bat снова

echo.

exit /b 1



:verify

%PY% -c "import openpyxl; print('openpyxl установлен:', openpyxl.__version__)"

if errorlevel 1 (

  echo openpyxl импортируется с ошибкой.

  exit /b 1

)

exit /b 0

