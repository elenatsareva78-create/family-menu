@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Проверка доступных моделей Gemini...
python list_models.py
pause
