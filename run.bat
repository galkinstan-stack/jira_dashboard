@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Запуск дашборда «Оценка качества оказания услуг»...
python app.py %*
pause
