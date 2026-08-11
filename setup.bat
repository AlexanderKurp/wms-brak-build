@echo off
chcp 65001 >nul
echo Установка зависимостей...
pip install pandas openpyxl
echo.
echo Готово! Теперь можно запускать программу.
pause
