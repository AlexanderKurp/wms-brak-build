@echo off
chcp 65001 >nul
echo ==========================================
echo  Запуск WMS Брак (Python)
echo ==========================================
echo.

echo [1/2] Проверка библиотек...
pip show pandas openpyxl >nul 2>&1
if errorlevel 1 (
    echo Устанавливаем зависимости...
    pip install pandas openpyxl
)

echo.
echo [2/2] Запуск программы...
python wms_brak_app.py
