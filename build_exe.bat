@echo off
chcp 65001 >nul
echo ==========================================
echo  Сборка WMS Брак в .exe
echo ==========================================
echo.

echo [1/3] Проверка установки PyInstaller...
pip show pyinstaller >nul 2>&1
if errorlevel 1 (
    echo PyInstaller не найден. Устанавливаем...
    pip install pyinstaller
)

echo.
echo [2/3] Сборка .exe файла...
pyinstaller --onefile --windowed --name "WMS_Брак_Объединение" --icon=NONE wms_brak_app.py

echo.
echo [3/3] Готово!
echo Файл находится в папке: dist\WMS_Брак_Объединение.exe
echo.
pause
