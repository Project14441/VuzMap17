@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Установка компонентов VuzMap...
py -3 -m pip install --upgrade pip
if errorlevel 1 goto error
py -3 -m pip install -r requirements.txt
if errorlevel 1 goto error
echo Сборка VuzMap.exe...
py -3 -m PyInstaller --noconfirm --clean --windowed --onefile --name VuzMap --add-data "data;data" --collect-all tkintermapview --collect-all geopy --collect-all openpyxl main.py
if errorlevel 1 goto error
echo.
echo ГОТОВО! Файл: dist\VuzMap.exe
pause
exit /b 0
:error
echo.
echo Ошибка сборки. Проверьте установку Python 3 и подключение к интернету.
pause
exit /b 1
