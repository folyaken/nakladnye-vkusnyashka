@echo off
chcp 65001 >nul
rem ---------------------------------------------------------------
rem  Сборка программы в один файл Накладные.exe
rem  Запускать двойным кликом в папке с app.py (нужен Python 3.10+)
rem ---------------------------------------------------------------

echo [1/3] Устанавливаю зависимости...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto error

echo [2/3] Собираю .exe (это занимает 1-2 минуты)...
python -m PyInstaller --onefile --noconsole --name "Накладные" --clean app.py
if errorlevel 1 goto error

echo [3/3] Копирую справочник товаров рядом с .exe...
if exist products.xlsx copy /Y products.xlsx dist\products.xlsx >nul

echo.
echo ГОТОВО! Программа здесь: dist\Накладные.exe
echo Рядом с ней должен лежать файл products.xlsx
pause
exit /b 0

:error
echo.
echo Что-то пошло не так. Прочитайте сообщение выше.
pause
exit /b 1
