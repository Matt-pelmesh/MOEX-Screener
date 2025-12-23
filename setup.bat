@echo off
echo ============================================================
echo Установка зависимостей для скринера рынка
echo ============================================================
echo.

REM Проверка наличия Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [ОШИБКА] Python не найден!
    echo Установите Python 3.8+ с https://www.python.org/downloads/
    pause
    exit /b 1
)

echo [OK] Python найден
python --version

echo.
echo Установка зависимостей из requirements.txt...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

if errorlevel 1 (
    echo [ОШИБКА] Не удалось установить зависимости
    pause
    exit /b 1
)

echo.
echo ============================================================
echo [OK] Установка завершена!
echo ============================================================
echo.
echo Следующие шаги:
echo 1. Создайте файл .env с вашим токеном Tinkoff API
echo 2. Запустите test_connection.py для проверки подключения
echo 3. Запустите inspect_excel.py для проверки структуры Excel
echo 4. Запустите market_screener.py для обновления данных
echo.
pause

