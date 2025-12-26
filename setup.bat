@echo off
echo ============================================================
echo Установка зависимостей для скринера рынка (MOEX API)
echo ============================================================
echo.

REM Проверка наличия Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [ОШИБКА] Python не найден!
    echo Установите Python 3.8+ с https://www.python.org/downloads/
    echo При установке отметьте "Add Python to PATH"
    pause
    exit /b 1
)

echo [OK] Python найден
python --version

echo.
echo Обновление pip...
python -m pip install --upgrade pip

echo.
echo Установка зависимостей из requirements.txt...
python -m pip install -r requirements.txt

if errorlevel 1 (
    echo.
    echo [ОШИБКА] Не удалось установить зависимости
    echo Попробуйте запустить от имени администратора
    pause
    exit /b 1
)

echo.
echo ============================================================
echo [OK] Установка завершена!
echo ============================================================
echo.
echo Установлены компоненты:
echo - pandas       (обработка данных)
echo - openpyxl     (работа с Excel)
echo - requests     (HTTP запросы к API MOEX)
echo - python-dotenv (переменные окружения)
echo.
echo Следующие шаги:
echo 1. Убедитесь, что файл "MarketPower.xlsx" находится в этой папке
echo 2. Запустите run.bat для обновления данных
echo 3. Или запустите: python market_screener.py
echo.
echo Примечание: API MOEX публичный, токен не требуется!
echo.
pause
