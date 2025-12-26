@echo off
echo ============================================================
echo Запуск скринера российского фондового рынка (MOEX)
echo ============================================================
echo.

echo Запуск обновления данных...
echo.

python market_screener.py

if errorlevel 1 (
    echo.
    echo [ОШИБКА] Произошла ошибка при выполнении скрипта
    echo Проверьте файл market_screener.log для деталей
) else (
    echo.
    echo [OK] Данные успешно обновлены!
    echo Проверьте файл "MarketPower.xlsx"
)

echo.
pause
