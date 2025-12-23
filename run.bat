@echo off
echo ============================================================
echo Запуск скринера рынка
echo ============================================================
echo.

REM Проверка наличия .env файла
if not exist .env (
    echo [ОШИБКА] Файл .env не найден!
    echo.
    echo Создайте файл .env со следующим содержимым:
    echo TINKOFF_TOKEN=ваш_токен
    echo EXCEL_FILE_PATH=D:\Path\To\Your\Сила рынка.xlsx
    echo.
    pause
    exit /b 1
)

echo [OK] Конфигурация найдена
echo.
echo Запуск скрипта обновления данных...
echo.

python market_screener.py

if errorlevel 1 (
    echo.
    echo [ОШИБКА] Произошла ошибка при выполнении скрипта
    echo Проверьте файл market_screener.log для деталей
) else (
    echo.
    echo [OK] Данные успешно обновлены!
)

echo.
pause

