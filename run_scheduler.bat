@echo off
chcp 65001 >nul
echo ====================================
echo   ПЛАНИРОВЩИК MARKET SCREENER
echo ====================================
echo.
echo Запуск планировщика автоматической отправки отчетов...
echo.
echo Планировщик будет запускать анализ рынка по расписанию.
echo Для остановки нажмите Ctrl+C
echo.
echo ====================================
echo.

REM Активируем виртуальное окружение, если оно существует
if exist "venv\Scripts\activate.bat" (
    echo Активация виртуального окружения...
    call venv\Scripts\activate.bat
)

REM Запускаем планировщик
python run_scheduler.py

REM Если произошла ошибка, показываем сообщение
if errorlevel 1 (
    echo.
    echo ====================================
    echo ОШИБКА при запуске планировщика!
    echo ====================================
    echo.
    echo Возможные причины:
    echo 1. Не установлены зависимости: запустите setup.bat
    echo 2. Не настроен .env файл: скопируйте env_template.txt в .env
    echo 3. SCHEDULE_ENABLED=false в .env: установите SCHEDULE_ENABLED=true
    echo.
    echo Проверьте файл market_scheduler.log для деталей
    echo.
    pause
    exit /b 1
)

pause

