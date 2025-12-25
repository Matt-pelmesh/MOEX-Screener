"""
Конфигурационный файл для скринера рынка
"""

import os
from pathlib import Path
from dotenv import load_dotenv

# Загрузка переменных окружения из .env файла
load_dotenv()

# Путь к Excel-файлу
EXCEL_FILE_PATH = os.getenv(
    'EXCEL_FILE_PATH',
    str(Path(__file__).parent / 'Сила рынка.xlsx')
)

# Названия вкладок в Excel
SHEET_ALL_MARKET = os.getenv('SHEET_ALL_MARKET', 'Весь рынок')
SHEET_BROAD_MARKET = os.getenv('SHEET_BROAD_MARKET', 'Широкий рынок')
SHEET_MOEX_INDEX = os.getenv('SHEET_MOEX_INDEX', 'Индекс Мосбиржи')

# Параметры EMA
EMA_PERIODS = [10, 30, 50, 100, 200]

# Параметры для работы с API
API_REQUEST_TIMEOUT = 30  # секунд
API_MAX_RETRIES = 3

# Параметры логирования
LOG_LEVEL = os.getenv('LOG_LEVEL', 'INFO')
LOG_FILE = 'market_screener.log'

# Торговые дни
# Определяет, какие дни считаются торговыми (0 = Понедельник, 6 = Воскресенье)
TRADING_DAYS = [0, 1, 2, 3, 4]  # Пн-Пт

# Маппинг переименованных тикеров (старый_тикер -> новый_тикер)
# Некоторые акции были переименованы на Мосбирже
TICKER_MAPPING = {
    'AGRO': 'RAGR',  # Русагро
    'FIXP': 'FIXR',  # Fix Price (переименован)
    'INGR': 'KFBA',  # Инград -> КФ Банк Авангард (переименование после реорганизации)
}

