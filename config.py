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
    str(Path(__file__).parent / 'MarketPower.xlsx')
)

# Названия вкладок в Excel
SHEET_ALL_MARKET = os.getenv('SHEET_ALL_MARKET', 'Весь рынок')
SHEET_BROAD_MARKET = os.getenv('SHEET_BROAD_MARKET', 'Широкий рынок')
SHEET_MOEX_INDEX = os.getenv('SHEET_MOEX_INDEX', 'Индекс Мосбиржи')

# Универсальная конфигурация для индексов и отраслевых секторов
# Каждая запись содержит:
# - sheet_name: название вкладки в Excel
# - use_index: использовать индекс (True) или все акции из TQBR (False)
# - index_name: код индекса на MOEX (если use_index=True)
# - description: описание для логов
MARKET_CONFIGS = [
    {
        'sheet_name': SHEET_ALL_MARKET,
        'use_index': False,
        'index_name': None,
        'description': 'Весь рынок (акции из режима TQBR)'
    },
    {
        'sheet_name': SHEET_BROAD_MARKET,
        'use_index': True,
        'index_name': 'MOEXBMI',
        'description': 'Широкий рынок (индекс MOEXBMI, 100 акций)'
    },
    {
        'sheet_name': SHEET_MOEX_INDEX,
        'use_index': True,
        'index_name': 'IMOEX',
        'description': 'Индекс Мосбиржи (индекс IMOEX)'
    },
    {
        'sheet_name': 'Нефть и газ',
        'use_index': True,
        'index_name': 'MOEXOG',
        'description': 'Нефть и газ (отраслевой индекс MOEXOG)'
    },
    {
        'sheet_name': 'Металлы и добыча',
        'use_index': True,
        'index_name': 'MOEXMM',
        'description': 'Металлы и добыча (отраслевой индекс MOEXMM)'
    },
    {
        'sheet_name': 'Электроэнергетика',
        'use_index': True,
        'index_name': 'MOEXEU',
        'description': 'Электроэнергетика (отраслевой индекс MOEXEU)'
    },
    {
        'sheet_name': 'Финансы',
        'use_index': True,
        'index_name': 'MOEXFN',
        'description': 'Финансы (отраслевой индекс MOEXFN)'
    },
    {
        'sheet_name': 'Потребительский',
        'use_index': True,
        'index_name': 'MOEXCN',
        'description': 'Потребительский сектор (отраслевой индекс MOEXCN)'
    },
    {
        'sheet_name': 'Телекоммуникации',
        'use_index': True,
        'index_name': 'MOEXTL',
        'description': 'Телекоммуникации (отраслевой индекс MOEXTL)'
    },
    {
        'sheet_name': 'Химия',
        'use_index': True,
        'index_name': 'MOEXCH',
        'description': 'Химия и нефтехимия (отраслевой индекс MOEXCH)'
    },
    {
        'sheet_name': 'Транспорт',
        'use_index': True,
        'index_name': 'MOEXTN',
        'description': 'Транспорт (отраслевой индекс MOEXTN)'
    },
    {
        'sheet_name': 'IT',
        'use_index': True,
        'index_name': 'MOEXIT',
        'description': 'Информационные технологии (отраслевой индекс MOEXIT)'
    },
    {
        'sheet_name': 'Строительство',
        'use_index': True,
        'index_name': 'MOEXRE',
        'description': 'Строительные компании (отраслевой индекс MOEXRE)'
    },
]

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

# Настройки Telegram
TELEGRAM_BOT_TOKEN = os.getenv('TELEGRAM_BOT_TOKEN')
TELEGRAM_CHANNEL_ID = os.getenv('TELEGRAM_CHANNEL_ID')

# Проверка наличия Telegram настроек
TELEGRAM_ENABLED = bool(TELEGRAM_BOT_TOKEN and TELEGRAM_CHANNEL_ID)

# Настройки планировщика (расписание запуска)
# Время указывается в формате "HH:MM" по московскому времени (Europe/Moscow)
SCHEDULE_ENABLED = os.getenv('SCHEDULE_ENABLED', 'false').lower() == 'true'

# Время отправки отчета (по умолчанию 00:00 МСК - ночью после торгового дня)
# Московская биржа: основная сессия 10:00-18:40, вечерняя 19:05-23:50
SCHEDULE_TIME = os.getenv('SCHEDULE_TIME', '00:00')

# Дни недели для запуска (0=Понедельник, 6=Воскресенье)
# По умолчанию только торговые дни (Пн-Пт)
SCHEDULE_WEEKDAYS = [0, 1, 2, 3, 4]

# Часовой пояс для планировщика
TIMEZONE = os.getenv('TIMEZONE', 'Europe/Moscow')

