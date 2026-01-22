"""
Скрипт для запуска планировщика автоматической отправки отчетов
Запускает планировщик, который будет выполнять анализ рынка по расписанию
"""

import sys
import logging
from pathlib import Path

# Добавляем текущую директорию в путь поиска модулей
sys.path.insert(0, str(Path(__file__).parent))

from scheduler import main

if __name__ == "__main__":
    exit(main())

