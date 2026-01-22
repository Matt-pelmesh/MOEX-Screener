"""
Планировщик для автоматического запуска скринера рынка по расписанию
Запускает анализ рынка и отправку отчетов по времени закрытия торгового дня
"""

import logging
import time
from datetime import datetime
from typing import Callable

import schedule
import pytz

from config import (
    SCHEDULE_TIME,
    SCHEDULE_WEEKDAYS,
    TIMEZONE,
    SCHEDULE_ENABLED
)

logger = logging.getLogger(__name__)


class MarketScheduler:
    """Планировщик задач для скринера рынка"""
    
    def __init__(self, job_function: Callable, schedule_time: str = None, 
                 weekdays: list = None, timezone_str: str = None):
        """
        Инициализация планировщика
        
        Args:
            job_function: Функция, которую нужно запускать по расписанию
            schedule_time: Время запуска в формате "HH:MM" (по умолчанию из config)
            weekdays: Список дней недели для запуска (0=Пн, 6=Вс)
            timezone_str: Часовой пояс (по умолчанию из config)
        """
        self.job_function = job_function
        self.schedule_time = schedule_time or SCHEDULE_TIME
        self.weekdays = weekdays if weekdays is not None else SCHEDULE_WEEKDAYS
        self.timezone = pytz.timezone(timezone_str or TIMEZONE)
        
        logger.info(f"MarketScheduler инициализирован")
        logger.info(f"Время запуска: {self.schedule_time} ({timezone_str or TIMEZONE})")
        logger.info(f"Дни недели: {self._get_weekday_names()}")
    
    def _get_weekday_names(self) -> str:
        """Получить названия дней недели для логирования"""
        weekday_names = ['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс']
        return ', '.join([weekday_names[day] for day in self.weekdays])
    
    def _is_trading_day(self) -> bool:
        """
        Проверка, является ли текущий день торговым
        
        Returns:
            True если текущий день является торговым днём
        """
        now = datetime.now(self.timezone)
        return now.weekday() in self.weekdays
    
    def _job_wrapper(self):
        """
        Обертка для задачи с проверкой торгового дня
        """
        if not self._is_trading_day():
            logger.info(f"Сегодня не торговый день, пропускаем выполнение")
            return
        
        now = datetime.now(self.timezone)
        logger.info("="*60)
        logger.info(f"ЗАПУСК ЗАПЛАНИРОВАННОЙ ЗАДАЧИ")
        logger.info(f"Время: {now.strftime('%Y-%m-%d %H:%M:%S %Z')}")
        logger.info("="*60)
        
        try:
            self.job_function()
            logger.info("✓ Запланированная задача успешно выполнена")
        except Exception as e:
            logger.error(f"✗ Ошибка при выполнении запланированной задачи: {e}", exc_info=True)
    
    def setup_schedule(self):
        """
        Настройка расписания
        """
        logger.info(f"Настройка расписания: каждый день в {self.schedule_time}")
        
        # Планируем задачу на каждый день в указанное время
        # Проверка торгового дня выполняется внутри _job_wrapper
        schedule.every().day.at(self.schedule_time).do(self._job_wrapper)
        
        logger.info("✓ Расписание настроено")
        
        # Выводим информацию о следующем запуске
        next_run = schedule.next_run()
        if next_run:
            logger.info(f"Следующий запуск: {next_run.strftime('%Y-%m-%d %H:%M:%S')}")
    
    def run_once(self):
        """
        Запустить задачу один раз немедленно (для тестирования)
        """
        logger.info("Запуск задачи в ручном режиме...")
        try:
            self.job_function()
            logger.info("✓ Задача успешно выполнена")
            return True
        except Exception as e:
            logger.error(f"✗ Ошибка при выполнении задачи: {e}", exc_info=True)
            return False
    
    def start(self):
        """
        Запуск планировщика в бесконечном цикле
        """
        logger.info("\n" + "="*60)
        logger.info("ПЛАНИРОВЩИК ЗАПУЩЕН")
        logger.info("="*60)
        logger.info(f"Время: {datetime.now(self.timezone).strftime('%Y-%m-%d %H:%M:%S %Z')}")
        logger.info(f"Расписание: {self.schedule_time} каждый торговый день")
        logger.info(f"Торговые дни: {self._get_weekday_names()}")
        
        next_run = schedule.next_run()
        if next_run:
            logger.info(f"Следующий запуск: {next_run.strftime('%Y-%m-%d %H:%M:%S')}")
        
        logger.info("="*60)
        logger.info("Для остановки нажмите Ctrl+C")
        logger.info("="*60 + "\n")
        
        try:
            while True:
                schedule.run_pending()
                
                # Спим 60 секунд между проверками
                time.sleep(60)
                
        except KeyboardInterrupt:
            logger.info("\n" + "="*60)
            logger.info("Планировщик остановлен пользователем")
            logger.info("="*60)
        except Exception as e:
            logger.error(f"Критическая ошибка в планировщике: {e}", exc_info=True)
            raise


def run_scheduled_task():
    """
    Функция-обертка для запуска основной задачи скринера
    Эта функция будет вызываться планировщиком
    """
    from market_screener import MarketScreener
    from config import EXCEL_FILE_PATH
    
    try:
        logger.info("Запуск анализа рынка...")
        screener = MarketScreener(excel_path=EXCEL_FILE_PATH)
        screener.run()
        logger.info("✓ Анализ рынка завершен успешно")
        return True
    except Exception as e:
        logger.error(f"✗ Ошибка при анализе рынка: {e}", exc_info=True)
        return False


def main():
    """
    Главная функция для запуска планировщика
    """
    # Настройка логирования
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler('market_scheduler.log', encoding='utf-8'),
            logging.StreamHandler()
        ]
    )
    
    if not SCHEDULE_ENABLED:
        logger.warning("="*60)
        logger.warning("ПЛАНИРОВЩИК ОТКЛЮЧЕН В КОНФИГУРАЦИИ")
        logger.warning("="*60)
        logger.warning("Для включения установите SCHEDULE_ENABLED=true в .env файле")
        logger.warning("или запустите market_screener.py напрямую для ручного запуска")
        logger.warning("="*60)
        return 1
    
    try:
        # Создаем планировщик
        scheduler = MarketScheduler(
            job_function=run_scheduled_task,
            schedule_time=SCHEDULE_TIME,
            weekdays=SCHEDULE_WEEKDAYS,
            timezone_str=TIMEZONE
        )
        
        # Настраиваем расписание
        scheduler.setup_schedule()
        
        # Запускаем планировщик
        scheduler.start()
        
        return 0
        
    except Exception as e:
        logger.error(f"Критическая ошибка: {e}", exc_info=True)
        return 1


if __name__ == "__main__":
    exit(main())

