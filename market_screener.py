"""
Главный скрипт для автоматического обновления данных в Excel-файле "Сила рынка.xlsx"
Получает данные через Tinkoff Invest API и рассчитывает рыночную статистику
"""

import logging
from datetime import datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional

import pandas as pd
from tinkoff_api_client import TinkoffAPIClient
from analytics_calculator import AnalyticsCalculator
from excel_manager import ExcelManager
from config import (
    TINKOFF_TOKEN,
    EXCEL_FILE_PATH,
    SHEET_ALL_MARKET,
    SHEET_BROAD_MARKET
)

# Настройка логирования
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('market_screener.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class MarketScreener:
    """Основной класс для обновления рыночных данных"""
    
    def __init__(self, token: str, excel_path: str):
        """
        Инициализация скринера
        
        Args:
            token: Токен для Tinkoff Invest API
            excel_path: Путь к Excel-файлу
        """
        self.api_client = TinkoffAPIClient(token)
        self.calculator = AnalyticsCalculator()
        self.excel_manager = ExcelManager(excel_path)
        logger.info("MarketScreener инициализирован")
    
    def get_previous_trading_day(self) -> datetime:
        """
        Получить предыдущий торговый день
        
        Returns:
            datetime: Дата предыдущего торгового дня
        """
        today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
        
        # Если сегодня понедельник, вернуть пятницу
        if today.weekday() == 0:  # Monday
            return today - timedelta(days=3)
        else:
            return today - timedelta(days=1)
    
    def process_stocks(self, tickers: List[str], previous_day: datetime) -> pd.DataFrame:
        """
        Обработка списка акций
        
        Args:
            tickers: Список тикеров
            previous_day: Дата предыдущего торгового дня
            
        Returns:
            DataFrame с результатами анализа
        """
        results = []
        total = len(tickers)
        
        logger.info(f"Начало обработки {total} акций...")
        
        for idx, ticker in enumerate(tickers, 1):
            try:
                logger.info(f"[{idx}/{total}] Обработка {ticker}")
                
                # Показываем прогресс каждые 10 акций
                if idx % 10 == 0:
                    print(f"Прогресс: {idx}/{total} ({idx/total*100:.1f}%)")
                
                # Получение исторических данных для расчета EMA
                # Берем 210 дней для надежного расчета EMA200
                start_date = previous_day - timedelta(days=300)
                historical_data = self.api_client.get_candles(
                    ticker=ticker,
                    from_date=start_date,
                    to_date=previous_day,
                    interval='day'
                )
                
                if historical_data.empty:
                    logger.warning(f"Нет данных для {ticker}")
                    continue
                
                # Расчет EMA
                ema_values = self.calculator.calculate_all_ema(historical_data)
                
                # Получение цены закрытия за предыдущий день
                last_close = historical_data.iloc[-1]['close']
                
                # Расчет изменения цены (по сравнению с позапрошлым днем)
                if len(historical_data) >= 2:
                    prev_close = historical_data.iloc[-2]['close']
                    price_change_pct = ((last_close - prev_close) / prev_close) * 100
                else:
                    price_change_pct = 0
                
                # Определение положения относительно EMA
                above_ema = self.calculator.check_above_ema(last_close, ema_values)
                
                results.append({
                    'ticker': ticker,
                    'close_price': last_close,
                    'price_change_pct': price_change_pct,
                    'above_ema10': above_ema['EMA10'],
                    'above_ema30': above_ema['EMA30'],
                    'above_ema50': above_ema['EMA50'],
                    'above_ema100': above_ema['EMA100'],
                    'above_ema200': above_ema['EMA200'],
                })
                
            except Exception as e:
                logger.error(f"Ошибка при обработке {ticker}: {e}")
                continue
        
        return pd.DataFrame(results)
    
    def calculate_market_statistics(self, df: pd.DataFrame) -> Dict:
        """
        Расчет рыночной статистики
        
        Args:
            df: DataFrame с данными по акциям
            
        Returns:
            Словарь с статистикой
        """
        total_stocks = len(df)
        
        if total_stocks == 0:
            return {}
        
        # Количество и процент акций выше каждого EMA
        stats = {
            'count_above_ema10': df['above_ema10'].sum(),
            'pct_above_ema10': (df['above_ema10'].sum() / total_stocks) * 100,
            'count_above_ema30': df['above_ema30'].sum(),
            'pct_above_ema30': (df['above_ema30'].sum() / total_stocks) * 100,
            'count_above_ema50': df['above_ema50'].sum(),
            'pct_above_ema50': (df['above_ema50'].sum() / total_stocks) * 100,
            'count_above_ema100': df['above_ema100'].sum(),
            'pct_above_ema100': (df['above_ema100'].sum() / total_stocks) * 100,
            'count_above_ema200': df['above_ema200'].sum(),
            'pct_above_ema200': (df['above_ema200'].sum() / total_stocks) * 100,
        }
        
        # Распределение по диапазонам изменения цены
        price_distribution = self.calculator.calculate_price_distribution(df['price_change_pct'])
        stats.update(price_distribution)
        
        # Дополнительные поля
        stats['total_stocks'] = total_stocks
        stats['total_growth'] = (stats['up_5_plus'] + stats['up_3_4'] + 
                                 stats['up_1_2'] + stats['up_0_1'])
        stats['total_decline'] = (stats['down_0_1'] + stats['down_1_2'] + 
                                  stats['down_3_4'] + stats['down_5_plus'])
        
        return stats
    
    def update_excel_sheet(self, sheet_name: str, date: datetime, limit: Optional[int] = None):
        """
        Обновление одной вкладки Excel
        
        Args:
            sheet_name: Название вкладки
            date: Дата данных
            limit: Ограничение количества акций (None = все)
        """
        logger.info(f"Обновление вкладки '{sheet_name}'")
        
        # Получение списка акций через API
        shares = self.api_client.get_all_russian_shares(limit=limit)
        
        if not shares:
            logger.error("Не удалось получить список акций")
            return
        
        tickers = [share['ticker'] for share in shares]
        logger.info(f"Получено {len(tickers)} акций для обработки")
        
        # Обработка акций
        df = self.process_stocks(tickers, date)
        
        if df.empty:
            logger.warning(f"Нет данных для обновления вкладки '{sheet_name}'")
            return
        
        # Расчет статистики
        stats = self.calculate_market_statistics(df)
        
        # Получение значений индексов (опционально)
        logger.info("Попытка получить значения индексов...")
        
        # RTSI (обычно работает)
        try:
            rtsi = self.api_client.get_index_value('RTSI', date)
            stats['imoex2'] = rtsi  # IMOEX2 = индекс РТС в Excel
            if rtsi:
                logger.info(f"✓ RTSI получен: {rtsi:.2f}")
            else:
                logger.warning("RTSI недоступен")
        except Exception as e:
            logger.warning(f"Не удалось получить RTSI: {e}")
            stats['imoex2'] = None
        
        # IMOEX (часто недоступен - расчетный индекс)
        try:
            imoex = self.api_client.get_index_value('IMOEX', date)
            stats['imoex'] = imoex
            if imoex:
                logger.info(f"✓ IMOEX получен: {imoex:.2f}")
            else:
                logger.info("IMOEX недоступен (это нормально - расчетный индекс)")
        except Exception as e:
            logger.info(f"IMOEX недоступен: {e}")
            stats['imoex'] = None
        
        # Добавление даты в формате DD.MM.YYYY
        stats['date'] = date.strftime('%d.%m.%Y')
        
        # Добавление новой строки в Excel
        self.excel_manager.insert_row_after_header(sheet_name, stats)
        logger.info(f"Вкладка '{sheet_name}' успешно обновлена")
    
    def run(self):
        """Запуск процесса обновления данных"""
        try:
            logger.info("Начало обновления данных")
            
            # Определение предыдущего торгового дня
            previous_day = self.get_previous_trading_day()
            logger.info(f"Предыдущий торговый день: {previous_day.strftime('%Y-%m-%d')}")
            
            # Обновление вкладки "Весь рынок" (~260 акций)
            self.update_excel_sheet(SHEET_ALL_MARKET, previous_day, limit=260)
            
            # Обновление вкладки "Широкий рынок" (99 акций)
            self.update_excel_sheet(SHEET_BROAD_MARKET, previous_day, limit=99)
            
            # Сохранение изменений
            self.excel_manager.save()
            logger.info("Все данные успешно обновлены и сохранены")
            
        except Exception as e:
            logger.error(f"Критическая ошибка: {e}", exc_info=True)
            raise
        finally:
            self.api_client.close()


def main():
    """Главная функция"""
    try:
        screener = MarketScreener(
            token=TINKOFF_TOKEN,
            excel_path=EXCEL_FILE_PATH
        )
        screener.run()
        print("✓ Данные успешно обновлены!")
        
    except Exception as e:
        print(f"✗ Ошибка: {e}")
        logger.error(f"Ошибка выполнения: {e}", exc_info=True)
        return 1
    
    return 0


if __name__ == "__main__":
    exit(main())

