"""
Главный скрипт для автоматического обновления данных в Excel-файле "MarketPower.xlsx"
Получает данные через публичный API MOEX и рассчитывает рыночную статистику
"""

import logging
from datetime import datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional

import pandas as pd
from moex_api_client import MOEXAPIClient
from analytics_calculator import AnalyticsCalculator
from excel_manager import ExcelManager
from crossover_analyzer import CrossoverAnalyzer
from config import (
    EXCEL_FILE_PATH,
    SHEET_ALL_MARKET,
    SHEET_BROAD_MARKET,
    SHEET_MOEX_INDEX,
    MARKET_CONFIGS,
    TELEGRAM_BOT_TOKEN,
    TELEGRAM_CHANNEL_ID,
    TELEGRAM_ENABLED
)
from telegram_sender import send_market_report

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
    
    def __init__(self, excel_path: str):
        """
        Инициализация скринера
        
        Args:
            excel_path: Путь к Excel-файлу
        """
        self.api_client = MOEXAPIClient()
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
                # Берем 300 дней для надежного расчета EMA200
                start_date = previous_day - timedelta(days=300)
                historical_data = self.api_client.get_candles(
                    ticker=ticker,
                    from_date=start_date,
                    to_date=previous_day,
                    interval='day'
                )
                
                # Пропускаем только если совсем нет данных
                if historical_data.empty:
                    logger.warning(f"Нет данных для {ticker}")
                    continue
                
                # Расчет EMA (может вернуть None для некоторых периодов)
                ema_values = self.calculator.calculate_all_ema(historical_data, use_previous=False)
                
                # Получение цены закрытия за предыдущий день (последний день в данных)
                last_close = historical_data.iloc[-1]['close']
                
                # Расчет изменения цены (по сравнению с позапрошлым днем)
                if len(historical_data) >= 2:
                    prev_close = historical_data.iloc[-2]['close']
                    price_change_pct = ((last_close - prev_close) / prev_close) * 100
                else:
                    price_change_pct = 0
                
                # Определение положения относительно EMA (может вернуть None)
                above_ema = self.calculator.check_above_ema(last_close, ema_values)
                
                results.append({
                    'ticker': ticker,
                    'close_price': last_close,
                    'price_change_pct': price_change_pct,
                    'above_ema10': above_ema.get('EMA10'),
                    'above_ema30': above_ema.get('EMA30'),
                    'above_ema50': above_ema.get('EMA50'),
                    'above_ema100': above_ema.get('EMA100'),
                    'above_ema200': above_ema.get('EMA200'),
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
        # Учитываем только те акции, где EMA рассчитан (не None)
        stats = {}
        for period in [10, 30, 50, 100, 200]:
            col_name = f'above_ema{period}'
            # Фильтруем None значения (акции без достаточной истории для EMA)
            valid_data = df[col_name].dropna()
            # ИСПРАВЛЕНИЕ: Явно конвертируем в int перед суммированием, 
            # чтобы избежать проблемы с numpy.bool_ типом
            count = valid_data.astype(int).sum()
            # Процент рассчитываем от количества акций с рассчитанным EMA
            valid_count = len(valid_data)
            pct = (count / valid_count) * 100 if valid_count > 0 else 0
            
            # Детальное логирование для отладки
            none_count = df[col_name].isna().sum()
            logger.info(f"EMA{period}: всего акций={total_stocks}, с данными={valid_count}, без данных (None)={none_count}, выше EMA={int(count)} ({pct:.2f}%)")
            
            stats[f'count_above_ema{period}'] = int(count)
            stats[f'pct_above_ema{period}'] = pct
        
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
    
    def update_excel_sheet(self, sheet_name: str, date: datetime, use_index: bool = False, index_name: str = None):
        """
        Обновление одной вкладки Excel
        
        Args:
            sheet_name: Название вкладки
            date: Дата данных
            use_index: Использовать индекс для фильтрации акций
            index_name: Название индекса (MOEXBMI, IMOEX и т.д.)
        """
        logger.info(f"Обновление вкладки '{sheet_name}'")
        
        if use_index and index_name:
            # Получаем акции из указанного индекса
            logger.info(f"Получение состава индекса {index_name}...")
            tickers = self.api_client.get_index_constituents(index_name)
            
            if not tickers:
                logger.warning(f"Не удалось получить состав индекса {index_name}")
                return
                
            logger.info(f"Получено {len(tickers)} тикеров из индекса {index_name}")
        else:
            # Для "Весь рынок" - получаем акции из режима TQBR (основной режим торгов)
            logger.info("Получение акций из режима TQBR (основной режим торгов)...")
            shares = self.api_client.get_all_shares()  # Только TQBR
            
            if not shares:
                logger.error("Не удалось получить список акций")
                return
            
            tickers = [share['ticker'] for share in shares]
            logger.info(f"Получено {len(tickers)} акций из режима TQBR")
        
        # Обработка акций
        df = self.process_stocks(tickers, date)
        
        if df.empty:
            logger.warning(f"Нет данных для обновления вкладки '{sheet_name}'")
            return
        
        # Расчет статистики
        stats = self.calculate_market_statistics(df)
        
        # Получение значений индексов с изменениями
        logger.info("Получение данных по индексам...")
        
        # IMOEX - индекс Московской Биржи
        try:
            imoex_data = self.api_client.get_index_data('IMOEX', date)
            if imoex_data:
                stats['imoex'] = imoex_data['value']
                stats['imoex_change'] = imoex_data['change']
            else:
                logger.warning("IMOEX недоступен")
                stats['imoex'] = None
                stats['imoex_change'] = None
        except Exception as e:
            logger.warning(f"Ошибка получения IMOEX: {e}")
            stats['imoex'] = None
            stats['imoex_change'] = None
        
        # IMOEX2 - индекс Московской Биржи для всех торговых сессий
        # (утренняя + основная + вечерняя), в отличие от IMOEX (только основная сессия)
        try:
            imoex2_data = self.api_client.get_index_data('IMOEX2', date)
            if imoex2_data:
                stats['imoex2'] = imoex2_data['value']
                stats['imoex2_change'] = imoex2_data['change']
            else:
                logger.warning("IMOEX2 недоступен, используем IMOEX как fallback")
                # Fallback: если IMOEX2 недоступен, используем IMOEX
                # (значения очень близкие, разница обычно минимальная)
                if 'imoex' in stats and stats['imoex'] is not None:
                    stats['imoex2'] = stats['imoex']
                    stats['imoex2_change'] = stats['imoex_change']
                else:
                    stats['imoex2'] = None
                    stats['imoex2_change'] = None
        except Exception as e:
            logger.warning(f"Ошибка получения IMOEX2: {e}, используем IMOEX как fallback")
            # Fallback: если IMOEX2 недоступен, используем IMOEX
            if 'imoex' in stats and stats['imoex'] is not None:
                stats['imoex2'] = stats['imoex']
                stats['imoex2_change'] = stats['imoex_change']
            else:
                stats['imoex2'] = None
                stats['imoex2_change'] = None
        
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
            
            # Обновление всех вкладок на основе конфигурации
            for config in MARKET_CONFIGS:
                logger.info(f"\n{'='*60}")
                logger.info(f"Обработка: {config['description']}")
                logger.info(f"{'='*60}")
                
                self.update_excel_sheet(
                    sheet_name=config['sheet_name'],
                    date=previous_day,
                    use_index=config['use_index'],
                    index_name=config['index_name']
                )
            
            # Сохранение изменений
            self.excel_manager.save()
            logger.info("\n" + "="*60)
            logger.info("Все данные успешно обновлены и сохранены")
            logger.info("="*60)
            
            # Анализ пересечений скользящих средних
            logger.info("\n" + "="*60)
            logger.info("ЗАПУСК АНАЛИЗА ПЕРЕСЕЧЕНИЙ")
            logger.info("="*60)
            
            try:
                crossover_analyzer = CrossoverAnalyzer(EXCEL_FILE_PATH)
                crossover_analyzer.run()
                logger.info("✓ Анализ пересечений завершен успешно")
            except Exception as e:
                logger.error(f"Ошибка при анализе пересечений: {e}", exc_info=True)
                print(f"⚠ Предупреждение: не удалось выполнить анализ пересечений")
                # Продолжаем выполнение, не прерываем весь процесс
            
            # Отправка отчета в Telegram
            if TELEGRAM_ENABLED:
                logger.info("\n" + "="*60)
                logger.info("ОТПРАВКА ОТЧЕТА В TELEGRAM")
                logger.info("="*60)
                
                try:
                    success = send_market_report(
                        bot_token=TELEGRAM_BOT_TOKEN,
                        channel_id=TELEGRAM_CHANNEL_ID,
                        file_path=EXCEL_FILE_PATH,
                        date=previous_day
                    )
                    
                    if success:
                        logger.info("✓ Отчет успешно отправлен в Telegram канал")
                        print("✓ Отчет успешно отправлен в Telegram канал")
                    else:
                        logger.warning("⚠ Не удалось отправить отчет в Telegram")
                        print("⚠ Предупреждение: не удалось отправить отчет в Telegram")
                        
                except Exception as e:
                    logger.error(f"Ошибка при отправке отчета в Telegram: {e}", exc_info=True)
                    print(f"⚠ Предупреждение: не удалось отправить отчет в Telegram")
                    # Продолжаем выполнение, не прерываем весь процесс
            else:
                logger.info("Telegram отправка отключена (не заданы TELEGRAM_BOT_TOKEN или TELEGRAM_CHANNEL_ID)")
                print("ℹ Telegram отправка отключена (проверьте настройки в .env файле)")
            
        except Exception as e:
            logger.error(f"Критическая ошибка: {e}", exc_info=True)
            raise
        finally:
            self.api_client.close()


def main():
    """Главная функция"""
    try:
        screener = MarketScreener(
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

