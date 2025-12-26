"""
Модуль для анализа пересечений скользящих средних (EMA crossovers)
Заполняет вкладку "Пересечения" в Excel файле
"""

import logging
from datetime import datetime, timedelta
from typing import Dict, List, Optional, Tuple
from pathlib import Path
import pytz

import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Side

from moex_api_client import MOEXAPIClient
from analytics_calculator import AnalyticsCalculator
from config import EMA_PERIODS

logger = logging.getLogger(__name__)


class CrossoverAnalyzer:
    """Анализатор пересечений скользящих средних"""
    
    CHECKMARK = "✓"  # Символ для обозначения пересечения
    
    # Стиль границ для ячеек (все границы - тонкая черная линия)
    BORDER_STYLE = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )
    
    def __init__(self, excel_path: str):
        """
        Инициализация анализатора
        
        Args:
            excel_path: Путь к Excel-файлу
        """
        self.excel_path = Path(excel_path)
        self.api_client = MOEXAPIClient()
        self.calculator = AnalyticsCalculator()
        
        if not self.excel_path.exists():
            raise FileNotFoundError(f"Excel-файл не найден: {excel_path}")
        
        logger.info("CrossoverAnalyzer инициализирован")
    
    def get_previous_trading_day(self) -> datetime:
        """
        Получить предыдущий торговый день с учетом времени начала торгов
        
        Торговая сессия на MOEX: 10:00-19:00 MSK
        
        Логика:
        - Если текущее время MSK < 10:00: торговый день еще не начался,
          последняя свеча [-1] это вчерашний закрытый день
        - Если текущее время MSK >= 10:00: торговый день начался,
          последняя свеча [-1] это сегодняшний частично заполненный день (не используем)
        
        Всегда используем индексы [-1, -2] для анализа закрытых свечей
        
        Returns:
            datetime: Дата для запроса данных (всегда сегодня, чтобы получить последние свечи)
        """
        # Получаем текущее время в часовом поясе Москвы
        msk_tz = pytz.timezone('Europe/Moscow')
        now_msk = datetime.now(msk_tz)
        
        logger.info(f"Текущее время MSK: {now_msk.strftime('%Y-%m-%d %H:%M:%S')}")
        
        # Определяем, началась ли торговая сессия
        trading_session_started = now_msk.hour >= 10
        
        today = now_msk.replace(hour=0, minute=0, second=0, microsecond=0, tzinfo=None)
        
        if trading_session_started:
            # Торговая сессия началась (>= 10:00 MSK)
            logger.info("Торговая сессия началась (>= 10:00 MSK)")
            logger.info("Используем свечи с индексами [-1, -2]: вчера и позавчера")
        else:
            # Торговая сессия еще не началась (< 10:00 MSK)
            logger.info("Торговая сессия еще не началась (< 10:00 MSK)")
            logger.info("Используем свечи с индексами [-1, -2]: позавчера и позапрошлый день")
        
        # Возвращаем сегодняшнюю дату для запроса (получим все свечи до текущего момента)
        logger.info(f"Дата запроса данных: {today.strftime('%Y-%m-%d')}")
        
        return today
    
    def check_crossover(
        self, 
        price_today: float, 
        price_yesterday: float, 
        ema_today: float, 
        ema_yesterday: float
    ) -> Tuple[bool, bool]:
        """
        Проверить пересечение цены и EMA
        
        Args:
            price_today: Цена закрытия сегодня (t)
            price_yesterday: Цена закрытия вчера (t-1)
            ema_today: Значение EMA сегодня (t)
            ema_yesterday: Значение EMA вчера (t-1)
            
        Returns:
            Tuple[bool, bool]: (пересечение_снизу_вверх, пересечение_сверху_вниз)
        """
        # Long: Close(t) > EMA(t) AND Close(t-1) <= EMA(t-1)
        crossover_long = (price_today > ema_today) and (price_yesterday <= ema_yesterday)
        
        # Short: Close(t) < EMA(t) AND Close(t-1) >= EMA(t-1)
        crossover_short = (price_today < ema_today) and (price_yesterday >= ema_yesterday)
        
        return crossover_long, crossover_short
    
    def analyze_ticker_crossovers(
        self, 
        ticker: str, 
        analysis_date: datetime
    ) -> Optional[Dict]:
        """
        Анализ пересечений для одного тикера
        
        Args:
            ticker: Тикер акции
            analysis_date: Дата для запроса данных
            
        Returns:
            Dict с результатами анализа или None при ошибке
        """
        try:
            # Получаем исторические данные (300 дней для надежного расчета EMA200)
            start_date = analysis_date - timedelta(days=300)
            historical_data = self.api_client.get_candles(
                ticker=ticker,
                from_date=start_date,
                to_date=analysis_date,
                interval='day'
            )
            
            if historical_data.empty or len(historical_data) < 2:
                logger.warning(f"Недостаточно данных для {ticker}")
                return None
            
            # Проверяем, что последняя дата близка к дате анализа
            # (дата является индексом DataFrame)
            last_date = historical_data.index[-1].date()
            days_diff = (analysis_date.date() - last_date).days
            
            if days_diff > 7:  # Более недели разницы - данные устарели
                logger.warning(
                    f"{ticker}: последняя дата в данных {last_date} слишком старая "
                    f"(разница {days_diff} дней от {analysis_date.date()})"
                )
                # Продолжаем анализ с доступными данными
            
            result = {'ticker': ticker}
            
            # Анализируем каждый период EMA
            for period in EMA_PERIODS:
                # Пропускаем, если недостаточно данных
                if len(historical_data) < period + 1:
                    result[f'long_ema{period}'] = False
                    result[f'short_ema{period}'] = False
                    continue
                
                # Рассчитываем EMA для всей истории
                ema_series = self.calculator.calculate_ema(historical_data['close'], period)
                
                # Всегда используем индексы [-1, -2] для последних закрытых свечей
                price_today = historical_data.iloc[-1]['close']
                price_yesterday = historical_data.iloc[-2]['close']
                ema_today = ema_series.iloc[-1]
                ema_yesterday = ema_series.iloc[-2]
                
                # Проверяем пересечения
                long_cross, short_cross = self.check_crossover(
                    price_today, price_yesterday, ema_today, ema_yesterday
                )
                
                result[f'long_ema{period}'] = long_cross
                result[f'short_ema{period}'] = short_cross
                
                # Логируем пересечения
                if long_cross:
                    logger.info(f"{ticker}: пересечение снизу вверх EMA{period}")
                if short_cross:
                    logger.info(f"{ticker}: пересечение сверху вниз EMA{period}")
            
            return result
            
        except Exception as e:
            logger.error(f"Ошибка при анализе {ticker}: {e}", exc_info=True)
            return None
    
    def analyze_all_crossovers(self, analysis_date: datetime) -> Tuple[pd.DataFrame, Optional[datetime]]:
        """
        Анализ пересечений для всех акций широкого рынка
        
        Args:
            analysis_date: Дата для запроса данных
            
        Returns:
            Tuple[DataFrame, datetime]: (результаты анализа, дата последней свечи)
        """
        # Получаем список акций из индекса MOEXBMI (широкий рынок)
        logger.info("Получение состава индекса MOEXBMI (Широкий рынок)...")
        tickers = self.api_client.get_index_constituents('MOEXBMI')
        
        if not tickers:
            logger.error("Не удалось получить состав индекса MOEXBMI")
            return pd.DataFrame(), None
        
        logger.info(f"Получено {len(tickers)} акций из индекса MOEXBMI")
        
        results = []
        total = len(tickers)
        last_candle_date = None
        
        for idx, ticker in enumerate(tickers, 1):
            logger.info(f"[{idx}/{total}] Анализ {ticker}")
            
            # Показываем прогресс каждые 10 акций
            if idx % 10 == 0:
                print(f"Прогресс: {idx}/{total} ({idx/total*100:.1f}%)")
            
            # Получаем данные для первого тикера для определения даты
            if idx == 1:
                temp_data = self.api_client.get_candles(
                    ticker=ticker,
                    from_date=analysis_date - timedelta(days=10),
                    to_date=analysis_date,
                    interval='day'
                )
                if not temp_data.empty:
                    last_candle_date = temp_data.index[-1]
                    logger.info(f"Дата последней свечи: {last_candle_date.strftime('%Y-%m-%d')}")
            
            result = self.analyze_ticker_crossovers(ticker, analysis_date)
            if result:
                results.append(result)
        
        return pd.DataFrame(results), last_candle_date
    
    def clear_crossover_sheet(self, workbook):
        """
        Очистить вкладку "Пересечения" (данные начиная с 3-й строки и ячейку A1)
        
        Args:
            workbook: Объект workbook openpyxl
        """
        sheet_name = "Пересечения"
        
        if sheet_name not in workbook.sheetnames:
            logger.error(f"Вкладка '{sheet_name}' не найдена")
            return
        
        sheet = workbook[sheet_name]
        
        # Очищаем ячейку A1 (дата)
        sheet['A1'].value = None
        
        # Удаляем все строки начиная с 3-й
        max_row = sheet.max_row
        if max_row >= 3:
            sheet.delete_rows(3, max_row - 2)
            logger.info(f"Очищено {max_row - 2} строк в вкладке '{sheet_name}'")
    
    def write_crossovers_to_excel(self, df: pd.DataFrame, last_candle_date: Optional[datetime]):
        """
        Записать результаты анализа пересечений в Excel
        
        Args:
            df: DataFrame с результатами анализа
            last_candle_date: Дата последней анализируемой свечи
        """
        if df.empty:
            logger.warning("Нет данных для записи")
            return
        
        try:
            workbook = load_workbook(self.excel_path)
            sheet_name = "Пересечения"
            
            if sheet_name not in workbook.sheetnames:
                logger.error(f"Вкладка '{sheet_name}' не найдена в файле")
                workbook.close()
                return
            
            # Очищаем старые данные
            self.clear_crossover_sheet(workbook)
            
            sheet = workbook[sheet_name]
            
            # Записываем дату последней анализируемой свечи
            if last_candle_date:
                date_str = last_candle_date.strftime('%d.%m.%Y')
            else:
                # Fallback: используем текущую дату минус 1 день
                date_str = (datetime.now() - timedelta(days=1)).strftime('%d.%m.%Y')
            
            sheet['A1'] = date_str
            sheet['A1'].border = self.BORDER_STYLE  # Применяем границы к ячейке с датой
            logger.info(f"Дата '{date_str}' записана в ячейку A1")
            
            # Получаем заголовки (строка 2)
            headers = []
            for cell in sheet[2]:
                if cell.value:
                    headers.append(cell.value)
                else:
                    break
            
            logger.info(f"Найдено {len(headers)} заголовков: {headers}")
            
            # Создаем маппинг по фиксированным позициям столбцов
            # Структура вкладки "Пересечения":
            # A: Тикер
            # B-F: Long пересечения (EMA10, 30, 50, 100, 200)
            # G-K: Short пересечения (EMA10, 30, 50, 100, 200)
            header_mapping = {
                'ticker': 1,  # Столбец A
                # Long пересечения (снизу вверх)
                'long_ema10': 2,   # Столбец B
                'long_ema30': 3,   # Столбец C
                'long_ema50': 4,   # Столбец D
                'long_ema100': 5,  # Столбец E
                'long_ema200': 6,  # Столбец F
                # Short пересечения (сверху вниз)
                'short_ema10': 7,  # Столбец G
                'short_ema30': 8,  # Столбец H
                'short_ema50': 9,  # Столбец I
                'short_ema100': 10,  # Столбец J
                'short_ema200': 11,  # Столбец K
            }
            
            logger.info(f"Используется фиксированный маппинг столбцов:")
            logger.info(f"  Тикер: A")
            logger.info(f"  Long: B-F (EMA10, 30, 50, 100, 200)")
            logger.info(f"  Short: G-K (EMA10, 30, 50, 100, 200)")
            
            # Записываем данные построчно (начиная с 3-й строки)
            crossover_count = {'long': 0, 'short': 0}
            
            for row_idx, row_data in enumerate(df.itertuples(index=False), start=3):
                # Записываем тикер
                if 'ticker' in header_mapping:
                    ticker = row_data.ticker
                    col_idx = header_mapping['ticker']
                    cell = sheet.cell(row=row_idx, column=col_idx, value=ticker)
                    cell.border = self.BORDER_STYLE  # Применяем границы
                else:
                    logger.warning("Столбец 'ticker' не найден в маппинге!")
                
                # Записываем пересечения для каждого EMA
                for period in EMA_PERIODS:
                    # Long пересечение
                    long_key = f'long_ema{period}'
                    if long_key in header_mapping:
                        has_long_cross = getattr(row_data, long_key, False)
                        col_idx = header_mapping[long_key]
                        value = self.CHECKMARK if has_long_cross else None
                        cell = sheet.cell(row=row_idx, column=col_idx, value=value)
                        cell.border = self.BORDER_STYLE  # Применяем границы
                        if value:
                            cell.alignment = Alignment(horizontal='center')
                            crossover_count['long'] += 1
                            logger.debug(f"  {ticker}: Long EMA{period} -> столбец {col_idx}")
                    else:
                        logger.warning(f"Столбец '{long_key}' не найден в маппинге!")
                    
                    # Short пересечение
                    short_key = f'short_ema{period}'
                    if short_key in header_mapping:
                        has_short_cross = getattr(row_data, short_key, False)
                        col_idx = header_mapping[short_key]
                        value = self.CHECKMARK if has_short_cross else None
                        cell = sheet.cell(row=row_idx, column=col_idx, value=value)
                        cell.border = self.BORDER_STYLE  # Применяем границы
                        if value:
                            cell.alignment = Alignment(horizontal='center')
                            crossover_count['short'] += 1
                            logger.debug(f"  {ticker}: Short EMA{period} -> столбец {col_idx}")
                    else:
                        logger.warning(f"Столбец '{short_key}' не найден в маппинге!")
            
            logger.info(f"Записано пересечений: Long={crossover_count['long']}, Short={crossover_count['short']}")
            
            # Сохраняем файл
            workbook.save(self.excel_path)
            workbook.close()
            
            logger.info(f"✓ Вкладка '{sheet_name}' успешно обновлена ({len(df)} тикеров)")
            
        except Exception as e:
            logger.error(f"Ошибка при записи в Excel: {e}", exc_info=True)
            raise
    
    def run(self):
        """Запуск анализа пересечений"""
        try:
            logger.info("="*60)
            logger.info("НАЧАЛО АНАЛИЗА ПЕРЕСЕЧЕНИЙ")
            logger.info("="*60)
            
            # Определяем дату с учетом времени торговой сессии
            analysis_date = self.get_previous_trading_day()
            
            # Анализируем пересечения (всегда используем индексы [-1, -2])
            df, last_candle_date = self.analyze_all_crossovers(analysis_date)
            
            if df.empty:
                logger.warning("Анализ не вернул данных")
                return
            
            # Подсчет статистики
            total_tickers = len(df)
            logger.info(f"\nСтатистика пересечений:")
            logger.info(f"Всего тикеров: {total_tickers}")
            
            for period in EMA_PERIODS:
                long_count = df[f'long_ema{period}'].sum()
                short_count = df[f'short_ema{period}'].sum()
                logger.info(f"  EMA{period}: {long_count} Long, {short_count} Short")
            
            # Записываем результаты в Excel
            self.write_crossovers_to_excel(df, last_candle_date)
            
            logger.info("="*60)
            logger.info("АНАЛИЗ ПЕРЕСЕЧЕНИЙ ЗАВЕРШЕН")
            logger.info("="*60)
            
        except Exception as e:
            logger.error(f"Критическая ошибка в анализе пересечений: {e}", exc_info=True)
            raise
        finally:
            self.api_client.close()


def main():
    """Главная функция для запуска анализа"""
    from config import EXCEL_FILE_PATH
    
    try:
        analyzer = CrossoverAnalyzer(EXCEL_FILE_PATH)
        analyzer.run()
        print("✓ Анализ пересечений успешно завершен!")
        return 0
        
    except Exception as e:
        print(f"✗ Ошибка: {e}")
        logger.error(f"Ошибка выполнения: {e}", exc_info=True)
        return 1


if __name__ == "__main__":
    import sys
    
    # Настройка логирования
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler('market_screener.log', encoding='utf-8'),
            logging.StreamHandler()
        ]
    )
    
    sys.exit(main())

