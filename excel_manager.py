"""
Модуль для работы с Excel-файлом
"""

import logging
from typing import List, Dict, Optional
from pathlib import Path

import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows

logger = logging.getLogger(__name__)


class ExcelManager:
    """Менеджер для работы с Excel-файлом"""
    
    def __init__(self, file_path: str):
        """
        Инициализация менеджера
        
        Args:
            file_path: Путь к Excel-файлу
        """
        self.file_path = Path(file_path)
        
        if not self.file_path.exists():
            raise FileNotFoundError(f"Excel-файл не найден: {file_path}")
        
        self.workbook = load_workbook(self.file_path)
        logger.info(f"Excel-файл загружен: {file_path}")
    
    def get_tickers_from_sheet(self, sheet_name: str) -> List[str]:
        """
        Получить список тикеров из вкладки Excel
        
        Args:
            sheet_name: Название вкладки
            
        Returns:
            Список тикеров
        """
        if sheet_name not in self.workbook.sheetnames:
            logger.error(f"Вкладка '{sheet_name}' не найдена")
            return []
        
        try:
            # Читаем Excel с помощью pandas
            df = pd.read_excel(self.file_path, sheet_name=sheet_name)
            
            # Ищем колонку с тикерами (может называться по-разному)
            ticker_column = None
            possible_names = ['Ticker', 'ticker', 'Тикер', 'тикер', 'Symbol', 'symbol']
            
            for col in df.columns:
                if col in possible_names:
                    ticker_column = col
                    break
            
            if ticker_column is None:
                # Если не нашли по имени, пробуем найти по содержимому
                # Предполагаем, что тикеры - это короткие строки (4-6 символов)
                for col in df.columns:
                    sample = df[col].dropna().astype(str).head(10)
                    if all(3 <= len(s) <= 6 and s.isalnum() for s in sample if s):
                        ticker_column = col
                        break
            
            if ticker_column is None:
                logger.warning(f"Не найдена колонка с тикерами в вкладке '{sheet_name}'")
                return []
            
            tickers = df[ticker_column].dropna().astype(str).tolist()
            logger.info(f"Найдено {len(tickers)} тикеров в вкладке '{sheet_name}'")
            
            return tickers
            
        except Exception as e:
            logger.error(f"Ошибка при чтении тикеров из '{sheet_name}': {e}")
            return []
    
    def insert_row_after_header(self, sheet_name: str, data: Dict):
        """
        Вставить новую строку после заголовка (на позицию 2)
        
        Args:
            sheet_name: Название вкладки
            data: Словарь с данными для вставки
        """
        if sheet_name not in self.workbook.sheetnames:
            logger.error(f"Вкладка '{sheet_name}' не найдена")
            return
        
        try:
            sheet = self.workbook[sheet_name]
            
            # Вставляем новую строку после заголовка (на позицию 2)
            sheet.insert_rows(2)
            
            # Получаем заголовки (первая строка)
            headers = []
            for cell in sheet[1]:
                if cell.value:
                    headers.append(cell.value)
                else:
                    break
            
            # Создаем маппинг данных на колонки (точные названия из Excel)
            column_mapping = {
                'date': ['Date'],
                'imoex': ['Значение индекса IMOEX'],
                'imoex2': ['Значение индекса IMOEX2'],
                'total_stocks': ['Кол-во акций'],
                'count_above_ema10': ['Выше EMA10D'],
                'pct_above_ema10': ['% Выше EMA10D'],
                'count_above_ema30': ['Выше EMA30D'],
                'pct_above_ema30': ['% Выше EMA30D'],
                'count_above_ema50': ['Выше EMA50D'],
                'pct_above_ema50': ['% Выше EMA50D'],
                'count_above_ema100': ['Выше EMA100D'],
                'pct_above_ema100': ['% Выше EMA100D'],
                'count_above_ema200': ['Выше EMA200D'],
                'pct_above_ema200': ['% Выше EMA200D'],
                'total_growth': ['Всего рост'],
                'total_decline': ['Всего снижение'],
                'up_5_plus': ['Выросло на 5%+'],
                'up_3_4': ['Выросло на 3-4%'],
                'up_1_2': ['Выросло на 1-2%'],
                'up_0_1': ['Выросло на 0-1%'],
                'down_0_1': ['Снизилось на 0-1%'],
                'down_1_2': ['Снизилось на 1-2%'],
                'down_3_4': ['Снизилось на 3-4%'],
                'down_5_plus': ['Снизилось на 5%+'],
            }
            
            # Заполняем данные по колонкам
            for col_idx, header in enumerate(headers, start=1):
                # Ищем соответствие в маппинге
                for data_key, possible_headers in column_mapping.items():
                    if header in possible_headers:
                        if data_key in data and data[data_key] is not None:
                            value = data[data_key]
                            # Форматируем проценты
                            if 'pct_' in data_key and isinstance(value, (int, float)):
                                value = round(value, 2)
                            sheet.cell(row=2, column=col_idx, value=value)
                        break
            
            logger.info(f"Новая строка добавлена в вкладку '{sheet_name}'")
            
        except Exception as e:
            logger.error(f"Ошибка при вставке строки в '{sheet_name}': {e}")
    
    def save(self):
        """Сохранить изменения в файл"""
        try:
            self.workbook.save(self.file_path)
            logger.info(f"Изменения сохранены в файл: {self.file_path}")
        except Exception as e:
            logger.error(f"Ошибка при сохранении файла: {e}")
            raise
    
    def close(self):
        """Закрыть workbook"""
        self.workbook.close()
        logger.info("Workbook закрыт")
    
    def get_sheet_structure(self, sheet_name: str) -> Optional[pd.DataFrame]:
        """
        Получить структуру вкладки (первые несколько строк)
        
        Args:
            sheet_name: Название вкладки
            
        Returns:
            DataFrame с несколькими первыми строками
        """
        try:
            df = pd.read_excel(self.file_path, sheet_name=sheet_name, nrows=5)
            return df
        except Exception as e:
            logger.error(f"Ошибка при чтении структуры '{sheet_name}': {e}")
            return None

