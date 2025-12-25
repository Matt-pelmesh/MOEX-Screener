"""
Модуль для работы с Excel-файлом
"""

import logging
from datetime import datetime
from typing import List, Dict, Optional
from pathlib import Path

import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import PatternFill, numbers, Font
from openpyxl.styles.colors import Color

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
    
    def _get_cell_fill_from_below(self, sheet, col_idx: int) -> Optional[PatternFill]:
        """
        Получить стиль заливки из ячейки ниже (строка 3)
        
        Args:
            sheet: Лист Excel
            col_idx: Индекс колонки
            
        Returns:
            PatternFill или None
        """
        try:
            cell_below = sheet.cell(row=3, column=col_idx)
            if cell_below.fill and cell_below.fill.patternType:
                return PatternFill(
                    patternType=cell_below.fill.patternType,
                    fgColor=cell_below.fill.fgColor,
                    bgColor=cell_below.fill.bgColor
                )
        except:
            pass
        return None
    
    def _apply_conditional_coloring(self, sheet, row: int, col_idx: int, header: str, value):
        """
        Применить условную раскраску и форматирование ячейки
        
        Args:
            sheet: Лист Excel
            row: Номер строки
            col_idx: Индекс колонки
            header: Название колонки
            value: Значение ячейки
        """
        cell = sheet.cell(row=row, column=col_idx)
        
        # Дата - жирный текст
        if header == 'Date':
            cell.font = Font(bold=True)
        
        # Столбцы "Выше EMA10D", "Выше EMA30D" и т.д. (количество) - жирный текст
        elif 'Выше EMA' in header and 'D' in header and '%' not in header:
            cell.font = Font(bold=True)
        
        # Столбцы с процентами выше EMA - настоящий процентный формат Excel
        elif '% Выше EMA' in header:
            cell.number_format = '0.00%'
        
        # Столбцы с изменением индексов - процентный формат
        elif 'Изменение индекса' in header or 'изм' in header:
            cell.number_format = '0.00%'
        
        # Столбцы с распределением - используем точные цвета из Excel
        elif 'Выросло на 5%+' in header:
            cell.fill = PatternFill()  # Очистка
            cell.fill = PatternFill(patternType='solid', fgColor=Color(rgb='70AD47'))
        elif 'Выросло на 3-4%' in header:
            cell.fill = PatternFill()  # Очистка
            cell.fill = PatternFill(patternType='solid', fgColor=Color(rgb='A9D08E'))
        elif 'Выросло на 1-2%' in header:
            cell.fill = PatternFill()  # Очистка
            cell.fill = PatternFill(patternType='solid', fgColor=Color(rgb='C6E0B4'))
        elif 'Выросло на 0-1%' in header:
            cell.fill = PatternFill()  # Очистка
            cell.fill = PatternFill(patternType='solid', fgColor=Color(rgb='E2F0D4'))
        elif 'Снизилось на 0-1%' in header:
            cell.fill = PatternFill()  # Очистка
            cell.fill = PatternFill(patternType='solid', fgColor=Color(rgb='FFEBEE'))
        elif 'Снизилось на 1-2%' in header:
            cell.fill = PatternFill()  # Очистка
            cell.fill = PatternFill(patternType='solid', fgColor=Color(rgb='FFCDD2'))
        elif 'Снизилось на 3-4%' in header:
            cell.fill = PatternFill()  # Очистка
            cell.fill = PatternFill(patternType='solid', fgColor=Color(rgb='EF9A9A'))
        elif 'Снизилось на 5%+' in header:
            cell.fill = PatternFill()  # Очистка
            cell.fill = PatternFill(patternType='solid', fgColor=Color(rgb='E57373'))
        
        # "Всего рост" и "Всего снижение" - копируем цвет из строки ниже
        elif any(keyword in header for keyword in ['Всего рост', 'Всего снижение']):
            fill = self._get_cell_fill_from_below(sheet, col_idx)
            if fill:
                cell.fill = fill
    
    def _find_row_by_date(self, sheet, date_value: str) -> Optional[int]:
        """
        Найти строку с указанной датой
        
        Args:
            sheet: Лист Excel
            date_value: Значение даты для поиска (строка в формате DD.MM.YYYY)
            
        Returns:
            Номер строки или None, если не найдена
        """
        # Получаем заголовки (первая строка)
        headers = []
        date_col_idx = None
        
        for idx, cell in enumerate(sheet[1], start=1):
            if cell.value:
                headers.append(cell.value)
                if cell.value == 'Date':
                    date_col_idx = idx
            else:
                break
        
        if date_col_idx is None:
            logger.warning("Колонка 'Date' не найдена")
            return None
        
        logger.debug(f"Поиск строки с датой '{date_value}' (формат DD.MM.YYYY)")
        
        # Ищем строку с указанной датой (начиная со строки 2)
        for row_idx in range(2, sheet.max_row + 1):
            cell_value = sheet.cell(row=row_idx, column=date_col_idx).value
            
            # Приводим значение ячейки к строке для сравнения
            if cell_value is not None:
                # Если это объект datetime, преобразуем в строку DD.MM.YYYY
                if isinstance(cell_value, datetime):
                    cell_value_str = cell_value.strftime('%d.%m.%Y')
                else:
                    cell_value_str = str(cell_value).strip()
                
                # Сравниваем даты (точное совпадение строк)
                if cell_value_str == date_value:
                    logger.debug(f"Найдено совпадение: строка {row_idx}, значение '{cell_value_str}'")
                    return row_idx
        
        logger.debug(f"Дата '{date_value}' не найдена в таблице")
        return None
    
    def insert_row_after_header(self, sheet_name: str, data: Dict):
        """
        Вставить новую строку после заголовка или обновить существующую с той же датой
        
        Args:
            sheet_name: Название вкладки
            data: Словарь с данными для вставки
        """
        if sheet_name not in self.workbook.sheetnames:
            logger.error(f"Вкладка '{sheet_name}' не найдена")
            return
        
        try:
            sheet = self.workbook[sheet_name]
            
            # Получаем заголовки (первая строка)
            headers = []
            for cell in sheet[1]:
                if cell.value:
                    headers.append(cell.value)
                else:
                    break
            
            # Проверяем, есть ли дата в данных
            date_value = data.get('date')
            if not date_value:
                logger.warning("Дата не указана в данных, добавляем строку как новую")
                target_row = None
            else:
                # Ищем существующую строку с такой же датой (формат DD.MM.YYYY, например "24.12.2025")
                logger.info(f"Проверка наличия записи с датой '{date_value}'")
                target_row = self._find_row_by_date(sheet, str(date_value))
            
            if target_row is not None:
                # Если строка с такой датой существует - обновляем её
                logger.info(f"✓ Найдена существующая запись с датой '{date_value}' в строке {target_row} → обновляем данные")
            else:
                # Если строки с такой датой нет - вставляем новую строку после заголовка
                sheet.insert_rows(2)
                target_row = 2
                logger.info(f"✓ Запись с датой '{date_value}' не найдена → добавляем новую строку на позицию 2")
            
            # Создаем маппинг данных на колонки (точные названия из Excel)
            column_mapping = {
                'date': ['Date'],
                'imoex': ['Значение индекса IMOEX', 'IMOEX'],
                'imoex_change': ['Изменение индекса IMOEX', 'IMOEX изм'],
                'imoex2': ['Значение индекса IMOEX2', 'IMOEX2', 'RTSI'],
                'imoex2_change': ['Изменение индекса IMOEX2', 'IMOEX2 изм', 'RTSI изм'],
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
                            # Для процентов: делим на 100 (Excel умножит обратно при применении формата %)
                            if 'pct_' in data_key and isinstance(value, (int, float)):
                                original_value = value  # Сохраняем для условного форматирования
                                value = value / 100  # Делим на 100 для процентного формата Excel
                            # Для изменений индексов (уже приходят в процентах): делим на 100
                            elif '_change' in data_key and isinstance(value, (int, float)):
                                original_value = value  # Сохраняем для условного форматирования
                                value = value / 100  # Делим на 100 для процентного формата Excel
                            else:
                                original_value = value
                            
                            sheet.cell(row=target_row, column=col_idx, value=value)
                            
                            # Применяем форматирование (используем оригинальное значение для условий)
                            self._apply_conditional_coloring(sheet, target_row, col_idx, header, original_value)
                        break
            
            # Логируем результат операции
            if target_row and target_row > 2 and date_value:
                logger.info(f"✓ Строка с датой '{date_value}' обновлена в вкладке '{sheet_name}' (строка {target_row})")
            elif target_row == 2 and date_value:
                logger.info(f"✓ Новая строка с датой '{date_value}' добавлена в вкладку '{sheet_name}' (строка 2)")
            else:
                logger.info(f"✓ Строка добавлена в вкладку '{sheet_name}'")
            
        except Exception as e:
            logger.error(f"Ошибка при вставке/обновлении строки в '{sheet_name}': {e}")
    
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

