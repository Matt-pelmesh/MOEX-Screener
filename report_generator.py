"""
Модуль для генерации статистических отчетов по рыночным данным
"""

import logging
from pathlib import Path
from typing import Dict, Optional
from datetime import datetime

import pandas as pd
import openpyxl

from config import SHEET_ALL_MARKET, SHEET_BROAD_MARKET, SHEET_MOEX_INDEX, MARKET_CONFIGS

logger = logging.getLogger(__name__)


class ReportGenerator:
    """Генератор статистических отчетов для Telegram"""
    
    def __init__(self, excel_path: str):
        """
        Инициализация генератора отчетов
        
        Args:
            excel_path: Путь к Excel файлу с данными
        """
        self.excel_path = Path(excel_path)
        
        if not self.excel_path.exists():
            raise FileNotFoundError(f"Excel-файл не найден: {excel_path}")
        
        logger.info(f"ReportGenerator инициализирован для файла: {excel_path}")
    
    def _read_latest_data(self, sheet_name: str) -> Optional[Dict]:
        """
        Читает последнюю запись (первую строку после заголовка) из вкладки Excel
        
        Args:
            sheet_name: Название вкладки
            
        Returns:
            Словарь с данными или None если данных нет
        """
        try:
            # Читаем только первые 2 строки (заголовок + последняя запись)
            df = pd.read_excel(self.excel_path, sheet_name=sheet_name, nrows=1)
            
            if df.empty:
                logger.warning(f"Нет данных в вкладке '{sheet_name}'")
                return None
            
            # Преобразуем первую строку в словарь
            data = df.iloc[0].to_dict()
            
            # Логируем для отладки
            logger.debug(f"Данные из '{sheet_name}': {data}")
            
            return data
            
        except Exception as e:
            logger.error(f"Ошибка при чтении данных из '{sheet_name}': {e}")
            return None
    
    def _format_percentage(self, value, decimals: int = 1) -> str:
        """
        Форматирует процентное значение
        
        Args:
            value: Значение (может быть в формате 0.45 или 45)
            decimals: Количество знаков после запятой
            
        Returns:
            Отформатированная строка
        """
        if pd.isna(value):
            return "—"
        
        # Если значение меньше 1, значит это дробь (0.45 = 45%)
        if isinstance(value, (int, float)):
            if value < 1 and value > 0:
                value = value * 100
            return f"{value:.{decimals}f}%"
        
        return str(value)
    
    def _format_change(self, value, decimals: int = 2) -> str:
        """
        Форматирует изменение с эмодзи
        
        Args:
            value: Значение изменения (может быть в формате 0.012 или 1.2)
            decimals: Количество знаков после запятой
            
        Returns:
            Отформатированная строка с эмодзи
        """
        if pd.isna(value):
            return "—"
        
        # Если значение меньше 1, значит это дробь (0.012 = 1.2%)
        if isinstance(value, (int, float)):
            if abs(value) < 1:
                value = value * 100
            
            emoji = "📈" if value > 0 else "📉" if value < 0 else "➡️"
            sign = "+" if value > 0 else ""
            return f"{sign}{value:.{decimals}f}% {emoji}"
        
        return str(value)
    
    def _format_number(self, value, decimals: int = 0) -> str:
        """
        Форматирует число
        
        Args:
            value: Числовое значение
            decimals: Количество знаков после запятой
            
        Returns:
            Отформатированная строка
        """
        if pd.isna(value):
            return "—"
        
        if isinstance(value, (int, float)):
            if decimals > 0:
                return f"{value:,.{decimals}f}".replace(',', ' ')
            else:
                return f"{int(value):,}".replace(',', ' ')
        
        return str(value)
    
    def _create_progress_bar(self, percentage: float, length: int = 10) -> str:
        """
        Создает текстовый прогресс-бар
        
        Args:
            percentage: Процент (0-100)
            length: Длина прогресс-бара в символах
            
        Returns:
            Строка с прогресс-баром
        """
        if pd.isna(percentage):
            return "░" * length
        
        # Если значение меньше 1, значит это дробь (0.45 = 45%)
        if percentage < 1:
            percentage = percentage * 100
        
        filled = int(percentage / 100 * length)
        empty = length - filled
        
        return "█" * filled + "░" * empty
    
    def _generate_indices_section(self, data: Dict) -> str:
        """
        Генерирует секцию с данными по индексам
        
        Args:
            data: Словарь с данными
            
        Returns:
            Отформатированная строка
        """
        lines = ["💼 <b>ИНДЕКСЫ</b>"]
        
        # IMOEX
        if 'Значение индекса IMOEX' in data or 'IMOEX' in data:
            imoex_value = data.get('Значение индекса IMOEX', data.get('IMOEX'))
            imoex_change = data.get('Изменение индекса IMOEX', data.get('IMOEX изм'))
            
            if not pd.isna(imoex_value):
                value_str = self._format_number(imoex_value, decimals=2)
                change_str = self._format_change(imoex_change)
                lines.append(f"• IMOEX: {value_str} ({change_str})")
        
        # IMOEX2
        if 'Значение индекса IMOEX2' in data or 'IMOEX2' in data or 'RTSI' in data:
            imoex2_value = data.get('Значение индекса IMOEX2', data.get('IMOEX2', data.get('RTSI')))
            imoex2_change = data.get('Изменение индекса IMOEX2', data.get('IMOEX2 изм', data.get('RTSI изм')))
            
            if not pd.isna(imoex2_value):
                value_str = self._format_number(imoex2_value, decimals=2)
                change_str = self._format_change(imoex2_change)
                lines.append(f"• IMOEX2: {value_str} ({change_str})")
        
        return "\n".join(lines)
    
    def _generate_market_sentiment_section(self, data: Dict) -> str:
        """
        Генерирует секцию с настроением рынка
        
        Args:
            data: Словарь с данными
            
        Returns:
            Отформатированная строка
        """
        lines = ["🎯 <b>НАСТРОЕНИЕ РЫНКА</b>"]
        
        total_growth = data.get('Всего рост', 0)
        total_decline = data.get('Всего снижение', 0)
        total_stocks = data.get('Кол-во акций', 0)
        
        if not pd.isna(total_growth) and not pd.isna(total_decline) and total_stocks > 0:
            growth_pct = (total_growth / total_stocks) * 100 if total_stocks > 0 else 0
            decline_pct = (total_decline / total_stocks) * 100 if total_stocks > 0 else 0
            
            lines.append(f"▲ Рост: {int(total_growth)} ({growth_pct:.0f}%)")
            lines.append(f"▼ Снижение: {int(total_decline)} ({decline_pct:.0f}%)")
        
        return "\n".join(lines)
    
    def _generate_technical_analysis_section(self, data: Dict, market_name: str = "Широкий рынок") -> str:
        """
        Генерирует секцию с техническим анализом (EMA) - вариант №2
        
        Args:
            data: Словарь с данными
            market_name: Название рынка для отображения
            
        Returns:
            Отформатированная строка
        """
        lines = [f"📈 <b>ТЕХНИЧЕСКИЙ АНАЛИЗ ({market_name})</b>"]
        
        total_stocks = data.get('Кол-во акций', 0)
        
        if pd.isna(total_stocks) or total_stocks == 0:
            lines.append("Данные недоступны")
            return "\n".join(lines)
        
        # Проходим по всем EMA
        for period in [10, 30, 50, 100, 200]:
            count_key = f'Выше EMA{period}D'
            pct_key = f'% Выше EMA{period}D'
            
            count = data.get(count_key, 0)
            pct = data.get(pct_key, 0)
            
            if not pd.isna(count) and not pd.isna(pct):
                # Если процент в формате дроби, конвертируем
                if pct < 1:
                    pct = pct * 100
                
                progress_bar = self._create_progress_bar(pct, length=10)
                lines.append(f"EMA{period}:  {progress_bar} {int(count)} ({pct:.0f}%)")
        
        return "\n".join(lines)
    
    def _generate_distribution_section(self, data: Dict) -> str:
        """
        Генерирует секцию с распределением изменений - вариант №5
        
        Args:
            data: Словарь с данными
            
        Returns:
            Отформатированная строка
        """
        lines = ["🌡️ <b>РАСПРЕДЕЛЕНИЕ ИЗМЕНЕНИЙ</b>"]
        
        # Положительные изменения
        up_5_plus = data.get('Выросло на 5%+', 0)
        up_3_4 = data.get('Выросло на 3-4%', 0)
        up_1_2 = data.get('Выросло на 1-2%', 0)
        up_0_1 = data.get('Выросло на 0-1%', 0)
        
        # Отрицательные изменения
        down_0_1 = data.get('Снизилось на 0-1%', 0)
        down_1_2 = data.get('Снизилось на 1-2%', 0)
        down_3_4 = data.get('Снизилось на 3-4%', 0)
        down_5_plus = data.get('Снизилось на 5%+', 0)
        
        total_stocks = data.get('Кол-во акций', 1)
        
        if pd.isna(total_stocks) or total_stocks == 0:
            lines.append("Данные недоступны")
            return "\n".join(lines)
        
        # Функция для создания строки распределения
        def format_dist_line(label: str, count: int) -> str:
            if pd.isna(count):
                count = 0
            pct = (count / total_stocks) * 100 if total_stocks > 0 else 0
            bar = self._create_progress_bar(pct, length=10)
            return f"{label}: {bar} {int(count)} ({pct:.0f}%)"
        
        lines.append(format_dist_line("+5%+", up_5_plus))
        lines.append(format_dist_line("+3-4%", up_3_4))
        lines.append(format_dist_line("+1-2%", up_1_2))
        lines.append(format_dist_line("+0-1%", up_0_1))
        lines.append("━━━━━━━━━━━━━━━━━━━━")
        lines.append(format_dist_line("-0-1%", down_0_1))
        lines.append(format_dist_line("-1-2%", down_1_2))
        lines.append(format_dist_line("-3-4%", down_3_4))
        lines.append(format_dist_line("-5%+", down_5_plus))
        
        return "\n".join(lines)
    
    def _generate_activity_section(self, data: Dict) -> str:
        """
        Генерирует секцию с активностью (сильные движения)
        
        Args:
            data: Словарь с данными
            
        Returns:
            Отформатированная строка
        """
        lines = ["🚀 <b>АКТИВНОСТЬ</b>"]
        
        up_5_plus = data.get('Выросло на 5%+', 0)
        down_5_plus = data.get('Снизилось на 5%+', 0)
        
        if not pd.isna(up_5_plus):
            lines.append(f"Сильный рост (+5%): {int(up_5_plus)} акций")
        
        if not pd.isna(down_5_plus):
            lines.append(f"Сильное снижение (-5%): {int(down_5_plus)} акций")
        
        return "\n".join(lines)
    
    def _generate_market_conclusion_section(self, broad_market_data: Dict) -> str:
        """
        Генерирует заключение о состоянии рынка на основе EMA50
        
        Args:
            broad_market_data: Данные по широкому рынку
            
        Returns:
            Отформатированная строка с заключением
        """
        lines = ["💡 <b>ЗАКЛЮЧЕНИЕ</b>"]
        
        if broad_market_data is None:
            lines.append("Данные недоступны")
            return "\n".join(lines)
        
        # Получаем процент акций выше EMA50
        pct_above_ema50 = broad_market_data.get('% Выше EMA50D', 0)
        
        # Конвертируем в проценты если нужно
        if pct_above_ema50 < 1:
            pct_above_ema50 = pct_above_ema50 * 100
        
        # Также проверяем EMA200 для перегрева
        pct_above_ema200 = broad_market_data.get('% Выше EMA200D', 0)
        if pct_above_ema200 < 1:
            pct_above_ema200 = pct_above_ema200 * 100
        
        # Определяем фазу рынка
        if pct_above_ema50 > 95 or pct_above_ema200 > 90:
            # Перегрев рынка
            lines.append("🔴 <b>ПЕРЕГРЕВ РЫНКА</b>")
            lines.append("")
            lines.append(f"📊 {pct_above_ema50:.1f}% акций выше EMA50")
            if pct_above_ema200 > 90:
                lines.append(f"📊 {pct_above_ema200:.1f}% акций выше EMA200")
            lines.append("")
            lines.append("Рынок находится в состоянии перегрева.")
            lines.append("Высокая степень оптимизма, вероятна коррекция.")
            
        elif pct_above_ema50 > 50:
            # Растущая фаза (Бычий рынок)
            lines.append("🟢 <b>РАСТУЩАЯ ФАЗА (Бычий рынок)</b>")
            lines.append("")
            lines.append(f"📊 {pct_above_ema50:.1f}% акций выше EMA50")
            lines.append("")
            lines.append("Рынок находится в растущей фазе.")
            lines.append("Преобладает оптимизм, возможен рост котировок.")
            
        elif pct_above_ema50 >= 5:
            # Нисходящая фаза (Медвежий рынок)
            lines.append("🔴 <b>НИСХОДЯЩАЯ ФАЗА (Медвежий рынок)</b>")
            lines.append("")
            lines.append(f"📊 {pct_above_ema50:.1f}% акций выше EMA50")
            lines.append(f"📊 {100 - pct_above_ema50:.1f}% акций ниже EMA50")
            lines.append("")
            lines.append("Рынок находится в нисходящей фазе.")
            lines.append("Преобладает давление продавцов.")
            
        else:
            # Возможное дно (< 5% выше EMA50)
            lines.append("🟡 <b>ВОЗМОЖНОЕ ДНО</b>")
            lines.append("")
            lines.append(f"📊 {pct_above_ema50:.1f}% акций выше EMA50")
            lines.append(f"📊 {100 - pct_above_ema50:.1f}% акций ниже EMA50")
            lines.append("")
            lines.append("Рынок достиг состояния крайнего пессимизма.")
            lines.append("Нисходящий тренд может быть исчерпан.")
            lines.append("Возможна приостановка падения или консолидация.")
        
        return "\n".join(lines)
    
    def _generate_sector_comparison_section(self) -> str:
        """
        Генерирует секцию со сравнением секторов (% выше EMA50)
        
        Returns:
            Отформатированная строка
        """
        lines = ["📊 <b>СРАВНЕНИЕ СЕКТОРОВ (% выше EMA50)</b>"]
        
        try:
            sectors_data = []
            
            # Читаем данные по каждому сектору
            for config in MARKET_CONFIGS:
                sheet_name = config['sheet_name']
                data = self._read_latest_data(sheet_name)
                
                if data is not None:
                    pct_ema50 = data.get('% Выше EMA50D', None)
                    
                    if not pd.isna(pct_ema50):
                        # Конвертируем в проценты если нужно
                        if pct_ema50 < 1:
                            pct_ema50 = pct_ema50 * 100
                        
                        sectors_data.append({
                            'name': sheet_name,
                            'pct': pct_ema50
                        })
            
            # Определяем порядок вывода
            priority_order = {
                'Весь рынок': 1,
                'Индекс Мосбиржи': 2
            }
            
            # Сортируем: сначала по приоритету, затем по проценту (от большего к меньшему)
            def sort_key(sector):
                name = sector['name']
                priority = priority_order.get(name, 999)
                # Для приоритетных - сортируем по приоритету, для остальных - по проценту (desc)
                return (priority, -sector['pct'] if priority == 999 else 0)
            
            sectors_data.sort(key=sort_key)
            
            # Форматируем вывод
            for sector in sectors_data:
                name = sector['name']
                pct = sector['pct']
                
                # Эмодзи для трендов
                if pct >= 60:
                    emoji = "🔥"
                elif pct >= 50:
                    emoji = "📈"
                elif pct >= 40:
                    emoji = "➡️"
                else:
                    emoji = "📉"
                
                lines.append(f"• {name}: {pct:.1f}% {emoji}")
            
        except Exception as e:
            logger.error(f"Ошибка при генерации сравнения секторов: {e}")
            lines.append("Данные недоступны")
        
        return "\n".join(lines)
    
    def generate_combined_report(self, date: Optional[datetime] = None) -> str:
        """
        Генерирует комбинированный отчет (варианты 8 + 2 + 5)
        
        Args:
            date: Дата отчета (если None, берется из данных)
            
        Returns:
            Отформатированная строка отчета для Telegram (HTML формат)
        """
        logger.info("Генерация комбинированного отчета...")
        
        # Читаем данные из основных вкладок
        all_market_data = self._read_latest_data(SHEET_ALL_MARKET)
        broad_market_data = self._read_latest_data(SHEET_BROAD_MARKET)
        moex_index_data = self._read_latest_data(SHEET_MOEX_INDEX)
        
        # Определяем дату
        if date is None and broad_market_data:
            date_str = broad_market_data.get('Date', datetime.now().strftime('%d.%m.%Y'))
            if isinstance(date_str, datetime):
                date_str = date_str.strftime('%d.%m.%Y')
        elif date:
            date_str = date.strftime('%d.%m.%Y')
        else:
            date_str = datetime.now().strftime('%d.%m.%Y')
        
        # Формируем отчет
        report_lines = [
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━",
            f"📊 <b>ЕЖЕДНЕВНЫЙ ОТЧЕТ</b>",
            f"🎯 <b>ШИРОКИЙ РЫНОК АКЦИЙ</b>",
            f"📅 Дата: {date_str}",
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━",
            ""
        ]
        
        # Используем данные широкого рынка для основной статистики
        primary_data = broad_market_data if broad_market_data else all_market_data
        
        if primary_data is None:
            report_lines.append("⚠️ Данные недоступны")
            return "\n".join(report_lines)
        
        # Секция 1: Индексы
        report_lines.append(self._generate_indices_section(primary_data))
        report_lines.append("")
        
        # Секция 2: Настроение рынка
        report_lines.append(self._generate_market_sentiment_section(primary_data))
        report_lines.append("")
        
        # Секция 3: Технический анализ (EMA) - вариант №2
        market_name = "Широкий рынок" if broad_market_data else "Весь рынок"
        report_lines.append(self._generate_technical_analysis_section(primary_data, market_name))
        report_lines.append("")
        
        # Секция 4: Распределение изменений - вариант №5
        report_lines.append(self._generate_distribution_section(primary_data))
        report_lines.append("")
        
        # Секция 5: Активность
        report_lines.append(self._generate_activity_section(primary_data))
        report_lines.append("")
        
        # Секция 6: Сравнение секторов
        report_lines.append(self._generate_sector_comparison_section())
        report_lines.append("")
        
        # Секция 7: Заключение (на основе EMA50)
        report_lines.append(self._generate_market_conclusion_section(primary_data))
        report_lines.append("")
        
        # Финальная строка
        report_lines.append("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")
        report_lines.append("📎 <i>Полный отчет во вложенном файле</i>")
        
        report = "\n".join(report_lines)
        
        logger.info("Комбинированный отчет успешно сгенерирован")
        logger.debug(f"Отчет:\n{report}")
        
        return report

