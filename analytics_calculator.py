"""
Модуль для расчета аналитических показателей
"""

import logging
from typing import Dict, List

import pandas as pd
import numpy as np

logger = logging.getLogger(__name__)


class AnalyticsCalculator:
    """Калькулятор аналитических показателей"""
    
    EMA_PERIODS = [10, 30, 50, 100, 200]
    
    def __init__(self):
        """Инициализация калькулятора"""
        logger.info("AnalyticsCalculator инициализирован")
    
    @staticmethod
    def calculate_ema(data: pd.Series, period: int) -> pd.Series:
        """
        Расчет экспоненциальной скользящей средней (EMA)
        Использует классическую формулу как в TradingView:
        EMA = (Close - EMA_prev) * multiplier + EMA_prev
        где multiplier = 2 / (period + 1)
        
        Args:
            data: Серия данных (обычно цены закрытия)
            period: Период EMA
            
        Returns:
            Серия с значениями EMA
        """
        import numpy as np
        
        multiplier = 2 / (period + 1)
        ema = np.zeros(len(data))
        
        # Первое значение = SMA за первые period значений
        if len(data) < period:
            # Если данных меньше периода, используем среднее всех доступных
            ema[0] = data.iloc[:len(data)].mean()
        else:
            ema[0] = data.iloc[:period].mean()
        
        # Остальные значения по классической формуле EMA
        for i in range(1, len(data)):
            if i < period:
                # До накопления полного периода используем SMA
                ema[i] = data.iloc[:i+1].mean()
            else:
                # Классическая формула EMA
                ema[i] = (data.iloc[i] - ema[i-1]) * multiplier + ema[i-1]
        
        return pd.Series(ema, index=data.index)
    
    def calculate_all_ema(self, df: pd.DataFrame, use_previous: bool = False) -> Dict[str, float]:
        """
        Расчет всех EMA для DataFrame с историческими данными
        
        Args:
            df: DataFrame с колонкой 'close'
            use_previous: Если True, берет EMA предпоследнего дня (для бэктестинга).
                         Если False (по умолчанию), берет EMA последнего дня (для текущего анализа).
            
        Returns:
            Словарь с последними значениями всех EMA (None если недостаточно данных)
        """
        if df.empty or 'close' not in df.columns:
            logger.warning("Пустой DataFrame или отсутствует колонка 'close'")
            return {}
        
        ema_values = {}
        data_count = len(df)
        
        for period in self.EMA_PERIODS:
            # Если данных недостаточно для надежного расчета EMA, возвращаем None
            if data_count < period:
                ema_values[f'EMA{period}'] = None
                logger.warning(f"Недостаточно данных для EMA{period}: есть {data_count} дней, нужно минимум {period}")
            else:
                ema = self.calculate_ema(df['close'], period)
                # Для текущего анализа берем EMA последнего дня (как на графиках)
                # Для бэктестинга можно использовать use_previous=True (EMA предыдущего дня)
                if use_previous and len(ema) >= 2:
                    ema_values[f'EMA{period}'] = ema.iloc[-2]
                else:
                    ema_values[f'EMA{period}'] = ema.iloc[-1] if not ema.empty else None
        
        return ema_values
    
    @staticmethod
    def check_above_ema(price: float, ema_values: Dict[str, float]) -> Dict[str, bool]:
        """
        Проверка, находится ли цена выше каждого EMA
        
        Args:
            price: Текущая цена
            ema_values: Словарь со значениями EMA
            
        Returns:
            Словарь с булевыми значениями для каждого EMA (None если EMA не рассчитан)
        """
        above_ema = {}
        
        for key, ema_value in ema_values.items():
            if ema_value is not None:
                above_ema[key] = price > ema_value
            else:
                # Если EMA не рассчитан (недостаточно данных), возвращаем None
                above_ema[key] = None
        
        return above_ema
    
    @staticmethod
    def calculate_price_distribution(price_changes: pd.Series) -> Dict[str, int]:
        """
        Распределение акций по диапазонам изменения цены
        
        Args:
            price_changes: Серия с процентными изменениями цен
            
        Returns:
            Словарь с количеством акций в каждом диапазоне
        """
        distribution = {
            'up_5_plus': 0,      # +5% и более
            'up_3_4': 0,         # +3% до +5%
            'up_1_2': 0,         # +1% до +3%
            'up_0_1': 0,         # 0% до +1%
            'down_0_1': 0,       # 0% до -1%
            'down_1_2': 0,       # -1% до -3%
            'down_3_4': 0,       # -3% до -5%
            'down_5_plus': 0,    # -5% и менее
        }
        
        for change in price_changes:
            if pd.isna(change):
                continue
            
            if change >= 5:
                distribution['up_5_plus'] += 1
            elif change >= 3:
                distribution['up_3_4'] += 1
            elif change >= 1:
                distribution['up_1_2'] += 1
            elif change > 0:
                distribution['up_0_1'] += 1
            elif change >= -1:
                distribution['down_0_1'] += 1
            elif change >= -3:
                distribution['down_1_2'] += 1
            elif change >= -5:
                distribution['down_3_4'] += 1
            else:
                distribution['down_5_plus'] += 1
        
        return distribution
    
    @staticmethod
    def calculate_summary_statistics(df: pd.DataFrame) -> Dict:
        """
        Расчет сводной статистики по рынку
        
        Args:
            df: DataFrame с данными по акциям
            
        Returns:
            Словарь со статистикой
        """
        if df.empty:
            return {}
        
        stats = {
            'total_stocks': len(df),
            'avg_change': df['price_change_pct'].mean() if 'price_change_pct' in df.columns else 0,
            'median_change': df['price_change_pct'].median() if 'price_change_pct' in df.columns else 0,
            'positive_stocks': (df['price_change_pct'] > 0).sum() if 'price_change_pct' in df.columns else 0,
            'negative_stocks': (df['price_change_pct'] < 0).sum() if 'price_change_pct' in df.columns else 0,
        }
        
        return stats


