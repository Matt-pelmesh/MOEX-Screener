"""
Модуль для работы с MOEX ISS (Information & Statistics Server) API
"""

import logging
import requests
import pandas as pd
from typing import List, Dict, Optional
from datetime import datetime, timedelta
import time
from config import TICKER_MAPPING

logger = logging.getLogger(__name__)


class MOEXAPIClient:
    """Клиент для работы с MOEX ISS API"""
    
    BASE_URL = "https://iss.moex.com"
    
    def __init__(self):
        """Инициализация клиента"""
        self.session = requests.Session()
        logger.info("MOEXAPIClient инициализирован")
    
    def __enter__(self):
        """Поддержка контекстного менеджера"""
        return self
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        """Закрытие при выходе из контекста"""
        self.close()
    
    def close(self):
        """Закрыть сессию"""
        if self.session:
            self.session.close()
            self.session = None
            logger.debug("MOEXAPIClient закрыт")
    
    def get_all_shares(self) -> List[Dict]:
        """
        Получить список всех акций на Московской бирже (режим TQBR)
        
        Returns:
            Список словарей с информацией об акциях
        """
        try:
            logger.info("Получение списка акций с MOEX ISS...")
            
            # TQBR - основной режим торгов акциями
            url = f"{self.BASE_URL}/iss/engines/stock/markets/shares/boards/TQBR/securities.json"
            
            params = {
                'iss.meta': 'off',  # Отключить метаданные
                'iss.only': 'securities',  # Только список бумаг
                'securities.columns': 'SECID,SHORTNAME,LOTSIZE,PREVPRICE'
            }
            
            response = self.session.get(url, params=params)
            response.raise_for_status()
            
            data = response.json()
            
            if 'securities' not in data or 'data' not in data['securities']:
                logger.error("Некорректный ответ API")
                return []
            
            # Парсим данные
            columns = data['securities']['columns']
            rows = data['securities']['data']
            
            shares = []
            for row in rows:
                share_dict = dict(zip(columns, row))
                
                # Фильтруем только акции (исключаем ETF и прочее)
                secid = share_dict.get('SECID', '')
                if secid:
                    shares.append({
                        'ticker': secid,
                        'name': share_dict.get('SHORTNAME', ''),
                        'lot_size': share_dict.get('LOTSIZE', 1),
                        'prev_price': share_dict.get('PREVPRICE'),
                    })
            
            logger.info(f"✓ Получено {len(shares)} акций с MOEX (режим TQBR)")
            
            # Добавляем дубликаты для переименованных тикеров
            # Это позволяет работать со старыми названиями из Excel-файлов
            additional_shares = []
            for old_ticker, new_ticker in TICKER_MAPPING.items():
                # Ищем акцию с новым тикером
                for share in shares:
                    if share['ticker'] == new_ticker:
                        # Создаем копию с старым тикером
                        old_share = share.copy()
                        old_share['ticker'] = old_ticker
                        old_share['name'] = f"{share['name']} (старый тикер: {old_ticker})"
                        additional_shares.append(old_share)
                        logger.debug(f"Добавлен маппинг: {old_ticker} -> {new_ticker}")
                        break
            
            if additional_shares:
                shares.extend(additional_shares)
                logger.info(f"✓ Добавлено {len(additional_shares)} алиасов для переименованных акций")
            
            return shares
            
        except Exception as e:
            logger.error(f"Ошибка при получении списка акций: {e}")
            return []
    
    def get_all_shares_all_boards(self) -> List[Dict]:
        """
        Получить список всех акций со всех режимов торгов
        
        Returns:
            Список словарей с информацией об акциях
        """
        try:
            logger.info("Получение списка акций со ВСЕХ режимов торгов MOEX ISS...")
            
            # Получаем все акции на фондовом рынке
            url = f"{self.BASE_URL}/iss/engines/stock/markets/shares/securities.json"
            
            params = {
                'iss.meta': 'off',
                'iss.only': 'securities',
                'securities.columns': 'SECID,SHORTNAME,LOTSIZE,BOARDID,PREVPRICE'
            }
            
            response = self.session.get(url, params=params)
            response.raise_for_status()
            
            data = response.json()
            
            if 'securities' not in data or 'data' not in data['securities']:
                logger.error("Некорректный ответ API")
                return []
            
            # Парсим данные
            columns = data['securities']['columns']
            rows = data['securities']['data']
            
            # Группируем по тикерам (чтобы убрать дубликаты)
            shares_dict = {}
            for row in rows:
                share_dict = dict(zip(columns, row))
                
                secid = share_dict.get('SECID', '')
                boardid = share_dict.get('BOARDID', '')
                
                # Приоритет для режима TQBR (основной)
                if secid:
                    if secid not in shares_dict or boardid == 'TQBR':
                        shares_dict[secid] = {
                            'ticker': secid,
                            'name': share_dict.get('SHORTNAME', ''),
                            'lot_size': share_dict.get('LOTSIZE', 1),
                            'prev_price': share_dict.get('PREVPRICE'),
                            'board': boardid
                        }
            
            shares = list(shares_dict.values())
            
            logger.info(f"✓ Получено {len(shares)} уникальных акций с MOEX (все режимы)")
            
            # Добавляем дубликаты для переименованных тикеров
            additional_shares = []
            for old_ticker, new_ticker in TICKER_MAPPING.items():
                for share in shares:
                    if share['ticker'] == new_ticker:
                        old_share = share.copy()
                        old_share['ticker'] = old_ticker
                        old_share['name'] = f"{share['name']} (старый тикер: {old_ticker})"
                        additional_shares.append(old_share)
                        logger.debug(f"Добавлен маппинг: {old_ticker} -> {new_ticker}")
                        break
            
            if additional_shares:
                shares.extend(additional_shares)
                logger.info(f"✓ Добавлено {len(additional_shares)} алиасов для переименованных акций")
            
            return shares
            
        except Exception as e:
            logger.error(f"Ошибка при получении списка акций: {e}")
            return []
    
    def get_candles(
        self,
        ticker: str,
        from_date: datetime,
        to_date: datetime,
        interval: str = 'day'
    ) -> pd.DataFrame:
        """
        Получить исторические свечи для акции
        
        Args:
            ticker: Тикер инструмента
            from_date: Начальная дата
            to_date: Конечная дата
            interval: Интервал (поддерживается только 'day')
            
        Returns:
            DataFrame с колонками: open, high, low, close, volume
        """
        try:
            # Применяем маппинг для переименованных тикеров
            original_ticker = ticker
            if ticker in TICKER_MAPPING:
                ticker = TICKER_MAPPING[ticker]
                logger.debug(f"Маппинг тикера: {original_ticker} -> {ticker}")
            
            # MOEX ISS возвращает данные порциями по 100 записей
            # Нужно делать несколько запросов с параметром start
            
            all_candles = []
            start = 0
            
            from_str = from_date.strftime('%Y-%m-%d')
            to_str = to_date.strftime('%Y-%m-%d')
            
            while True:
                url = f"{self.BASE_URL}/iss/history/engines/stock/markets/shares/boards/TQBR/securities/{ticker}.json"
                
                params = {
                    'from': from_str,
                    'till': to_str,
                    'start': start,
                    'iss.meta': 'off',
                    'iss.only': 'history',
                    'history.columns': 'TRADEDATE,OPEN,HIGH,LOW,CLOSE,VOLUME'
                }
                
                response = self.session.get(url, params=params)
                response.raise_for_status()
                
                data = response.json()
                
                if 'history' not in data or 'data' not in data['history']:
                    break
                
                rows = data['history']['data']
                
                if not rows:
                    break
                
                all_candles.extend(rows)
                
                # Если получили меньше 100 записей, значит это последняя порция
                if len(rows) < 100:
                    break
                
                start += 100
                time.sleep(0.1)  # Небольшая задержка между запросами
            
            if not all_candles:
                logger.warning(f"Нет свечей для {ticker}")
                return pd.DataFrame()
            
            # Преобразуем в DataFrame
            df = pd.DataFrame(all_candles, columns=['date', 'open', 'high', 'low', 'close', 'volume'])
            
            # Преобразуем типы данных
            df['date'] = pd.to_datetime(df['date'])
            df['open'] = pd.to_numeric(df['open'], errors='coerce')
            df['high'] = pd.to_numeric(df['high'], errors='coerce')
            df['low'] = pd.to_numeric(df['low'], errors='coerce')
            df['close'] = pd.to_numeric(df['close'], errors='coerce')
            df['volume'] = pd.to_numeric(df['volume'], errors='coerce')
            
            # Удаляем строки с NaN в close
            df = df.dropna(subset=['close'])
            
            # Устанавливаем дату как индекс
            df.set_index('date', inplace=True)
            df.sort_index(inplace=True)
            
            logger.debug(f"Получено {len(df)} свечей для {ticker}")
            
            return df
            
        except Exception as e:
            logger.error(f"Ошибка при получении свечей для {ticker}: {e}")
            return pd.DataFrame()
    
    def get_index_constituents(self, index_name: str = 'IMOEX2') -> List[str]:
        """
        Получить состав индекса (список тикеров)
        
        Args:
            index_name: Название индекса
                       'IMOEX' - Индекс МосБиржи (широкий рынок, ~50 акций)
                       'IMOEX2' - Индекс МосБиржи широкого рынка (~100 акций)
                       'MOEXBMI' - Индекс широкого рынка МосБиржи
                       
        Returns:
            Список тикеров
        """
        try:
            logger.info(f"Получение состава индекса {index_name}...")
            
            # Endpoint для получения состава индекса с пагинацией
            url = f"{self.BASE_URL}/iss/statistics/engines/stock/markets/index/analytics/{index_name}.json"
            
            all_tickers = []
            start = 0
            limit = 100  # Максимум за один запрос
            
            while True:
                params = {
                    'iss.meta': 'off',
                    'iss.only': 'analytics',
                    'start': start,
                    'limit': limit
                }
                
                response = self.session.get(url, params=params)
                response.raise_for_status()
                
                data = response.json()
                
                if 'analytics' not in data or 'data' not in data['analytics']:
                    logger.warning(f"Некорректный ответ API для индекса {index_name}")
                    break
                
                # Парсим данные
                columns = data['analytics']['columns']
                rows = data['analytics']['data']
                
                if not rows:
                    break
                
                # Находим индекс колонки с тикером
                ticker_idx = None
                for possible_name in ['ticker', 'TICKER', 'secid', 'SECID']:
                    if possible_name in columns:
                        ticker_idx = columns.index(possible_name)
                        break
                
                if ticker_idx is None:
                    logger.error(f"Не найдена колонка с тикером. Доступные колонки: {columns}")
                    break
                
                # Собираем тикеры
                batch_tickers = [row[ticker_idx] for row in rows if row[ticker_idx]]
                all_tickers.extend(batch_tickers)
                
                # Если получили меньше limit, значит это последняя порция
                if len(rows) < limit:
                    break
                
                start += limit
                time.sleep(0.1)  # Небольшая задержка между запросами
            
            logger.info(f"✓ Получено {len(all_tickers)} акций из индекса {index_name}")
            
            return all_tickers
            
        except Exception as e:
            logger.error(f"Ошибка при получении состава индекса {index_name}: {e}")
            return []
    
    def get_index_value(self, index_name: str) -> Optional[float]:
        """
        Получить текущее значение индекса
        
        Args:
            index_name: Название индекса ('IMOEX' или 'RTSI')
            
        Returns:
            Значение индекса или None
        """
        try:
            # IMOEX - индекс МосБиржи
            # RTSI - индекс РТС
            url = f"{self.BASE_URL}/iss/engines/stock/markets/index/securities/{index_name}.json"
            
            params = {
                'iss.meta': 'off',
                'iss.only': 'marketdata',
                'marketdata.columns': 'LAST'
            }
            
            response = self.session.get(url, params=params)
            response.raise_for_status()
            
            data = response.json()
            
            if 'marketdata' in data and 'data' in data['marketdata']:
                rows = data['marketdata']['data']
                if rows and rows[0] and rows[0][0] is not None:
                    value = float(rows[0][0])
                    logger.debug(f"Значение {index_name}: {value}")
                    return value
            
            logger.warning(f"Нет данных для индекса {index_name}")
            return None
            
        except Exception as e:
            logger.error(f"Ошибка при получении индекса {index_name}: {e}")
            return None
    
    def get_index_data(self, index_name: str, date: datetime) -> Optional[Dict[str, float]]:
        """
        Получить значение индекса и его изменение за конкретную дату
        
        Args:
            index_name: Название индекса:
                       'IMOEX' - Индекс МосБиржи (только основная сессия 10:00-18:50 МСК)
                       'IMOEX2' - Индекс МосБиржи (утренняя + основная + вечерняя сессии)
                       'MOEXBMI' - Индекс широкого рынка (100 акций)
                       'RTSI' - Индекс РТС (в долларах)
            date: Дата для получения данных
            
        Returns:
            Словарь с ключами 'value' (значение) и 'change' (изменение в %) или None
        """
        try:
            # Получаем исторические данные за последние несколько дней
            # чтобы иметь возможность вычислить изменение
            from_date = date - timedelta(days=10)
            to_date = date
            
            url = f"{self.BASE_URL}/iss/history/engines/stock/markets/index/securities/{index_name}.json"
            
            params = {
                'from': from_date.strftime('%Y-%m-%d'),
                'till': to_date.strftime('%Y-%m-%d'),
                'iss.meta': 'off',
                'iss.only': 'history',
                'history.columns': 'TRADEDATE,CLOSE'
            }
            
            response = self.session.get(url, params=params, timeout=10)
            response.raise_for_status()
            
            data = response.json()
            
            if 'history' in data:
                hist = data['history']
                columns = hist.get('columns', [])
                rows = hist.get('data', [])
                
                if not rows:
                    logger.warning(f"Нет исторических данных для индекса {index_name}")
                    return None
                
                # Создаем DataFrame для удобства
                import pandas as pd
                df = pd.DataFrame(rows, columns=columns)
                
                if df.empty:
                    return None
                
                # Преобразуем дату и сортируем
                df['TRADEDATE'] = pd.to_datetime(df['TRADEDATE'])
                df = df.sort_values('TRADEDATE')
                df['CLOSE'] = df['CLOSE'].astype(float)
                
                # Ищем данные за нужную дату
                target_date = pd.Timestamp(date.date())
                target_row = df[df['TRADEDATE'] == target_date]
                
                if target_row.empty:
                    # Если нет данных за точную дату, берем последнюю доступную
                    logger.warning(f"Нет данных за {date.strftime('%Y-%m-%d')}, беру последнюю доступную")
                    target_row = df.tail(1)
                
                current_value = float(target_row.iloc[0]['CLOSE'])
                
                # Вычисляем изменение относительно предыдущего дня
                if len(df) >= 2:
                    prev_row = df[df['TRADEDATE'] < target_row.iloc[0]['TRADEDATE']].tail(1)
                    if not prev_row.empty:
                        prev_value = float(prev_row.iloc[0]['CLOSE'])
                        change_pct = ((current_value - prev_value) / prev_value) * 100
                    else:
                        change_pct = 0.0
                else:
                    change_pct = 0.0
                
                logger.info(f"✓ {index_name}: значение={current_value:.2f}, изменение={change_pct:+.2f}%")
                
                return {
                    'value': current_value,
                    'change': change_pct
                }
            
            logger.warning(f"Не удалось получить данные для индекса {index_name}")
            return None
            
        except Exception as e:
            logger.error(f"Ошибка при получении данных индекса {index_name}: {e}")
            return None

