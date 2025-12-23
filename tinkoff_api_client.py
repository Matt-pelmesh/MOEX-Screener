"""
Модуль для работы с Tinkoff Invest API через REST
"""

import logging
from datetime import datetime, timedelta
from typing import Optional, Dict, List
import time

import pandas as pd
import requests

logger = logging.getLogger(__name__)


class TinkoffAPIClient:
    """Клиент для работы с Tinkoff Invest REST API"""
    
    # Используем gRPC-web endpoint для более стабильной работы
    BASE_URL = "https://invest-public-api.tinkoff.ru/rest"
    
    # Маппинг проблемных тикеров (неторгуемый → торгуемый)
    TICKER_MAPPING = {
        'HHRU': 'HEAD',  # HeadHunter: HHRU нет данных → HEAD есть данные
    }
    
    def __init__(self, token: str):
        """
        Инициализация клиента
        
        Args:
            token: Токен для доступа к API
        """
        self.token = token
        self.session = requests.Session()
        self.session.headers.update({
            'Authorization': f'Bearer {token}',
            'Content-Type': 'application/json',
            'accept': 'application/json',
            'x-app-name': 'market_screener'
        })
        # Кэш для FIGI и акций
        self._figi_cache = {}
        self._all_shares = None  # Кэш для списка всех акций
        logger.info("TinkoffAPIClient инициализирован")
    
    def __enter__(self):
        """Контекстный менеджер - вход"""
        return self
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        """Контекстный менеджер - выход"""
        self.close()
    
    def close(self):
        """Закрытие соединения"""
        if self.session:
            self.session.close()
            self.session = None
    
    def get_all_russian_shares(self, limit: Optional[int] = None) -> List[Dict]:
        """
        Получить список всех российских акций с Московской биржи
        
        Args:
            limit: Ограничение количества акций (None = все)
            
        Returns:
            Список словарей с информацией об акциях
        """
        # Проверяем кэш
        if self._all_shares is not None:
            logger.info(f"Использую кэшированный список акций ({len(self._all_shares)} шт.)")
            return self._all_shares[:limit] if limit else self._all_shares
        
        try:
            logger.info("Получение списка всех российских акций...")
            
            url = f"{self.BASE_URL}/tinkoff.public.invest.api.contract.v1.InstrumentsService/Shares"
            payload = {"instrumentStatus": "INSTRUMENT_STATUS_BASE"}
            
            response = self.session.post(url, json=payload)
            response.raise_for_status()
            
            data = response.json()
            
            if 'instruments' not in data:
                logger.error("Нет данных об акциях в ответе API")
                return []
            
            # Фильтруем только российские акции (страна риска RU, рубли)
            russian_shares = []
            for instrument in data['instruments']:
                country = instrument.get('countryOfRisk', '')
                currency = instrument.get('currency', '')
                ticker = instrument.get('ticker', '')
                
                # Берем только российские акции в рублях
                if country == 'RU' and currency == 'rub' and ticker:
                    # Пропускаем тикеры из маппинга (неторгуемые варианты)
                    if ticker in self.TICKER_MAPPING:
                        logger.debug(f"Пропускаем {ticker} (есть в маппинге, будет заменен на {self.TICKER_MAPPING[ticker]})")
                        continue
                    
                    russian_shares.append({
                        'ticker': ticker,
                        'figi': instrument.get('figi'),
                        'name': instrument.get('name'),
                        'sector': instrument.get('sector', 'Другое'),
                        'exchange': instrument.get('exchange', 'unknown'),
                    })
            
            # Сохраняем в кэш
            self._all_shares = russian_shares
            
            logger.info(f"✓ Получено {len(russian_shares)} российских акций")
            
            return russian_shares[:limit] if limit else russian_shares
            
        except Exception as e:
            logger.error(f"Ошибка при получении списка акций: {e}")
            return []
    
    def get_figi_by_ticker(self, ticker: str) -> Optional[str]:
        """
        Получить FIGI по тикеру через FindInstrument (быстрый поиск)
        
        Args:
            ticker: Тикер инструмента
            
        Returns:
            FIGI инструмента или None
        """
        # Проверяем маппинг проблемных тикеров
        if ticker in self.TICKER_MAPPING:
            mapped_ticker = self.TICKER_MAPPING[ticker]
            logger.debug(f"Тикер {ticker} заменен на {mapped_ticker} (маппинг)")
            ticker = mapped_ticker
        
        # Проверяем кэш
        if ticker in self._figi_cache:
            return self._figi_cache[ticker]
        
        try:
            # Используем FindInstrument для быстрого поиска конкретного тикера
            url = f"{self.BASE_URL}/tinkoff.public.invest.api.contract.v1.InstrumentsService/FindInstrument"
            payload = {"query": ticker}
            
            response = self.session.post(url, json=payload)
            response.raise_for_status()
            
            data = response.json()
            
            if 'instruments' in data:
                # Ищем точное совпадение тикера и тип "share" с API торговлей
                candidates = []
                for instrument in data['instruments']:
                    if (instrument.get('ticker') == ticker and 
                        instrument.get('instrumentType') == 'share' and
                        instrument.get('apiTradeAvailableFlag') == True):
                        candidates.append(instrument)
                
                if not candidates:
                    logger.warning(f"FIGI не найден для тикера {ticker} (нет торгуемых инструментов)")
                    return None
                
                # Приоритет для класса TQBR (основной режим торгов на Мосбирже)
                for instrument in candidates:
                    if instrument.get('classCode') == 'TQBR':
                        figi = instrument.get('figi')
                        self._figi_cache[ticker] = figi
                        logger.debug(f"FIGI для {ticker}: {figi} (TQBR)")
                        return figi
                
                # Если TQBR не найден, берем первый доступный
                figi = candidates[0].get('figi')
                self._figi_cache[ticker] = figi
                logger.debug(f"FIGI для {ticker}: {figi}")
                return figi
            
            logger.warning(f"FIGI не найден для тикера {ticker}")
            return None
                
        except Exception as e:
            logger.error(f"Ошибка при получении FIGI для {ticker}: {e}")
            return None
    
    def get_candles(
        self,
        ticker: str,
        from_date: datetime,
        to_date: datetime,
        interval: str = 'day'
    ) -> pd.DataFrame:
        """
        Получить исторические свечи
        
        Args:
            ticker: Тикер инструмента
            from_date: Начальная дата
            to_date: Конечная дата
            interval: Интервал свечей ('day' по умолчанию)
            
        Returns:
            DataFrame с данными свечей
        """
        figi = self.get_figi_by_ticker(ticker)
        if not figi:
            return pd.DataFrame()
        
        try:
            # Преобразование строки интервала
            interval_map = {
                'day': 'CANDLE_INTERVAL_DAY',
                '1min': 'CANDLE_INTERVAL_1_MIN',
                '5min': 'CANDLE_INTERVAL_5_MIN',
                'hour': 'CANDLE_INTERVAL_HOUR',
            }
            candle_interval = interval_map.get(interval, 'CANDLE_INTERVAL_DAY')
            
            # Получение свечей
            candles = []
            current_from = from_date
            
            # API имеет ограничение на количество свечей за один запрос
            # Разбиваем на периоды по 1 году
            while current_from < to_date:
                current_to = min(current_from + timedelta(days=365), to_date)
                
                url = f"{self.BASE_URL}/tinkoff.public.invest.api.contract.v1.MarketDataService/GetCandles"
                
                # Форматируем даты в RFC3339
                from_str = current_from.strftime('%Y-%m-%dT%H:%M:%SZ')
                to_str = current_to.strftime('%Y-%m-%dT%H:%M:%SZ')
                
                payload = {
                    "figi": figi,
                    "from": from_str,
                    "to": to_str,
                    "interval": candle_interval
                }
                
                logger.debug(f"Запрос свечей: {from_str} - {to_str}")
                
                response = self.session.post(url, json=payload)
                
                if response.status_code != 200:
                    logger.error(f"Ошибка API: {response.status_code}, {response.text}")
                    break
                
                response.raise_for_status()
                
                data = response.json()
                if 'candles' in data and data['candles']:
                    candles.extend(data['candles'])
                    logger.debug(f"Получено {len(data['candles'])} свечей")
                
                current_from = current_to
                time.sleep(0.1)  # Задержка между запросами
            
            # Преобразование в DataFrame
            if not candles:
                logger.warning(f"Нет свечей для {ticker}")
                return pd.DataFrame()
            
            data = []
            for candle in candles:
                data.append({
                    'time': candle['time'],
                    'open': self._quotation_to_float(candle.get('open', {})),
                    'high': self._quotation_to_float(candle.get('high', {})),
                    'low': self._quotation_to_float(candle.get('low', {})),
                    'close': self._quotation_to_float(candle.get('close', {})),
                    'volume': candle.get('volume', 0),
                })
            
            df = pd.DataFrame(data)
            df['time'] = pd.to_datetime(df['time'])
            df = df.sort_values('time').reset_index(drop=True)
            
            logger.info(f"Получено {len(df)} свечей для {ticker}")
            return df
                
        except Exception as e:
            logger.error(f"Ошибка при получении свечей для {ticker}: {e}")
            return pd.DataFrame()
    
    def get_index_figi(self, index_ticker: str) -> Optional[str]:
        """
        Получить FIGI индекса
        
        Args:
            index_ticker: Тикер индекса (IMOEX, RTSI и т.д.)
            
        Returns:
            FIGI индекса или None
        """
        # Проверяем кэш
        if index_ticker in self._figi_cache:
            return self._figi_cache[index_ticker]
        
        # Известные индексы с правильными FIGI
        known_indices = {
            'IMOEX': 'BBG00KDWPPW2',   # Индекс МосБиржи
            'IMOEX2': 'BBG00KDWPPW3',  # Индекс МосБиржи полный
            'RTSI': 'BBG000NJ9048',    # Индекс РТС
            'RTS': 'BBG000NJ9048',     # Альтернативное название для RTSI
        }
        
        if index_ticker in known_indices:
            figi = known_indices[index_ticker]
            self._figi_cache[index_ticker] = figi
            logger.info(f"FIGI для индекса {index_ticker}: {figi}")
            return figi
        
        # Если не известен, пробуем найти через FindInstrument
        try:
            url = f"{self.BASE_URL}/tinkoff.public.invest.api.contract.v1.InstrumentsService/FindInstrument"
            payload = {"query": index_ticker}
            
            response = self.session.post(url, json=payload)
            response.raise_for_status()
            
            data = response.json()
            
            if 'instruments' in data:
                # Ищем именно индекс с точным совпадением тикера
                for instrument in data['instruments']:
                    if (instrument.get('ticker') == index_ticker and 
                        instrument.get('instrumentType') == 'index'):
                        figi = instrument.get('figi')
                        self._figi_cache[index_ticker] = figi
                        logger.info(f"FIGI для индекса {index_ticker}: {figi}")
                        return figi
        
        except Exception as e:
            logger.debug(f"Не удалось найти индекс {index_ticker} через API: {e}")
        
        logger.warning(f"FIGI не найден для индекса {index_ticker}")
        return None
    
    def get_index_value(self, index_ticker: str, date: datetime = None) -> Optional[float]:
        """
        Получить последнее значение индекса
        
        Args:
            index_ticker: Тикер индекса (IMOEX, RTSI и т.д.)
            date: Дата (не используется, оставлен для совместимости)
            
        Returns:
            Последнее значение индекса или None
            
        Note:
            Исторические данные для индексов недоступны через API.
            Возвращается последняя доступная цена через GetLastPrices.
        """
        try:
            # Получаем правильный FIGI для индекса
            figi = self.get_index_figi(index_ticker)
            
            if not figi:
                logger.warning(f"Не удалось получить FIGI для индекса {index_ticker}")
                return None
            
            # Используем GetLastPrices для получения последней цены
            url = f"{self.BASE_URL}/tinkoff.public.invest.api.contract.v1.MarketDataService/GetLastPrices"
            
            payload = {"figi": [figi]}
            
            logger.debug(f"Запрос последней цены индекса {index_ticker} (FIGI: {figi})")
            
            response = self.session.post(url, json=payload)
            
            if response.status_code != 200:
                logger.warning(f"API вернул статус {response.status_code} для индекса {index_ticker}")
                return None
            
            data = response.json()
            
            if 'lastPrices' in data and data['lastPrices']:
                for price_data in data['lastPrices']:
                    if price_data.get('figi') == figi:
                        # Проверяем наличие цены
                        if 'price' in price_data:
                            price_value = self._quotation_to_float(price_data['price'])
                            
                            if price_value > 0:
                                logger.info(f"Последняя цена индекса {index_ticker}: {price_value:.2f}")
                                return price_value
                            else:
                                logger.warning(f"Цена индекса {index_ticker} равна 0 (возможно, торги не идут)")
                                return None
                        else:
                            logger.warning(f"Нет данных о цене для индекса {index_ticker} (lastPriceType: {price_data.get('lastPriceType')})")
                            return None
            
            logger.warning(f"Нет данных о последней цене для индекса {index_ticker}")
            return None
            
        except Exception as e:
            logger.error(f"Ошибка при получении значения индекса {index_ticker}: {e}")
            return None
    
    @staticmethod
    def _quotation_to_float(quotation: Dict) -> float:
        """
        Конвертация Quotation в float
        
        Args:
            quotation: Словарь с полями units и nano из API
            
        Returns:
            Значение в float
        """
        if not quotation:
            return 0.0
        units = quotation.get('units', 0)
        nano = quotation.get('nano', 0)
        return float(units) + float(nano) / 1e9

