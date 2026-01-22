"""
Модуль для отправки файлов в Telegram канал
"""

import logging
from pathlib import Path
from typing import Optional
from datetime import datetime

from telegram import Bot
from telegram.error import TelegramError
from telegram.constants import ParseMode

logger = logging.getLogger(__name__)


class TelegramSender:
    """Класс для отправки файлов и сообщений в Telegram канал"""
    
    def __init__(self, bot_token: str, channel_id: str):
        """
        Инициализация отправителя
        
        Args:
            bot_token: Токен Telegram бота
            channel_id: ID канала для отправки
        """
        self.bot = Bot(token=bot_token)
        self.channel_id = channel_id
        logger.info("TelegramSender инициализирован")
    
    async def send_file(
        self, 
        file_path: str, 
        caption: Optional[str] = None,
        parse_mode: str = ParseMode.HTML
    ) -> bool:
        """
        Отправка файла в Telegram канал
        
        Args:
            file_path: Путь к файлу для отправки
            caption: Подпись к файлу (опционально)
            parse_mode: Режим парсинга текста (HTML или Markdown)
            
        Returns:
            True если отправка успешна, False если произошла ошибка
        """
        try:
            file_path = Path(file_path)
            
            if not file_path.exists():
                logger.error(f"Файл не найден: {file_path}")
                return False
            
            logger.info(f"Отправка файла {file_path.name} в Telegram канал {self.channel_id}")
            
            with open(file_path, 'rb') as file:
                await self.bot.send_document(
                    chat_id=self.channel_id,
                    document=file,
                    caption=caption,
                    parse_mode=parse_mode,
                    filename=file_path.name
                )
            
            logger.info(f"✓ Файл {file_path.name} успешно отправлен в Telegram")
            return True
            
        except TelegramError as e:
            logger.error(f"Ошибка Telegram API при отправке файла: {e}")
            return False
        except Exception as e:
            logger.error(f"Неожиданная ошибка при отправке файла: {e}", exc_info=True)
            return False
    
    async def send_message(
        self, 
        text: str, 
        parse_mode: str = ParseMode.HTML
    ) -> bool:
        """
        Отправка текстового сообщения в Telegram канал
        
        Args:
            text: Текст сообщения
            parse_mode: Режим парсинга текста (HTML или Markdown)
            
        Returns:
            True если отправка успешна, False если произошла ошибка
        """
        try:
            logger.info(f"Отправка сообщения в Telegram канал {self.channel_id}")
            
            await self.bot.send_message(
                chat_id=self.channel_id,
                text=text,
                parse_mode=parse_mode
            )
            
            logger.info("✓ Сообщение успешно отправлено в Telegram")
            return True
            
        except TelegramError as e:
            logger.error(f"Ошибка Telegram API при отправке сообщения: {e}")
            return False
        except Exception as e:
            logger.error(f"Неожиданная ошибка при отправке сообщения: {e}", exc_info=True)
            return False


def send_market_report(
    bot_token: str, 
    channel_id: str, 
    file_path: str,
    date: Optional[datetime] = None
) -> bool:
    """
    Синхронная функция-обертка для отправки отчета о рынке в Telegram
    Отправляет сначала текстовый отчет, затем файл Excel
    
    Args:
        bot_token: Токен Telegram бота
        channel_id: ID канала для отправки
        file_path: Путь к Excel файлу
        date: Дата отчета (если None, используется текущая дата)
        
    Returns:
        True если отправка успешна, False если произошла ошибка
    """
    import asyncio
    from report_generator import ReportGenerator
    
    if date is None:
        date = datetime.now()
    
    try:
        # Генерируем комбинированный статистический отчет
        logger.info("Генерация статистического отчета...")
        report_gen = ReportGenerator(file_path)
        report_text = report_gen.generate_combined_report(date)
        
        logger.info(f"Отчет сгенерирован ({len(report_text)} символов)")
        
        # Создаем асинхронную функцию для отправки
        async def send_async():
            sender = TelegramSender(bot_token, channel_id)
            
            # Отправляем сначала текстовый отчет
            logger.info("Отправка текстового отчета...")
            result1 = await sender.send_message(report_text)
            
            if not result1:
                logger.error("Не удалось отправить текстовый отчет")
                return False
            
            logger.info("✓ Текстовый отчет отправлен")
            
            # Затем отправляем файл с короткой подписью
            logger.info("Отправка файла Excel...")
            file_caption = "📎 Полный отчет по рынку"
            result2 = await sender.send_file(file_path, file_caption)
            
            if result2:
                logger.info("✓ Файл Excel отправлен")
            else:
                logger.error("Не удалось отправить файл Excel")
            
            return result1 and result2
        
        # Запускаем асинхронную функцию
        return asyncio.run(send_async())
        
    except Exception as e:
        logger.error(f"Ошибка при отправке отчета в Telegram: {e}", exc_info=True)
        return False


