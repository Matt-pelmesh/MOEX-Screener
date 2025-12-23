# 🚀 НАЧНИТЕ ЗДЕСЬ

## Добро пожаловать!

Это автоматический скринер для обновления данных о российском фондовом рынке в Excel.

---

## ⚡ Быстрый старт (5 минут)

### 1️⃣ Установите зависимости

**Windows**: Двойной клик на `setup.bat`

**Linux/Mac**:
```bash
pip install -r requirements.txt
```

### 2️⃣ Настройте токен

1. Получите токен на [tinkoff.ru/invest/settings](https://www.tinkoff.ru/invest/settings/)
2. Скопируйте файл `env_template.txt` → `.env`
3. Откройте `.env` и вставьте токен:
   ```env
   TINKOFF_TOKEN=ваш_токен_здесь
   ```

### 3️⃣ Проверьте подключение

```bash
python test_connection.py
```

Должно быть: ✓ Все тесты пройдены успешно!

### 4️⃣ Запустите обновление

**Windows**: Двойной клик на `run.bat`

**Linux/Mac**:
```bash
python market_screener.py
```

### 5️⃣ Проверьте результат

Откройте `Сила рынка.xlsx` - должна быть новая строка с данными!

---

## 📚 Документация

Выберите нужный документ:

### Для новичков
- 📖 **[QUICKSTART.md](QUICKSTART.md)** - Быстрый старт (5 шагов)
- 📚 **[INSTALL_GUIDE.md](INSTALL_GUIDE.md)** - Подробная установка

### Для пользователей
- 📖 **[README.md](README.md)** - Основная документация
- 💡 **[USAGE_EXAMPLES.md](USAGE_EXAMPLES.md)** - Примеры использования

### Для разработчиков
- 🏗️ **[PROJECT_STRUCTURE.md](PROJECT_STRUCTURE.md)** - Структура проекта

---

## 🎯 Что делает скрипт?

1. ✅ Получает цены закрытия за предыдущий торговый день
2. ✅ Рассчитывает EMA (10, 30, 50, 100, 200)
3. ✅ Считает количество и процент акций выше каждого EMA
4. ✅ Распределяет акции по диапазонам изменения цены
5. ✅ Получает значения индексов IMOEX и RTSI
6. ✅ Добавляет новую строку в Excel

---

## 🛠️ Основные команды

```bash
# Обновить данные
python market_screener.py

# Проверить подключение к API
python test_connection.py

# Проверить структуру Excel
python inspect_excel.py

# Получить список всех акций
python update_tickers.py
```

---

## 📂 Структура файлов

```
📦 Проект
├── 🐍 Python модули
│   ├── market_screener.py       ← Главный файл
│   ├── tinkoff_api_client.py    ← Работа с API
│   ├── analytics_calculator.py  ← Расчеты EMA
│   ├── excel_manager.py         ← Работа с Excel
│   └── config.py                ← Настройки
│
├── 🔧 Вспомогательные
│   ├── test_connection.py       ← Тест API
│   ├── inspect_excel.py         ← Проверка Excel
│   └── update_tickers.py        ← Список акций
│
├── 📚 Документация
│   ├── START_HERE.md            ← Вы здесь!
│   ├── QUICKSTART.md            ← Быстрый старт
│   ├── README.md                ← Полная документация
│   ├── INSTALL_GUIDE.md         ← Установка
│   ├── USAGE_EXAMPLES.md        ← Примеры
│   └── PROJECT_STRUCTURE.md     ← Структура
│
├── ⚙️ Конфигурация
│   ├── requirements.txt         ← Зависимости
│   ├── .env                     ← Ваши настройки (создайте!)
│   ├── env_template.txt         ← Шаблон настроек
│   └── .gitignore              ← Исключения Git
│
└── 🪟 Windows
    ├── setup.bat                ← Установка
    └── run.bat                  ← Запуск
```

---

## ❓ Проблемы?

### "Python не найден"
→ Установите Python 3.8+ с [python.org](https://www.python.org/downloads/)

### "Authentication failed"
→ Проверьте токен в файле `.env`

### "FileNotFoundError"
→ Укажите полный путь к Excel в `.env`:
```env
EXCEL_FILE_PATH=D:\Full\Path\To\Сила рынка.xlsx
```

### "Permission denied"
→ Закройте Excel-файл перед запуском скрипта

### Другие проблемы?
→ Откройте [INSTALL_GUIDE.md](INSTALL_GUIDE.md#устранение-неполадок)

---

## 📧 Поддержка

- 📋 Логи: смотрите `market_screener.log`
- 📖 Документация: читайте файлы .md
- 🐛 Баги: создайте issue на GitHub

---

## 🎓 Следующие шаги

После успешного первого запуска:

1. ✅ Настройте автоматический запуск (см. [USAGE_EXAMPLES.md](USAGE_EXAMPLES.md#сценарий-9-автоматический-запуск-каждый-день-windows))
2. ✅ Проверьте список акций (возможно, добавьте новые)
3. ✅ Настройте резервное копирование Excel
4. ✅ Изучите дополнительные возможности в [USAGE_EXAMPLES.md](USAGE_EXAMPLES.md)

---

## 📊 Что внутри Excel?

### Вкладка "Весь рынок"
~260 акций российских компаний

### Вкладка "Широкий рынок"
99 наиболее ликвидных акций

### Данные на каждую дату
- Дата
- Значения индексов (IMOEX, RTSI)
- Количество и % акций выше каждого EMA
- Распределение по диапазонам изменения цены

---

## 🚀 Готовы начать?

1. Запустите `setup.bat` (Windows) или `pip install -r requirements.txt`
2. Создайте `.env` с вашим токеном
3. Запустите `test_connection.py`
4. Запустите `market_screener.py`

**Все готово!** 🎉

---

## 📌 Полезные ссылки

- [Tinkoff Invest API](https://www.tinkoff.ru/invest/settings/) - получить токен
- [Python.org](https://www.python.org/downloads/) - скачать Python
- [openpyxl документация](https://openpyxl.readthedocs.io/) - работа с Excel

---

**Версия**: 1.0.0  
**Создано**: Декабрь 2024  
**Лицензия**: MIT

---

💡 **Совет**: Добавьте эту папку в избранное для быстрого доступа!

📖 **Начните с**: [QUICKSTART.md](QUICKSTART.md) для пошаговой инструкции

