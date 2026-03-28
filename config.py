"""
Конфигурация поиска вакансий
"""

from datetime import datetime, timedelta
from typing import List, Dict, Any

# Параметры поиска
SEARCH_PARAMS: Dict[str, Any] = {
    "keywords": [
        "системный аналитик",
        "бизнес аналитик",
        "system analyst",
        "business analyst"
    ],
    "experience": None,  # None = все уровни
    "employment": ["full", "part", "internship"],
    "schedule": ["remote", "fullDay", "flex"],
    "area": ["Ярославль", "удалённо"],
    "period": 7,  # Дней
}

# Конфигурация парсеров
PARSER_CONFIG: Dict[str, Any] = {
    "delay_min": 1.0,  # Минимальная задержка между запросами (сек)
    "delay_max": 3.0,  # Максимальная задержка
    "timeout": 30,     # Timeout для HTTP запросов
    "user_agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "max_retries": 3,  # Максимальное количество попыток при ошибке
}

# Коды городов для API
AREA_CODES: Dict[str, str] = {
    "Ярославль": "71",  # HH.ru area code
    "удалённо": "remote",  # Для удалённой работы
}

# Валюты для конвертации
CURRENCY_RATES: Dict[str, float] = {
    "RUR": 1.0,
    "USD": 92.0,
    "EUR": 99.0,
    "KZT": 0.20,
}

# Маппинг опыта для числового поля
EXPERIENCE_MAPPING: Dict[str, int] = {
    "не требуется": 0,
    "нет опыта": 0,
    "от 1 года": 1,
    "от 1 года до 3 лет": 1,
    "от 3 лет": 3,
    "от 3 до 6 лет": 3,
    "от 6 лет": 6,
}

def get_date_period(days: int) -> tuple[str, str]:
    """
    Возвращает период поиска в формате YYYY-MM-DD

    Args:
        days: Количество дней для поиска

    Returns:
        Кортеж (date_from, date_to)
    """
    date_to = datetime.now()
    date_from = date_to - timedelta(days=days)
    return date_from.strftime("%Y-%m-%d"), date_to.strftime("%Y-%m-%d")
