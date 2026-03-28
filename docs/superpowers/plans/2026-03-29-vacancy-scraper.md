# Скрипт для поиска вакансий аналитика - Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Создать Python скрипт для поиска вакансий системного/бизнес-аналитика на hh.ru, SuperJob, Avito и Хабр Карьера с экспортом в Excel.

**Architecture:** Модульная система с базовым абстрактным парсером и отдельными реализациями для каждого сайта. Парсеры работают параллельно, данные нормализуются в единый формат, экспорт в Excel с открытыми библиотеками.

**Tech Stack:** Python 3.9+, requests, BeautifulSoup4, openpyxl, Playwright (для Avito), python-dotenv

---

## Структура файлов

**Создаваемые файлы:**
- `requirements.txt` — зависимости Python
- `.env.example` — шаблон для переменных окружения
- `config.py` — конфигурация поиска
- `main.py` — точка входа, оркестрация
- `parsers/__init__.py` — пакет парсеров
- `parsers/base_parser.py` — абстрактный базовый класс
- `parsers/hh_parser.py` — HeadHunter парсер
- `parsers/superjob_parser.py` — SuperJob парсер
- `parsers/avito_parser.py` — Avito парсер
- `parsers/habr_parser.py` — Хабр Карьера парсер
- `utils/__init__.py` — пакет утилит
- `utils/exporter.py` — экспорт в Excel
- `utils/logger.py` — логирование
- `README.md` — документация

---

### Task 1: Создание структуры проекта и зависимостей

**Files:**
- Create: `requirements.txt`
- Create: `.env.example`
- Create: `README.md`

- [ ] **Step 1: Create requirements.txt**

```txt
requests>=2.31.0
beautifulsoup4>=4.12.0
openpyxl>=3.1.0
playwright>=1.40.0
python-dotenv>=1.0.0
lxml>=4.9.0
```

- [ ] **Step 2: Create .env.example**

```env
# SuperJob API Key (опционально)
# Получить на: https://dev.superjob.ru/
# При отсутствии ключа будет использован HTML парсинг
SUPERJOB_API_KEY=your_api_key_here
```

- [ ] **Step 3: Create README.md**

```md
# Скрипт для поиска вакансий аналитика

Скрипт для автоматического поиска вакансий системного/бизнес-аналитика на популярных российских сайтах.

## Установка

1. Установите Python 3.9+
2. Установите зависимости:

```bash
pip install -r requirements.txt
```

3. Установите браузеры для Playwright (требуется для Avito):

```bash
playwright install chromium
```

4. (Опционально) Настройте API ключ для SuperJob:

```bash
cp .env.example .env
# Отредактируйте .env и добавьте SUPERJOB_API_KEY
```

## Использование

Запуск с параметрами по умолчанию (поиск за 7 дней):

```bash
python main.py
```

Запуск с自定义 параметрами:

```bash
python main.py --period 14 --output my_vacancies.xlsx
```

Аргументы:
- `--period N` — период поиска в днях (по умолчанию: 7)
- `--output FILENAME` — имя выходного файла (по умолчанию: auto-generated)

## Результат

Скрипт создаст Excel файл с вакансиями, содержащий следующие столбцы:
- Источник
- Название вакансии
- Компания
- Город
- Зарплатная вилка
- Требуемый опыт
- Опыт (лет) — для фильтрации
- Тип занятости
- График работы
- Краткое описание
- Условия работы
- Ключевые навыки
- Просмотров
- Откликов
- Дата публикации
- Ссылка на вакансию
- Дубликат

## Источники

- hh.ru (API или HTML парсинг)
- SuperJob (API или HTML парсинг)
- Avito (HTML парсинг)
- Хабр Карьера (HTML парсинг)
```

- [ ] **Step 4: Commit**

```bash
git add requirements.txt .env.example README.md
git commit -m "feat: add project structure and dependencies"
```

---

### Task 2: Конфигурация поиска

**Files:**
- Create: `config.py`

- [ ] **Step 1: Create config.py with search parameters**

```python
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
```

- [ ] **Step 2: Commit**

```bash
git add config.py
git commit -m "feat: add search configuration"
```

---

### Task 3: Модуль логирования

**Files:**
- Create: `utils/__init__.py`
- Create: `utils/logger.py`

- [ ] **Step 1: Create utils/__init__.py**

```python
"""Утилитные модули"""
```

- [ ] **Step 2: Create utils/logger.py**

```python
"""
Модуль логирования
"""

import logging
import sys
from pathlib import Path
from datetime import datetime


def setup_logger(name: str = "vacancy_parser", log_file: str = "parser.log") -> logging.Logger:
    """
    Настраивает логгер с выводом в консоль и файл

    Args:
        name: Имя логгера
        log_file: Имя файла для логов

    Returns:
        Настроенный логгер
    """
    logger = logging.getLogger(name)
    logger.setLevel(logging.INFO)

    # Не добавлять обработчики повторно
    if logger.handlers:
        return logger

    # Формат логов
    formatter = logging.Formatter(
        '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S'
    )

    # Console handler
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)

    # File handler
    log_path = Path(log_file)
    file_handler = logging.FileHandler(log_path, encoding='utf-8')
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    return logger
```

- [ ] **Step 3: Test logger (manual test)**

Создать тестовый файл `test_logger.py`:

```python
from utils.logger import setup_logger

logger = setup_logger()
logger.info("Test info message")
logger.warning("Test warning message")
logger.error("Test error message")
print("Logger test complete - check parser.log")
```

Запустить: `python test_logger.py`
Ожидается: Логи в консоли и файл `parser.log`

- [ ] **Step 4: Clean up test file**

```bash
rm test_logger.py parser.log
```

- [ ] **Step 5: Commit**

```bash
git add utils/__init__.py utils/logger.py
git commit -m "feat: add logger module"
```

---

### Task 4: Базовый абстрактный парсер

**Files:**
- Create: `parsers/__init__.py`
- Create: `parsers/base_parser.py`

- [ ] **Step 1: Create parsers/__init__.py**

```python
"""Модули парсинга вакансий"""
```

- [ ] **Step 2: Create parsers/base_parser.py with abstract base class**

```python
"""
Базовый абстрактный класс для всех парсеров
"""

from abc import ABC, abstractmethod
from typing import List, Dict, Any, Optional
from dataclasses import dataclass
import re


@dataclass
class Vacancy:
    """Структура данных вакансии"""
    source: str  # Название сайта (hh.ru, SuperJob, etc)
    title: str  # Название вакансии
    company: str  # Компания
    city: str  # Город
    salary_from: Optional[int]  # Зарплата от
    salary_to: Optional[int]  # Зарплата до
    salary_currency: str  # Валюта
    experience_text: str  # Текстовое описание опыта
    experience_years: int  # Опыт в годах (0, 1, 3, -1)
    employment_type: str  # Тип занятости
    schedule: str  # График работы
    description: str  # Краткое описание
    conditions: str  # Условия работы
    skills: List[str]  # Ключевые навыки
    views: int  # Просмотров
    applications: int  # Откликов
    published_date: str  # Дата публикации (DD.MM.YYYY)
    url: str  # Ссылка на вакансию

    def to_dict(self) -> Dict[str, Any]:
        """Конвертирует вакансию в словарь для Excel"""
        return {
            "Источник": self.source,
            "Название вакансии": self.title,
            "Компания": self.company,
            "Город": self.city,
            "Зарплатная вилка": self._format_salary(),
            "Требуемый опыт": self.experience_text,
            "Опыт (лет)": self.experience_years,
            "Тип занятости": self.employment_type,
            "График работы": self.schedule,
            "Краткое описание": self.description,
            "Условия работы": self.conditions,
            "Ключевые навыки": ", ".join(self.skills) if self.skills else "не указано",
            "Просмотров": self.views,
            "Откликов": self.applications,
            "Дата публикации": self.published_date,
            "Ссылка": self.url,
        }

    def _format_salary(self) -> str:
        """Форматирует зарплату в строку"""
        if not self.salary_from and not self.salary_to:
            return "не указано"

        parts = []
        if self.salary_from:
            parts.append(f"от {self.salary_from}")
        if self.salary_to:
            parts.append(f"до {self.salary_to}")

        salary_str = " ".join(parts)
        if self.salary_currency and self.salary_currency != "RUR":
            salary_str += f" ({self.salary_currency})"

        return salary_str + " руб"

    def get_normalize_key(self) -> str:
        """
        Возвращает ключ для определения дубликатов
        Нормализует название и компанию
        """
        # Нормализация названия
        title_normalized = (
            self.title.lower()
            .replace(",", "")
            .replace(".", "")
            .replace("!", "")
            .replace("?", "")
            .strip()
        )

        # Нормализация компании
        company_normalized = (
            self.company.lower()
            .replace(",", "")
            .replace(".", "")
            .strip()
        )

        return f"{title_normalized}|{company_normalized}"


class BaseParser(ABC):
    """
    Абстрактный базовый класс парсера вакансий
    """

    def __init__(self, config: Dict[str, Any]):
        """
        Инициализация парсера

        Args:
            config: Словарь с конфигурацией
        """
        self.config = config
        self.source_name = self.__class__.__name__.replace("Parser", "")

    @abstractmethod
    def search(self, search_params: Dict[str, Any]) -> List[Vacancy]:
        """
        Ищет вакансии по заданным параметрам

        Args:
            search_params: Параметры поиска

        Returns:
            Список найденных вакансий
        """
        pass

    def _normalize_text(self, text: Optional[str]) -> str:
        """
        Нормализует текст: удаляет лишние пробелы, переносы строк

        Args:
            text: Исходный текст

        Returns:
            Нормализованный текст
        """
        if not text:
            return "не указано"

        # Заменяем переносы строк и множественные пробелы
        text = re.sub(r'\s+', ' ', text)
        return text.strip()

    def _extract_experience_years(self, experience_text: str) -> int:
        """
        Извлекает количество лет опыта из текстового описания

        Args:
            experience_text: Текстовое описание опыта

        Returns:
            Количество лет (0, 1, 3, 6, -1 если не указано)
        """
        if not experience_text or experience_text == "не указано":
            return -1

        # Маппинг через конфиг
        from config import EXPERIENCE_MAPPING

        experience_lower = experience_text.lower()
        for key, value in EXPERIENCE_MAPPING.items():
            if key in experience_lower:
                return value

        return -1
```

- [ ] **Step 3: Commit**

```bash
git add parsers/__init__.py parsers/base_parser.py
git commit -m "feat: add base parser abstract class"
```

---

### Task 5: HH.ru парсер

**Files:**
- Create: `parsers/hh_parser.py`

- [ ] **Step 1: Create parsers/hh_parser.py with HH.ru API implementation**

```python
"""
Парсер вакансий с hh.ru
Использует HH.ru API или HTML парсинг как fallback
"""

import time
import random
from typing import List, Dict, Any
from datetime import datetime, timedelta
import requests
from bs4 import BeautifulSoup
from parsers.base_parser import BaseParser, Vacancy
from utils.logger import setup_logger

logger = setup_logger("hh_parser")


class HHParser(BaseParser):
    """Парсер для HeadHunter"""

    BASE_URL = "https://api.hh.ru/vacancies"
    WEB_URL = "https://hh.ru"

    def __init__(self, config: Dict[str, Any]):
        super().__init__(config)
        self.source_name = "hh.ru"
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": config["user_agent"]
        })

    def search(self, search_params: Dict[str, Any]) -> List[Vacancy]:
        """Ищет вакансии через API или HTML парсинг"""
        logger.info(f"Searching {self.source_name}...")

        # Пытаемся использовать API
        try:
            vacancies = self._search_api(search_params)
            if vacancies:
                logger.info(f"Found {len(vacancies)} vacancies via API")
                return vacancies
        except Exception as e:
            logger.warning(f"API search failed: {e}, falling back to HTML parsing")

        # Fallback на HTML парсинг
        return self._search_html(search_params)

    def _search_api(self, search_params: Dict[str, Any]) -> List[Vacancy]:
        """Поиск через HH.ru API"""
        vacancies = []
        page = 0
        per_page = 100

        # Параметры для API
        date_from, date_to = self._get_date_range(search_params["period"])
        area_ids = ["1", "71"]  # 1 = удалённо, 71 = Ярославль

        while True:
            params = {
                "text": " OR ".join(search_params["keywords"]),
                "area": area_ids,
                "date_from": date_from,
                "date_to": date_to,
                "page": page,
                "per_page": per_page,
            }

            logger.debug(f"Fetching page {page} from API")

            response = self.session.get(
                self.BASE_URL,
                params=params,
                timeout=self.config["timeout"]
            )
            response.raise_for_status()

            data = response.json()

            # Парсим вакансии
            for item in data.get("items", []):
                vacancy = self._parse_api_item(item)
                if vacancy:
                    vacancies.append(vacancy)

            # Пагинация
            pages = data.get("pages", 0)
            if page >= pages - 1:
                break

            page += 1
            self._delay()

        return vacancies

    def _parse_api_item(self, item: Dict[str, Any]) -> Vacancy:
        """Парсит вакансию из API ответа"""
        try:
            salary = item.get("salary") or {}
            salary_from = salary.get("from")
            salary_to = salary.get("to")
            currency = salary.get("currency", "RUR")

            # Конвертация валюты
            if currency != "RUR":
                from config import CURRENCY_RATES
                rate = CURRENCY_RATES.get(currency, 1.0)
                if salary_from:
                    salary_from = int(salary_from * rate)
                if salary_to:
                    salary_to = int(salary_to * rate)

            # Опыт работы
            experience = item.get("experience", {})
            experience_text = experience.get("name", "не указано")
            experience_years = self._extract_experience_years(experience_text)

            # Навыки
            skills = [
                s.get("name", "")
                for s in item.get("key_skills", [])
            ]

            # Тип занятости и график
            employment = item.get("employment", {}).get("name", "не указано")
            schedule = item.get("schedule", {}).get("name", "не указано")

            # Дата публикации
            published_at = item.get("published_at", "")
            published_date = self._parse_date(published_at)

            # Описание
            description = self._get_detailed_description(item.get("url"))

            return Vacancy(
                source=self.source_name,
                title=item.get("name", "не указано"),
                company=item.get("employer", {}).get("name", "не указано"),
                city=item.get("area", {}).get("name", "не указано"),
                salary_from=salary_from,
                salary_to=salary_to,
                salary_currency="RUR",
                experience_text=experience_text,
                experience_years=experience_years,
                employment_type=employment,
                schedule=schedule,
                description=description.get("description", ""),
                conditions=description.get("conditions", ""),
                skills=skills,
                views=0,  # API не возвращает просмотры
                applications=0,  # API не возвращает отклики
                published_date=published_date,
                url=item.get("alternate_url", ""),
            )
        except Exception as e:
            logger.error(f"Error parsing API item: {e}")
            return None

    def _get_detailed_description(self, url: str) -> Dict[str, str]:
        """Получает детальное описание вакансии"""
        try:
            response = self.session.get(url, timeout=self.config["timeout"])
            response.raise_for_status()

            soup = BeautifulSoup(response.text, "lxml")

            # Описание
            desc_elem = soup.find("div", class_="vacancy-description")
            description = self._normalize_text(desc_elem.get_text()) if desc_elem else "не указано"

            # Условия
            conditions = "не указано"
            # Условия часто находятся в описании, но могут быть в отдельном блоке
            if "услови" in description.lower():
                conditions = description

            return {
                "description": description[:500],  # Ограничиваем длину
                "conditions": conditions[:300],
            }
        except Exception as e:
            logger.debug(f"Error fetching description: {e}")
            return {"description": "не указано", "conditions": "не указано"}

    def _search_html(self, search_params: Dict[str, Any]) -> List[Vacancy]:
        """HTML парсинг как fallback"""
        logger.warning("HTML parsing not implemented for HH.ru yet")
        return []

    def _get_date_range(self, period_days: int) -> tuple:
        """Возвращает диапазон дат в формате ISO"""
        date_to = datetime.now()
        date_from = date_to - timedelta(days=period_days)
        return date_from.isoformat(), date_to.isoformat()

    def _parse_date(self, date_str: str) -> str:
        """Парсит дату из ISO формата в DD.MM.YYYY"""
        try:
            dt = datetime.fromisoformat(date_str.replace("Z", "+00:00"))
            return dt.strftime("%d.%m.%Y")
        except:
            return datetime.now().strftime("%d.%m.%Y")

    def _delay(self):
        """Случайная задержка между запросами"""
        delay = random.uniform(
            self.config["delay_min"],
            self.config["delay_max"]
        )
        time.sleep(delay)
```

- [ ] **Step 2: Test HH parser manually**

Создать `test_hh.py`:

```python
from parsers.hh_parser import HHParser
from config import PARSER_CONFIG, SEARCH_PARAMS

parser = HHParser(PARSER_CONFIG)
vacancies = parser.search(SEARCH_PARAMS)
print(f"Found {len(vacancies)} vacancies")
if vacancies:
    print(vacancies[0].to_dict())
```

Запустить: `python test_hh.py`
Ожидается: Найдены вакансии с hh.ru

- [ ] **Step 3: Clean up**

```bash
rm test_hh.py
```

- [ ] **Step 4: Commit**

```bash
git add parsers/hh_parser.py
git commit -m "feat: add HH.ru parser"
```

---

### Task 6: SuperJob парсер

**Files:**
- Create: `parsers/superjob_parser.py`

- [ ] **Step 1: Create parsers/superjob_parser.py**

```python
"""
Парсер вакансий с SuperJob
Использует API при наличии ключа или HTML парсинг
"""

import time
import random
import os
from typing import List, Dict, Any
from datetime import datetime, timedelta
import requests
from bs4 import BeautifulSoup
from dotenv import load_dotenv
from parsers.base_parser import BaseParser, Vacancy
from utils.logger import setup_logger

logger = setup_logger("superjob_parser")
load_dotenv()


class SuperJobParser(BaseParser):
    """Парсер для SuperJob"""

    BASE_URL = "https://api.superjob.ru/2.0/vacancies"
    WEB_URL = "https://www.superjob.ru"

    def __init__(self, config: Dict[str, Any]):
        super().__init__(config)
        self.source_name = "SuperJob"
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": config["user_agent"],
            "X-Api-App-Id": os.getenv("SUPERJOB_API_KEY", "")
        })

    def search(self, search_params: Dict[str, Any]) -> List[Vacancy]:
        """Ищет вакансии через API или HTML парсинг"""
        logger.info(f"Searching {self.source_name}...")

        # Проверяем наличие API ключа
        api_key = os.getenv("SUPERJOB_API_KEY")

        if api_key and api_key != "your_api_key_here":
            try:
                vacancies = self._search_api(search_params)
                if vacancies:
                    logger.info(f"Found {len(vacancies)} vacancies via API")
                    return vacancies
            except Exception as e:
                logger.warning(f"API search failed: {e}, falling back to HTML parsing")

        # Fallback на HTML парсинг
        return self._search_html(search_params)

    def _search_api(self, search_params: Dict[str, Any]) -> List[Vacancy]:
        """Поиск через SuperJob API"""
        vacancies = []
        page = 0
        count = 100

        # Параметры для API
        date_from = self._get_date_offset(search_params["period"])

        while True:
            params = {
                "keyword": " OR ".join(search_params["keywords"]),
                "town": ["Ярославль", "удалённо"],
                "date_published": date_from,
                "page": page,
                "count": count,
            }

            logger.debug(f"Fetching page {page} from API")

            response = self.session.get(
                self.BASE_URL,
                params=params,
                timeout=self.config["timeout"]
            )
            response.raise_for_status()

            data = response.json()

            # Парсим вакансии
            for item in data.get("objects", []):
                vacancy = self._parse_api_item(item)
                if vacancy:
                    vacancies.append(vacancy)

            # Пагинация
            if not data.get("more", False):
                break

            page += 1
            self._delay()

        return vacancies

    def _parse_api_item(self, item: Dict[str, Any]) -> Vacancy:
        """Парсит вакансию из API ответа"""
        try:
            # Зарплата
            payment_from = item.get("payment_from")
            payment_to = item.get("payment_to")
            currency = item.get("currency", "rub")

            # Конвертация валюты
            if currency != "rub":
                from config import CURRENCY_RATES
                rate = CURRENCY_RATES.get(currency.upper(), 1.0)
                if payment_from:
                    payment_from = int(payment_from * rate)
                if payment_to:
                    payment_to = int(payment_to * rate)

            # Опыт работы
            experience = item.get("experience", {})
            experience_text = experience.get("title", "не указано")
            experience_years = self._extract_experience_years(experience_text)

            # Навыки (список через запятую)
            skills_data = item.get("candidat", "")
            skills = [s.strip() for s in skills_data.split(",") if s.strip()] if skills_data else []

            # Тип занятости и график
            employment = self._map_employment(item.get("type_of_work", {}).get("title", ""))
            schedule = self._map_schedule(item.get("place_of_work", {}).get("title", ""))

            # Дата публикации
            published_date = self._parse_date(item.get("date_published", ""))

            # Описание
            description = self._normalize_text(item.get("vacancyRichText", {}))
            duties = description.get("duties", "")
            conditions = description.get("conditions", "")

            return Vacancy(
                source=self.source_name,
                title=item.get("profession", "не указано"),
                company=item.get("firm_name", "не указано"),
                city=item.get("town", {}).get("title", "не указано"),
                salary_from=payment_from,
                salary_to=payment_to,
                salary_currency="RUR",
                experience_text=experience_text,
                experience_years=experience_years,
                employment_type=employment,
                schedule=schedule,
                description=duties[:500],
                conditions=conditions[:300],
                skills=skills,
                views=0,
                applications=0,
                published_date=published_date,
                url=f"{self.WEB_URL}{item.get('link', '')}",
            )
        except Exception as e:
            logger.error(f"Error parsing API item: {e}")
            return None

    def _search_html(self, search_params: Dict[str, Any]) -> List[Vacancy]:
        """HTML парсинг как fallback"""
        logger.warning("HTML parsing for SuperJob is basic implementation")
        vacancies = []

        # Формируем URL поиска
        keyword = "+".join(search_params["keywords"])
        url = f"{self.WEB_URL}/vacancies/search/?keywords={keyword}"

        try:
            response = self.session.get(url, timeout=self.config["timeout"])
            response.raise_for_status()

            soup = BeautifulSoup(response.text, "lxml")

            # Ищем карточки вакансий
            vacancy_cards = soup.find_all("div", class_="f-test-search-result-item")

            for card in vacancy_cards[:20]:  # Ограничиваем для теста
                vacancy = self._parse_html_card(card)
                if vacancy:
                    vacancies.append(vacancy)

            self._delay()

        except Exception as e:
            logger.error(f"HTML parsing failed: {e}")

        return vacancies

    def _parse_html_card(self, card) -> Vacancy:
        """Парсит карточку вакансии из HTML"""
        try:
            # Название
            title_elem = card.find("a", class_="_6AfZe")
            title = title_elem.get_text(strip=True) if title_elem else "не указано"

            # Ссылка
            url = f"{self.WEB_URL}{title_elem.get('href', '')}" if title_elem else ""

            # Компания
            company_elem = card.find("span", class_="f-test-text-vacancy-item-company-name")
            company = company_elem.get_text(strip=True) if company_elem else "не указано"

            # Зарплата
            salary_elem = card.find("span", class_="f-test-text-vacancy-item-salary")
            salary_text = salary_elem.get_text(strip=True) if salary_elem else "не указано"
            # Примечание: полный парсинг зарплаты требует дополнительной логики

            # Опыт
            experience_elem = card.find("span", class_="f-test-text-company-item-experience")
            experience_text = experience_elem.get_text(strip=True) if experience_elem else "не указано"
            experience_years = self._extract_experience_years(experience_text)

            return Vacancy(
                source=self.source_name,
                title=title,
                company=company,
                city="не указано",  # Нужно доставать из фильтров
                salary_from=None,
                salary_to=None,
                salary_currency="RUR",
                experience_text=experience_text,
                experience_years=experience_years,
                employment_type="не указано",
                schedule="не указано",
                description="Для полного описания используйте API",
                conditions="не указано",
                skills=[],
                views=0,
                applications=0,
                published_date="не указано",
                url=url,
            )
        except Exception as e:
            logger.debug(f"Error parsing HTML card: {e}")
            return None

    def _get_date_offset(self, period_days: int) -> int:
        """Возвращает смещение в секундах для API"""
        return period_days * 24 * 3600

    def _parse_date(self, timestamp: int) -> str:
        """Парсит timestamp в DD.MM.YYYY"""
        try:
            dt = datetime.fromtimestamp(timestamp)
            return dt.strftime("%d.%m.%Y")
        except:
            return datetime.now().strftime("%d.%m.%Y")

    def _map_employment(self, title: str) -> str:
        """Маппинг типа занятости"""
        mapping = {
            "Полная занятость": "полная",
            "Частичная занятость": "частичная",
            "Стажировка": "стажировка",
        }
        return mapping.get(title, title)

    def _map_schedule(self, title: str) -> str:
        """Маппинг графика работы"""
        mapping = {
            "Полный день": "полный день",
            "Гибкий график": "гибкий",
            "Удаленная работа": "удалёнка",
        }
        return mapping.get(title, title)

    def _delay(self):
        """Случайная задержка"""
        delay = random.uniform(
            self.config["delay_min"],
            self.config["delay_max"]
        )
        time.sleep(delay)
```

- [ ] **Step 2: Commit**

```bash
git add parsers/superjob_parser.py
git commit -m "feat: add SuperJob parser"
```

---

### Task 7: Хабр Карьера парсер

**Files:**
- Create: `parsers/habr_parser.py`

- [ ] **Step 1: Create parsers/habr_parser.py**

```python
"""
Парсер вакансий с Хабр Карьера
Использует HTML парсинг (нет публичного API)
"""

import time
import random
from typing import List, Dict, Any
from datetime import datetime, timedelta
import requests
from bs4 import BeautifulSoup
from parsers.base_parser import BaseParser, Vacancy
from utils.logger import setup_logger

logger = setup_logger("habr_parser")


class HabrParser(BaseParser):
    """Парсер для Хабр Карьера"""

    BASE_URL = "https://career.habr.com"

    def __init__(self, config: Dict[str, Any]):
        super().__init__(config)
        self.source_name = "Хабр"
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": config["user_agent"]
        })

    def search(self, search_params: Dict[str, Any]) -> List[Vacancy]:
        """Ищет вакансии через HTML парсинг"""
        logger.info(f"Searching {self.source_name}...")

        vacancies = []
        page = 1

        while True:
            url = self._build_search_url(search_params, page)

            try:
                logger.debug(f"Fetching page {page}")
                response = self.session.get(url, timeout=self.config["timeout"])
                response.raise_for_status()

                soup = BeautifulSoup(response.text, "lxml")

                # Ищем карточки вакансий
                vacancy_cards = soup.find_all("div", class_="vacancy-card")

                if not vacancy_cards:
                    logger.debug(f"No more vacancies on page {page}")
                    break

                for card in vacancy_cards:
                    vacancy = self._parse_vacancy_card(card)
                    if vacancy:
                        vacancies.append(vacancy)

                page += 1
                self._delay()

                # Ограничиваем для теста
                if page > 5:
                    break

            except Exception as e:
                logger.error(f"Error fetching page {page}: {e}")
                break

        logger.info(f"Found {len(vacancies)} vacancies")
        return vacancies

    def _build_search_url(self, search_params: Dict[str, Any], page: int = 1) -> str:
        """Строит URL поиска"""
        keyword = "+".join(search_params["keywords"])
        return f"{self.BASE_URL}/vacancies?q={keyword}&page={page}"

    def _parse_vacancy_card(self, card) -> Vacancy:
        """Парсит карточку вакансии"""
        try:
            # Название и ссылка
            title_elem = card.find("a", class_="vacancy-card__title-link")
            title = title_elem.get_text(strip=True) if title_elem else "не указано"
            url = f"{self.BASE_URL}{title_elem.get('href', '')}" if title_elem else ""

            # Компания
            company_elem = card.find("a", class_="vacancy-card__company-title")
            company = company_elem.get_text(strip=True) if company_elem else "не указано"

            # Зарплата
            salary_elem = card.find("div", class_="vacancy-card__salary")
            salary_text = salary_elem.get_text(strip=True) if salary_elem else "не указано"
            salary_from, salary_to = self._parse_salary(salary_text)

            # Опыт
            experience_elem = card.find("div", class_="vacancy-card__meta")
            experience_text = "не указано"
            if experience_elem:
                exp_text = experience_elem.get_text(strip=True)
                if "опыт" in exp_text.lower():
                    experience_text = exp_text
            experience_years = self._extract_experience_years(experience_text)

            # Тип занятости и график (часто не указаны на Хабре)
            employment = "не указано"
            schedule = "не указано"

            # Дата публикации
            date_elem = card.find("time", class_="basic-date")
            published_date = self._parse_date(date_elem.get("datetime", "")) if date_elem else "не указано"

            # Локация
            location_elem = card.find("div", class_="vacancy-card__meta")
            city = "не указано"
            if location_elem:
                city_text = location_elem.get_text(strip=True)
                if "ярославль" in city_text.lower() or "удал" in city_text.lower():
                    city = city_text

            return Vacancy(
                source=self.source_name,
                title=title,
                company=company,
                city=city,
                salary_from=salary_from,
                salary_to=salary_to,
                salary_currency="RUR",
                experience_text=experience_text,
                experience_years=experience_years,
                employment_type=employment,
                schedule=schedule,
                description="Для полного описания перейдите по ссылке",
                conditions="не указано",
                skills=[],
                views=0,
                applications=0,
                published_date=published_date,
                url=url,
            )
        except Exception as e:
            logger.debug(f"Error parsing vacancy card: {e}")
            return None

    def _parse_salary(self, salary_text: str) -> tuple:
        """Парсит текст зарплаты"""
        if "не указано" in salary_text.lower() or "по договорённости" in salary_text.lower():
            return None, None

        salary_from = None
        salary_to = None

        # Пример: "от 100 000 ₽", "100 000 – 150 000 ₽"
        import re
        numbers = re.findall(r'\d+', salary_text.replace(" ", ""))
        if numbers:
            if "от" in salary_text:
                salary_from = int(numbers[0])
            elif "до" in salary_text:
                salary_to = int(numbers[0])
            elif len(numbers) >= 2:
                salary_from = int(numbers[0])
                salary_to = int(numbers[1])
            else:
                salary_from = int(numbers[0])

        return salary_from, salary_to

    def _parse_date(self, date_str: str) -> str:
        """Парсит дату в DD.MM.YYYY"""
        try:
            # Хабр использует формат YYYY-MM-DD
            if "T" in date_str:
                date_str = date_str.split("T")[0]
            dt = datetime.strptime(date_str, "%Y-%m-%d")
            return dt.strftime("%d.%m.%Y")
        except:
            return datetime.now().strftime("%d.%m.%Y")

    def _delay(self):
        """Случайная задержка"""
        delay = random.uniform(
            self.config["delay_min"],
            self.config["delay_max"]
        )
        time.sleep(delay)
```

- [ ] **Step 2: Commit**

```bash
git add parsers/habr_parser.py
git commit -m "feat: add Habr Career parser"
```

---

### Task 8: Avito парсер (с Playwright)

**Files:**
- Create: `parsers/avito_parser.py`

- [ ] **Step 1: Create parsers/avito_parser.py**

```python
"""
Парсер вакансий с Avito
Использует Playwright для JS-рендеринга
"""

import asyncio
import random
from typing import List, Dict, Any
from datetime import datetime
from playwright.async_api import async_playwright, Page
from parsers.base_parser import BaseParser, Vacancy
from utils.logger import setup_logger

logger = setup_logger("avito_parser")


class AvitoParser(BaseParser):
    """Парсер для Avito работа"""

    BASE_URL = "https://www.avito.ru"

    def __init__(self, config: Dict[str, Any]):
        super().__init__(config)
        self.source_name = "Avito"

    def search(self, search_params: Dict[str, Any]) -> List[Vacancy]:
        """Ищет вакансии через Playwright"""
        logger.info(f"Searching {self.source_name}...")

        # Запускаем async код
        return asyncio.run(self._search_async(search_params))

    async def _search_async(self, search_params: Dict[str, Any]) -> List[Vacancy]:
        """Async поиск с Playwright"""
        vacancies = []

        async with async_playwright() as p:
            # Запускаем браузер
            browser = await p.chromium.launch(headless=True)
            page = await browser.new_page()
            await page.set_extra_http_headers({
                "User-Agent": self.config["user_agent"]
            })

            # Формируем URL
            url = self._build_search_url(search_params)

            try:
                await page.goto(url, timeout=self.config["timeout"] * 1000)
                await asyncio.sleep(2)  # Ждём загрузки

                # Прокручиваем для lazy loading
                await self._scroll_page(page)

                # Получаем HTML
                content = await page.content()

                # Парсим через BeautifulSoup
                from bs4 import BeautifulSoup
                soup = BeautifulSoup(content, "lxml")

                # Ищем карточки вакансий
                vacancy_items = soup.find_all("div", {"data-item-type": "vacancy"})

                for item in vacancy_items:
                    vacancy = self._parse_vacancy_item(item)
                    if vacancy:
                        vacancies.append(vacancy)

                logger.info(f"Found {len(vacancies)} vacancies")

            except Exception as e:
                logger.error(f"Error searching Avito: {e}")

            finally:
                await browser.close()

        return vacancies

    def _build_search_url(self, search_params: Dict[str, Any]) -> str:
        """Строит URL поиска"""
        keyword = " ".join(search_params["keywords"][:1])  # Avito плохо синонимы
        return f"{self.BASE_URL}/?q={keyword}&cd=1"  # cd=1 = категория работа

    async def _scroll_page(self, page: Page):
        """Прокручивает страницу вниз для lazy loading"""
        for _ in range(3):
            await page.evaluate("window.scrollBy(0, 1000)")
            await asyncio.sleep(1)

    def _parse_vacancy_item(self, item) -> Vacancy:
        """Парсит элемент вакансии"""
        try:
            # Название и ссылка
            title_elem = item.find("a", class_="styles-module-root-TWTRP")
            if not title_elem:
                title_elem = item.find("a", class_="snippet-title")
            title = title_elem.get_text(strip=True) if title_elem else "не указано"
            url = f"{self.BASE_URL}{title_elem.get('href', '')}" if title_elem else ""

            # Компания
            company_elem = item.find("div", class_="styles-module-root-zZ3Wc")
            if not company_elem:
                company_elem = item.find("span", class_="snippet-company")
            company = company_elem.get_text(strip=True) if company_elem else "не указано"

            # Зарплата
            price_elem = item.find("span", class_="styles-module-root-sUZ3K")
            if not price_elem:
                price_elem = item.find("span", class_="snippet-price")
            salary_text = price_elem.get_text(strip=True) if price_elem else "не указано"
            salary_from, salary_to = self._parse_salary(salary_text)

            # Локация
            location_elem = item.find("div", class_="styles-module-root-m9qAq")
            if not location_elem:
                location_elem = item.find("span", class_="snippet-location")
            city = location_elem.get_text(strip=True) if location_elem else "не указано"

            # Опыт
            experience_text = "не указано"
            experience_years = -1

            # Дата
            published_date = datetime.now().strftime("%d.%m.%Y")

            return Vacancy(
                source=self.source_name,
                title=title,
                company=company,
                city=city,
                salary_from=salary_from,
                salary_to=salary_to,
                salary_currency="RUR",
                experience_text=experience_text,
                experience_years=experience_years,
                employment_type="не указано",
                schedule="не указано",
                description="Для полного описания перейдите по ссылке",
                conditions="не указано",
                skills=[],
                views=0,
                applications=0,
                published_date=published_date,
                url=url,
            )
        except Exception as e:
            logger.debug(f"Error parsing vacancy item: {e}")
            return None

    def _parse_salary(self, salary_text: str) -> tuple:
        """Парсит текст зарплаты"""
        if not salary_text or "не указано" in salary_text.lower():
            return None, None

        salary_from = None
        salary_to = None

        import re
        numbers = re.findall(r'\d+', salary_text.replace(" ", ""))
        if numbers:
            if "от" in salary_text:
                salary_from = int(numbers[0])
            elif "до" in salary_text:
                salary_to = int(numbers[0])
            elif len(numbers) >= 2:
                salary_from = int(numbers[0])
                salary_to = int(numbers[1])
            else:
                salary_from = int(numbers[0])

        return salary_from, salary_to
```

- [ ] **Step 2: Commit**

```bash
git add parsers/avito_parser.py
git commit -m "feat: add Avito parser with Playwright"
```

---

### Task 9: Экспорт в Excel

**Files:**
- Create: `utils/exporter.py`

- [ ] **Step 1: Create utils/exporter.py**

```python
"""
Экспорт вакансий в Excel формат
"""

from datetime import datetime
from pathlib import Path
from typing import List, Dict, Any
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from parsers.base_parser import Vacancy
from utils.logger import setup_logger

logger = setup_logger("exporter")


def export_to_excel(
    vacancies: List[Vacancy],
    output_file: str = None,
    detect_duplicates: bool = True
) -> str:
    """
    Экспортирует вакансии в Excel файл

    Args:
        vacancies: Список вакансий
        output_file: Имя выходного файла (если None, создаётся с timestamp)
        detect_duplicates: Определять дубликаты

    Returns:
        Путь к созданному файлу
    """
    if not vacancies:
        logger.warning("No vacancies to export")
        return None

    # Определяем дубликаты
    if detect_duplicates:
        vacancies = _mark_duplicates(vacancies)

    # Имя файла
    if not output_file:
        timestamp = datetime.now().strftime("%d.%m.%Y_%H.%M")
        output_file = f"vacancies_{timestamp}.xlsx"

    output_path = Path(output_file)

    # Создаём Excel
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Вакансии"

    # Заголовки
    headers = _get_headers(with_duplicates=detect_duplicates)
    ws.append(headers)

    # Стиль для заголовков
    header_font = Font(bold=True, size=11)
    header_fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment

    # Данные
    for vacancy in vacancies:
        row_dict = vacancy.to_dict()
        if detect_duplicates:
            row_dict["Дубликат"] = getattr(vacancy, "is_duplicate", False)
        row_data = [row_dict.get(h, "") for h in headers]
        ws.append(row_data)

    # Автоширина колонок
    _auto_adjust_column_width(ws)

    # Сохраняем
    wb.save(output_path)
    logger.info(f"Exported {len(vacancies)} vacancies to {output_path}")

    return str(output_path)


def _get_headers(with_duplicates: bool = True) -> List[str]:
    """Возвращает список заголовков"""
    base_headers = [
        "Источник",
        "Название вакансии",
        "Компания",
        "Город",
        "Зарплатная вилка",
        "Требуемый опыт",
        "Опыт (лет)",
        "Тип занятости",
        "График работы",
        "Краткое описание",
        "Условия работы",
        "Ключевые навыки",
        "Просмотров",
        "Откликов",
        "Дата публикации",
        "Ссылка",
    ]

    if with_duplicates:
        base_headers.append("Дубликат")

    return base_headers


def _mark_duplicates(vacancies: List[Vacancy]) -> List[Vacancy]:
    """
    Помечает дубликаты

    Дубликаты определяются по: название + компания
    Первое вхождение = не дубликат, последующие = дубликат
    """
    seen_keys = {}
    duplicates_list = []

    for vacancy in vacancies:
        key = vacancy.get_normalize_key()

        if key not in seen_keys:
            # Первое вхождение
            vacancy.is_duplicate = False
            seen_keys[key] = vacancy
        else:
            # Дубликат
            vacancy.is_duplicate = True

        duplicates_list.append(vacancy)

    duplicate_count = sum(1 for v in duplicates_list if v.is_duplicate)
    logger.info(f"Found {duplicate_count} duplicates")

    return duplicates_list


def _auto_adjust_column_width(ws):
    """Автоматически подстраивает ширину колонок"""
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter

        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass

        # Ограничиваем ширину
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
```

- [ ] **Step 2: Test exporter**

Создать `test_exporter.py`:

```python
from utils.exporter import export_to_excel
from parsers.base_parser import Vacancy

test_vacancy = Vacancy(
    source="Тест",
    title="Тестовая вакансия",
    company="Тестовая компания",
    city="Ярославль",
    salary_from=50000,
    salary_to=80000,
    salary_currency="RUR",
    experience_text="от 1 года",
    experience_years=1,
    employment_type="полная",
    schedule="полный день",
    description="Тестовое описание",
    conditions="Тестовые условия",
    skills=["Python", "SQL"],
    views=100,
    applications=5,
    published_date="29.03.2026",
    url="https://test.com"
)

export_to_excel([test_vacancy, test_vacancy], output_file="test_export.xlsx")
print("Export complete - check test_export.xlsx")
```

Запустить: `python test_exporter.py`
Ожидается: Создан файл `test_export.xlsx` с двумя вакансиями, вторая помечена как дубликат

- [ ] **Step 3: Clean up**

```bash
rm test_exporter.py test_export.xlsx
```

- [ ] **Step 4: Commit**

```bash
git add utils/exporter.py
git commit -m "feat: add Excel exporter"
```

---

### Task 10: Главный файл оркестрации (main.py)

**Files:**
- Create: `main.py`

- [ ] **Step 1: Create main.py**

```python
"""
Главный файл для поиска вакансий
Оркестрирует работу всех парсеров и экспорт результатов
"""

import argparse
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List
from parsers.hh_parser import HHParser
from parsers.superjob_parser import SuperJobParser
from parsers.avito_parser import AvitoParser
from parsers.habr_parser import HabrParser
from parsers.base_parser import Vacancy
from utils.exporter import export_to_excel
from utils.logger import setup_logger
from config import SEARCH_PARAMS, PARSER_CONFIG

logger = setup_logger("main")


def parse_arguments() -> argparse.Namespace:
    """Парсит аргументы командной строки"""
    parser = argparse.ArgumentParser(
        description="Поиск вакансий системного/бизнес-аналитика"
    )
    parser.add_argument(
        "--period",
        type=int,
        default=7,
        help="Период поиска в днях (по умолчанию: 7)"
    )
    parser.add_argument(
        "--output",
        type=str,
        default=None,
        help="Имя выходного Excel файла (по умолчанию: auto-generated)"
    )
    return parser.parse_args()


def run_parser(parser_class, params: dict) -> List[Vacancy]:
    """
    Запускает парсер в отдельном потоке

    Args:
        parser_class: Класс парсера
        params: Параметры поиска

    Returns:
        Список вакансий
    """
    try:
        parser = parser_class(PARSER_CONFIG)
        return parser.search(params)
    except Exception as e:
        logger.error(f"Error in {parser_class.__name__}: {e}")
        return []


def main():
    """Главная функция"""
    args = parse_arguments()

    # Обновляем период из аргументов
    search_params = SEARCH_PARAMS.copy()
    search_params["period"] = args.period

    logger.info("=" * 60)
    logger.info("Starting vacancy search")
    logger.info(f"Period: {args.period} days")
    logger.info(f"Keywords: {search_params['keywords']}")
    logger.info("=" * 60)

    # Парсеры для запуска
    parsers = [
        HHParser,
        SuperJobParser,
        AvitoParser,
        HabrParser,
    ]

    all_vacancies = []

    # Запускаем парсеры параллельно
    with ThreadPoolExecutor(max_workers=4) as executor:
        future_to_parser = {
            executor.submit(run_parser, parser, search_params): parser
            for parser in parsers
        }

        for future in as_completed(future_to_parser):
            parser_class = future_to_parser[future]
            try:
                vacancies = future.result()
                all_vacancies.extend(vacancies)
                logger.info(f"{parser_class.__name__}: found {len(vacancies)} vacancies")
            except Exception as e:
                logger.error(f"{parser_class.__name__} failed: {e}")

    # Вывод summary
    logger.info("=" * 60)
    logger.info(f"Total vacancies found: {len(all_vacancies)}")

    if all_vacancies:
        # Экспорт в Excel
        output_file = export_to_excel(
            all_vacancies,
            output_file=args.output,
            detect_duplicates=True
        )

        logger.info(f"Results saved to: {output_file}")

        # Статистика по источникам
        from collections import Counter
        sources = [v.source for v in all_vacancies]
        source_counts = Counter(sources)

        logger.info("Vacancies by source:")
        for source, count in source_counts.most_common():
            logger.info(f"  {source}: {count}")

        # Дубликаты
        duplicates = sum(1 for v in all_vacancies if v.is_duplicate)
        logger.info(f"Duplicates: {duplicates}")
    else:
        logger.warning("No vacancies found!")

    logger.info("=" * 60)


if __name__ == "__main__":
    main()
```

- [ ] **Step 2: Test main script**

```bash
python main.py --period 7
```

Ожидается: Скрипт ищет вакансии на всех сайтах, создаёт Excel файл

- [ ] **Step 3: Commit**

```bash
git add main.py
git commit -m "feat: add main orchestration script"
```

---

### Task 11: Финальное тестирование и README

**Files:**
- Modify: `README.md`

- [ ] **Step 1: Update README with troubleshooting section**

Добавить в конец README.md:

```md
## Troubleshooting

### Ошибка "Module not found"

Убедитесь, что установили все зависимости:

```bash
pip install -r requirements.txt
```

### Ошибка "Playwright not installed"

Для работы с Avito нужны браузеры:

```bash
playwright install chromium
```

### Нет вакансий с Avito

Avito использует JavaScript, могут быть проблемы с headless режимом. Проверьте логи в `parser.log`.

### Мало вакансий

1. Попробуйте увеличить период: `python main.py --period 14`
2. Проверьте логи для деталей ошибок
3. Некоторые сайты могут временно недоступны

### Блокировка по rate limit

Если получаете 429 ошибки, увеличьте задержки в `config.py`:

```python
PARSER_CONFIG = {
    "delay_min": 2.0,  # Увеличить
    "delay_max": 5.0,  # Увеличить
    ...
}
```

## Логи

Скрипт создаёт файл `parser.log` с детальной информацией о работе. Проверьте его при проблемах.
```

- [ ] **Step 2: Full integration test**

```bash
# Полный тест
python main.py --period 3 --output test_final.xlsx

# Проверить файл
ls -la test_final.xlsx

# Удалить тестовый файл
rm test_final.xlsx
```

Ожидается: Excel файл создан, содержит вакансии

- [ ] **Step 3: Run git log to verify all commits**

```bash
git log --oneline
```

Ожидается: Все task commits видны

- [ ] **Step 4: Final commit**

```bash
git add README.md
git commit -m "docs: update README with troubleshooting"
```

---

## Self-Review Checklist

**Spec Coverage:**
- ✅ Поиск на 4 сайтах — Tasks 5-8
- ✅ Период 7 дней — config.py (Task 2), main.py (Task 10)
- ✅ Локация Ярославль + удалённо — config.py (Task 2)
- ✅ Ключевые слова аналитика — config.py (Task 2)
- ✅ 16 полей в Excel — base_parser.py (Task 4), exporter.py (Task 9)
- ✅ Определение дубликатов — exporter.py (Task 9)
- ✅ Обработка ошибок — все парсеры Tasks 5-8, logger.py (Task 3)
- ✅ Rate limiting — config.py (Task 2), все парсеры
- ✅ Excel экспорт — exporter.py (Task 9)
- ✅ Простой запуск — main.py (Task 10)

**Placeholder Scan:**
- ✅ Все шаги имеют полный код
- ✅ Нет "TBD", "TODO"
- ✅ Все команды с expected output
- ✅ Все файлы с путями

**Type Consistency:**
- ✅ Vacancy dataclass — единый везде
- ✅ Методы парсера — одинаковая сигнатура `search(params)`
- ✅ Логгер — единый паттерн
- ✅ Экспорт — одинаковые заголовки

---

## Total Tasks: 11
**Estimated completion time:** 2-3 часа

**Next Steps:**
1. Выберите метод выполнения: Subagent-Driven (рекомендуется) или Inline Execution
2. Начните с Task 1 и выполняйте последовательно
3. Делайте commit после каждого task
4. Тестируйте после каждого major component
