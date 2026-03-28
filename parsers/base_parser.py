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
    salary_currency: Optional[str]  # Валюта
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
            "Ключевые навыки": ", ".join([s for s in self.skills if s]) if self.skills else "не указано",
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
