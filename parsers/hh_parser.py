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

            # Описание (используем snippet из API вместо подробного)
            snippet = self._normalize_text(item.get("snippet", {}).get("responsibility", ""))
            if not snippet or snippet == "не указано":
                snippet = item.get("snippet", {}).get("requirement", "")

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
                description=snippet[:500] if snippet else "Для полного описания перейдите по ссылке",
                conditions="не указано",
                skills=skills,
                views=0,  # API не возвращает просмотры
                applications=0,  # API не возвращает отклики
                published_date=published_date,
                url=item.get("alternate_url", ""),
            )
        except Exception as e:
            logger.error(f"Error parsing API item: {e}")
            return None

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
