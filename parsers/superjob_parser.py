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
            description = self._normalize_text(item.get("vacancyRichText", ""))
            duties = description[:500] if description else "не указано"
            conditions = "не указано"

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
                description=duties,
                conditions=conditions,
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
