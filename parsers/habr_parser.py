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
