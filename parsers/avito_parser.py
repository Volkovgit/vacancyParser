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
