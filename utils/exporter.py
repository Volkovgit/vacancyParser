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
