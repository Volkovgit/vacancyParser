"""
Main orchestration script for vacancy scraper
Coordinates all parsers and exports results to Excel
"""

import argparse
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Dict, Any
from parsers.base_parser import Vacancy
from parsers.hh_parser import HHParser
from parsers.superjob_parser import SuperJobParser
from parsers.habr_parser import HabrParser
from parsers.avito_parser import AvitoParser
from utils.exporter import export_to_excel
from utils.logger import setup_logger
from config import PARSER_CONFIG, SEARCH_PARAMS

logger = setup_logger("main")


def parse_arguments() -> argparse.Namespace:
    """
    Parses command line arguments

    Returns:
        Parsed arguments
    """
    parser = argparse.ArgumentParser(
        description="Vacancy scraper for multiple job sites",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python main.py --period 7
  python main.py --period 30 --output results.xlsx
  python main.py --period 3 --output custom_name.xlsx
        """
    )

    parser.add_argument(
        "--period",
        type=int,
        default=7,
        help="Search period in days (default: 7)"
    )

    parser.add_argument(
        "--output",
        type=str,
        default=None,
        help="Output Excel filename (default: vacancies_DD.MM.YYYY_HH.MM.xlsx)"
    )

    return parser.parse_args()


def run_parser(parser_class, config: Dict[str, Any], search_params: Dict[str, Any]) -> List[Vacancy]:
    """
    Helper function for thread execution

    Args:
        parser_class: Parser class to instantiate
        config: Parser configuration
        search_params: Search parameters

    Returns:
        List of found vacancies
    """
    try:
        parser = parser_class(config)
        vacancies = parser.search(search_params)
        logger.info(f"{parser.__class__.__name__} found {len(vacancies)} vacancies")
        return vacancies
    except Exception as e:
        logger.error(f"Error in {parser_class.__name__}: {e}")
        return []


def main():
    """
    Main orchestration function

    - Argument parsing
    - Parallel parser execution with ThreadPoolExecutor
    - Results aggregation
    - Excel export
    - Summary logging
    """
    # Parse arguments
    args = parse_arguments()

    # Update search period
    search_params = SEARCH_PARAMS.copy()
    search_params["period"] = args.period

    logger.info(f"Starting vacancy search with period: {args.period} days")
    logger.info(f"Keywords: {', '.join(search_params['keywords'])}")

    # Define parsers to run
    parsers = [
        HHParser,
        SuperJobParser,
        HabrParser,
        AvitoParser,
    ]

    # Run parsers in parallel
    all_vacancies = []

    with ThreadPoolExecutor(max_workers=4, thread_name_prefix="parser") as executor:
        # Submit all parser tasks
        futures = {
            executor.submit(run_parser, parser_class, PARSER_CONFIG, search_params): parser_class
            for parser_class in parsers
        }

        # Collect results as they complete
        for future in as_completed(futures):
            parser_class = futures[future]
            try:
                vacancies = future.result()
                all_vacancies.extend(vacancies)
            except Exception as e:
                logger.error(f"Parser {parser_class.__name__} failed: {e}")

    # Summary logging
    logger.info("=" * 60)
    logger.info("SEARCH SUMMARY")
    logger.info("=" * 60)
    logger.info(f"Total vacancies found: {len(all_vacancies)}")

    # Count by source
    source_counts: Dict[str, int] = {}
    for vacancy in all_vacancies:
        source_counts[vacancy.source] = source_counts.get(vacancy.source, 0) + 1

    for source, count in sorted(source_counts.items()):
        logger.info(f"  {source}: {count} vacancies")

    # Export to Excel
    if all_vacancies:
        try:
            output_file = args.output
            output_path = export_to_excel(
                all_vacancies,
                output_file=output_file,
                detect_duplicates=True
            )

            if output_path:
                logger.info("=" * 60)
                logger.info(f"Successfully exported to: {output_path}")
                logger.info("=" * 60)

                # Count duplicates
                duplicate_count = sum(1 for v in all_vacancies if getattr(v, "is_duplicate", False))
                unique_count = len(all_vacancies) - duplicate_count

                logger.info(f"Unique vacancies: {unique_count}")
                logger.info(f"Duplicates: {duplicate_count}")
                logger.info("=" * 60)

                return 0
            else:
                logger.error("Failed to export vacancies")
                return 1

        except Exception as e:
            logger.error(f"Error exporting to Excel: {e}")
            return 1
    else:
        logger.warning("No vacancies found. Excel file not created.")
        return 0


if __name__ == "__main__":
    try:
        exit_code = main()
        sys.exit(exit_code)
    except KeyboardInterrupt:
        logger.info("\nSearch interrupted by user")
        sys.exit(130)
    except Exception as e:
        logger.error(f"Unexpected error: {e}", exc_info=True)
        sys.exit(1)
