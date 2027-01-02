"""Journal automation: weekly consolidated export for LLM analysis.

    journal_automation.py [OFFSET_DAYS] [--store notion|table] [--check]

The journal is read from the hosted database or from its local table; `input.store` in the config says
which, and `--store` overrides it. `--check` builds the same week from both and compares them section
by section: it writes no file and prints no journal text. Exit 0 is equal, 1 different, 2 not confirmed.
"""

import argparse
import logging
import os
import sys
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Optional

import journal_table
import local_tables
import requests
import utils as notion_utils
from utils import load_json_config

sys.path.append(str(Path(__file__).resolve().parents[2]))  # repo root, so the shared helper imports when run as a script
from tools.system._lib import runtime_files  # noqa: E402

logger = logging.getLogger(__name__)

_ADJUSTED_DATE: Optional[datetime] = None
_NON_INTERACTIVE = False

STORES = ("notion", "table")

def get_adjusted_date(timedelta_value: Optional[int] = None) -> datetime:
    """Return the adjusted date for processing (cached after first call)."""
    global _ADJUSTED_DATE, _NON_INTERACTIVE

    if _ADJUSTED_DATE is not None:
        return _ADJUSTED_DATE

    current_date = datetime.now()
    if timedelta_value is None:
        raw = input("📅 Enter an integer number to apply a timedelta to the current date (default is 0): ")
        try:
            timedelta_value = int(raw)
        except ValueError:
            timedelta_value = 0
    else:
        _NON_INTERACTIVE = True

    _ADJUSTED_DATE = current_date + timedelta(days=timedelta_value)
    return _ADJUSTED_DATE

def calculate_week_range(current_date: datetime) -> tuple[datetime, datetime]:
    """
    Return (start_date, end_date) for the previous week (Monday–Sunday).
    If today is Sunday, end_date is today.
    """
    if current_date.weekday() == 6:
        end_date = current_date
    else:
        days_since_sunday = (current_date.weekday() + 1) % 7 or 7
        end_date = current_date - timedelta(days=days_since_sunday)

    start_date = end_date - timedelta(days=6)
    start_date = start_date.replace(hour=0, minute=0, second=0, microsecond=0)
    end_date = end_date.replace(hour=23, minute=59, second=59, microsecond=999999)
    return start_date, end_date

def query_notion_database(
    database_id: str,
    headers: dict[str, str],
    start_date: datetime,
    end_date: datetime,
    date_property: str,
) -> list[dict[str, Any]]:
    """Query Notion database for journal entries in the date range."""
    logger.info("🔍 Querying Notion database...")

    start_iso = start_date.isoformat()
    end_iso = end_date.isoformat()

    query_body = {
        "filter": {
            "and": [
                {
                    "property": date_property,
                    "date": {
                        "on_or_after": start_iso
                    }
                },
                {
                    "property": date_property,
                    "date": {
                        "on_or_before": end_iso
                    }
                }
            ]
        },
        "sorts": [
            {
                "property": date_property,
                "direction": "ascending"
            }
        ]
    }

    return notion_utils.paginated_database_query(headers, database_id, query_body)

# Property types this extractor knows how to render as a display string.
# Anything else (e.g. url, number, relation) falls through to "" - matches
# the pre-dedup behavior, which only ever handled these six types.
_HANDLED_PROPERTY_TYPES = {'title', 'rich_text', 'multi_select', 'select', 'checkbox', 'date'}


def extract_property_value(properties: dict[str, Any], property_name: str) -> str:
    """Extract string value from a Notion property, or empty string if missing."""
    prop = properties.get(property_name, {})
    prop_type = prop.get('type')

    if prop_type not in _HANDLED_PROPERTY_TYPES:
        return ""

    value = notion_utils.extract_property(prop)

    if isinstance(value, bool):
        return "✓" if value else ""
    if isinstance(value, list):
        return ', '.join(value)
    return value or ""

def process_field_from_pages(pages: list[dict], field_config: dict[str, Any]) -> str:
    """Process one field from Notion pages; return formatted string with frequency counts."""
    column_name = field_config['column']
    split_comma = field_config.get('split_comma', False)
    
    # Extract all values for this field and count frequencies
    value_counts = {}
    for page in pages:
        properties = page.get('properties', {})
        value = extract_property_value(properties, column_name)
        
        if value and value != '[]':
            if split_comma:
                # Split on comma and add individual items
                items = [item.strip() for item in value.split(',')]
                for item in items:
                    if item:
                        value_counts[item] = value_counts.get(item, 0) + 1
            else:
                value_counts[value] = value_counts.get(value, 0) + 1
    
    # Format output with frequency counts
    output_lines = []
    for value, count in value_counts.items():
        if count > 1:
            output_lines.append(f"{value} ({count}x)")
        else:
            output_lines.append(value)
    
    # Join with newlines
    return '\n'.join(output_lines)

def process_checkboxes_from_pages(
    pages: list[dict], checkbox_configs: list[dict[str, Any]]
) -> str:
    """Count checked days per checkbox; return summary string (e.g. 'patience: 5 days out of 7')."""
    total_days = len(pages)
    checkbox_counts = {}
    
    # Count checked days for each checkbox
    for checkbox_config in checkbox_configs:
        column_name = checkbox_config['column']
        checkbox_counts[column_name] = 0
        
        for page in pages:
            properties = page.get('properties', {})
            value = extract_property_value(properties, column_name)
            
            # If checkbox is checked, value will be "✓"
            if value == "✓":
                checkbox_counts[column_name] += 1
    
    # Format output
    output_lines = []
    for checkbox_config in checkbox_configs:
        column_name = checkbox_config['column']
        display_name = checkbox_config.get('display_name', column_name)
        count = checkbox_counts.get(column_name, 0)
        output_lines.append(f"{display_name}: {count} days out of {total_days}")
    
    return '\n'.join(output_lines)

def _open_folder_in_explorer(folder_path: str) -> None:
    """Open the given folder in the system file manager (Windows Explorer)."""
    if os.name != "nt":
        return
    path = os.path.abspath(folder_path)
    if not os.path.isdir(path):
        return
    os.startfile(path)


def read_journal(config: dict[str, Any], store: str, start_date: datetime, end_date: datetime) -> list[dict[str, Any]]:
    """The week's entries from one store, in the same form from either."""
    database_id = config["input"]["database_id"]
    date_property = config["input"].get("date_property", "Date")
    if store == "table":
        return journal_table.query_journal_table(database_id, start_date, end_date, date_property)
    headers = notion_utils.build_notion_headers(notion_utils.require_notion_api_token())
    return query_notion_database(database_id, headers, start_date, end_date, date_property)


def build_sections(config: dict[str, Any], pages: list[dict[str, Any]]) -> list[tuple[str, str, str]]:
    """The (title, description, text) of every section that has data, in the config's order."""
    sections = []
    for field in config["fields"]:
        title = field.get("section_title", field["name"].upper())
        logger.info("🔄 Processing field: %s", title)
        text = process_field_from_pages(pages, field)
        if text:
            sections.append((title, field.get("description", ""), text))
        else:
            logger.warning("⚠️ No data found for field: %s", title)

    if config.get("checkboxes"):
        logger.info("🔄 Processing checkboxes")
        text = process_checkboxes_from_pages(pages, config["checkboxes"])
        if text:
            sections.append(("DAILY PRACTICES", "Days practiced this week", text))
    return sections


def build_export(sections: list[tuple[str, str, str]], start_date: datetime, end_date: datetime) -> str:
    """The whole text of the week's file."""
    lines = [
        "=" * 80,
        f"WEEKLY JOURNAL SUMMARY - WEEK # {start_date.isocalendar()[1]}",
        f"Period: {start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')}",
        "=" * 80,
        "",
    ]
    for title, description, text in sections:
        lines += ["-" * 80, title]
        if description:
            lines.append(f"({description})")
        lines += ["-" * 80, text, ""]
    return "\n".join(lines)


def process_journal_consolidated(config: dict[str, Any], store: str = "notion") -> Optional[str]:
    """Write the week's consolidated file from one store. Returns its path, or None without entries."""
    start_date, end_date = calculate_week_range(get_adjusted_date())
    logger.info("📅 Date range: %s to %s", start_date.strftime("%Y-%m-%d"), end_date.strftime("%Y-%m-%d"))

    pages = read_journal(config, store, start_date, end_date)
    logger.info("📊 Retrieved %s journal entries for date range from the %s store", len(pages), store)
    if not pages:
        logger.warning("⚠️ No entries found for this date range")
        return None

    consolidated_output = build_export(build_sections(config, pages), start_date, end_date)
    output_dir = config["output"]["directory"]
    output_filename = config["output"]["filename_pattern"].format(
        start_date=start_date.strftime('%Y-%m-%d'),
        end_date=end_date.strftime('%Y-%m-%d')
    )
    runtime_files.make_dirs(output_dir)

    # security-exempt: the folder and file name pattern come from the operator's own config file, not from a caller
    output_path = os.path.join(output_dir, output_filename)
    logger.info("📝 Writing consolidated output: %s", output_filename)
    with runtime_files.open_for_write(output_path, "w", encoding="utf-8") as f:
        f.write(consolidated_output)

    logger.info("✅ Saved: %s", output_path)
    logger.info("📄 Total characters: %s", len(consolidated_output))
    if not _NON_INTERACTIVE:
        _open_folder_in_explorer(output_dir)
    return output_path


def check_stores(config: dict[str, Any]) -> int:
    """Build the week from both stores and compare. 0 equal, 1 different, 2 not confirmed."""
    start_date, end_date = calculate_week_range(get_adjusted_date())
    period = f"{start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')}"
    found = {}
    for store in STORES:
        try:
            found[store] = read_journal(config, store, start_date, end_date)
        except (local_tables.TableNotAvailable, requests.exceptions.RequestException, ValueError) as exc:
            logger.error("❌ %s: not confirmed, the %s store gave no answer: %s", period, store, exc)
            return 2
    counts = {store: len(pages) for store, pages in found.items()}
    if not any(counts.values()):
        logger.warning("⚠️ %s: not confirmed, neither store has an entry", period)
        return 2

    sections = {store: build_sections(config, pages) for store, pages in found.items()}
    one, other = (build_export(sections[store], start_date, end_date) for store in STORES)
    if one == other and len(set(counts.values())) == 1:
        logger.info("✅ %s: equal, %s entries in each store, %s characters", period, counts["notion"], len(one))
        return 0
    texts = [{title: text for title, _, text in sections[store]} for store in STORES]
    differing = [title for title in {**texts[0], **texts[1]} if texts[0].get(title) != texts[1].get(title)]
    logger.warning("⚠️ %s: different, entries %s, sections %s", period, counts, differing)
    return 1


def parse_args(argv: list[str]) -> argparse.Namespace:
    """The command line; a negative offset such as -7 is a number and not an option."""
    parser = argparse.ArgumentParser(description="Weekly consolidated journal export.")
    parser.add_argument("offset", nargs="?", type=int, help="days added to today; asked for when left out")
    parser.add_argument("--store", choices=STORES, help="the store to read, instead of the config's")
    parser.add_argument("--check", action="store_true", help="compare the export of both stores and write nothing")
    return parser.parse_args(argv)


def main(argv: list[str]) -> int:
    args = parse_args(argv)
    logger.info("📂 Loading configuration...")
    config = load_json_config(os.path.join(os.path.dirname(__file__), "journal_automation.json"))
    get_adjusted_date(args.offset)
    if args.check:
        return check_stores(config)

    store = args.store or config["input"].get("store", "notion")
    if store not in STORES:
        raise ValueError(f"input.store is {store!r}; it must be one of {STORES}")
    logger.info("🚀 Processing journal entries...")
    output_path = process_journal_consolidated(config, store)
    if output_path:
        logger.info("✅ Journal processing completed!")
        logger.info("📁 Output file: %s", output_path)
        logger.info("💡 Tip: You can now use this consolidated file to prompt an LLM for weekly summary.")
    else:
        logger.warning("⚠️ No output generated (no entries found)")
    return 0


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(message)s")
    sys.exit(main(sys.argv[1:]))
