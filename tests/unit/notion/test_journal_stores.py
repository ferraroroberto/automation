"""The weekly journal export: the same text from either store, and a check that never takes silence for equal."""

import sys
import unittest
from datetime import datetime
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[3] / "tools" / "notion"))

import journal_automation  # noqa: E402
import journal_table  # noqa: E402
import local_tables  # noqa: E402

KINDS = {"Date": "date", "win": "rich_text", "mood": "multi_select", "calm": "checkbox"}
CONFIG = {
    "input": {"database_id": "db"},
    "fields": [{"name": "win", "column": "win", "section_title": "WIN", "description": "wins"},
               {"name": "mood", "column": "mood", "split_comma": True}],
    "checkboxes": [{"column": "calm"}],
}
START, END = datetime(2020, 1, 6), datetime(2020, 1, 12, 23, 59, 59)
EXPORT = "\n".join([
    "=" * 80, "WEEKLY JOURNAL SUMMARY - WEEK # 2", "Period: 2020-01-06 to 2020-01-12", "=" * 80, "",
    "-" * 80, "WIN", "(wins)", "-" * 80, "tea (2x)", "",
    "-" * 80, "MOOD", "-" * 80, "happy (2x)\ntired", "",
    "-" * 80, "DAILY PRACTICES", "(Days practiced this week)", "-" * 80, "calm: 1 days out of 2", ""])


def hosted(day, win, mood, calm):
    return {"properties": {
        "Date": {"type": "date", "date": {"start": day, "end": None}},
        "win": {"type": "rich_text", "rich_text": [{"plain_text": win[:2]}, {"plain_text": win[2:]}]},
        "mood": {"type": "multi_select", "multi_select": [{"name": name} for name in mood]},
        "calm": {"type": "checkbox", "checkbox": calm}}}


HOSTED = [hosted("2020-01-06", "tea", ["happy", "tired"], True), hosted("2020-01-07", "tea", ["happy"], False)]


class FakeTable:
    def __init__(self, second_win="tea"):
        self.values = [{"Date": "2020-01-06", "win": "tea", "mood": ["happy", "tired"], "calm": True},
                       {"Date": "2020-01-07", "win": second_win, "mood": ["happy"], "calm": False}]
        self.asked = {}

    def describe(self):
        return {"properties": [{"name": name, "type": kind} for name, kind in KINDS.items()]}

    def rows(self, **asked):
        self.asked = asked
        return [{"id": f"{n:032x}", "created_at": "", "edited_at": "", "values": values} for n, values in enumerate(self.values)]


def table_pages(table):
    return journal_table.read_week(table, START, END, "Date")


class ExportTests(unittest.TestCase):
    def test_both_stores_give_the_same_expected_text(self) -> None:
        for pages in (HOSTED, table_pages(FakeTable())):
            sections = journal_automation.build_sections(CONFIG, pages)
            self.assertEqual(journal_automation.build_export(sections, START, END), EXPORT)

    def test_the_table_is_asked_for_whole_days_in_order(self) -> None:
        table = FakeTable()
        table_pages(table)
        self.assertEqual(table.asked["filter"]["and"][0]["date"], {"on_or_after": "2020-01-06"})
        self.assertEqual(table.asked["filter"]["and"][1]["date"], {"on_or_before": "2020-01-12"})
        self.assertEqual(table.asked["sorts"], [{"property": "Date", "direction": "ascending"}])

    def test_empty_values_add_nothing(self) -> None:
        for kind in ("rich_text", "multi_select", "select", "date"):
            prop = {"x": local_tables.as_property(kind, None)}
            self.assertEqual(journal_automation.extract_property_value(prop, "x"), "")


class CheckTests(unittest.TestCase):
    def check(self, hosted_pages, table_side) -> int:
        with mock.patch.object(journal_automation, "get_adjusted_date", return_value=datetime(2020, 1, 13)), \
                mock.patch.object(journal_automation.notion_utils, "require_notion_api_token", return_value="t"), \
                mock.patch.object(journal_automation, "query_notion_database", return_value=hosted_pages), \
                mock.patch.object(journal_table, "query_journal_table", **table_side):
            return journal_automation.check_stores(CONFIG)

    def test_equal(self) -> None:
        self.assertEqual(self.check(HOSTED, {"return_value": table_pages(FakeTable())}), 0)

    def test_a_different_section_is_named_without_its_text(self) -> None:
        with self.assertLogs("journal_automation", "WARNING") as logs:
            self.assertEqual(self.check(HOSTED, {"return_value": table_pages(FakeTable("private words"))}), 1)
        self.assertIn("['WIN']", logs.output[-1])
        self.assertNotIn("private words", "".join(logs.output))

    def test_silence_and_an_empty_week_are_not_confirmed(self) -> None:
        silent = {"side_effect": local_tables.TableNotAvailable("no answer")}
        self.assertEqual(self.check(HOSTED, silent), 2)
        self.assertEqual(self.check([], {"return_value": []}), 2)


class CommandLineTests(unittest.TestCase):
    def test_a_negative_offset_and_a_store_go_together(self) -> None:
        args = journal_automation.parse_args(["-7", "--store", "table"])
        self.assertEqual((args.offset, args.store, args.check), (-7, "table", False))

    def test_no_argument_leaves_the_offset_to_be_asked(self) -> None:
        self.assertIsNone(journal_automation.parse_args([]).offset)


if __name__ == "__main__":
    unittest.main()
