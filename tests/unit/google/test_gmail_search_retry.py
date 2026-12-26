"""A Gmail search that renders late gets a longer wait and one reload before the run fails."""

import re
import tempfile
import unittest
from pathlib import Path
from typing import Optional

from tools.google.gmail_web import GmailError, GmailWeb


class _FakeSearchPage:
    """A search page on a simulated clock: it shows nothing until ``renders_after_ms`` past a load.

    ``renders_on_load`` is the first load (1 = the navigation, 2 = the reload) that ever renders.
    """

    def __init__(self, renders_after_ms: Optional[int], subjects=(), renders_on_load: int = 1,
                 notice: str = "No messages matched your search"):
        self.notice, self.shots = notice, []
        self.renders_after_ms, self.found = renders_after_ms, list(subjects)
        self.renders_on_load = renders_on_load
        self.loads = self.reloads = self.since_load_ms = 0

    def goto(self, url, wait_until=None):
        self.loads, self.since_load_ms = self.loads + 1, 0

    def reload(self, wait_until=None):
        self.reloads += 1
        self.goto("")

    def bring_to_front(self):
        pass

    def wait_for_timeout(self, ms):
        self.since_load_ms += ms

    def rendered(self) -> bool:
        return (self.renders_after_ms is not None and self.loads >= self.renders_on_load
                and self.since_load_ms >= self.renders_after_ms)

    def screenshot(self, path):
        self.shots.append(Path(path))

    def locator(self, selector, has_text=None):
        if has_text is not None and not re.search(has_text, self.notice):
            return _FakeSearchResult(_FakeSearchPage(None), True, False)
        return _FakeSearchResult(self, has_text is not None, selector.endswith("span.bog"))


class _FakeSearchResult:
    def __init__(self, page, is_notice, is_subject):
        self.page, self.is_notice, self.is_subject = page, is_notice, is_subject

    def count(self):
        if not self.page.rendered():
            return 0
        return int(not self.page.found) if self.is_notice else len(self.page.found)

    def all_inner_texts(self):
        return list(self.page.found) if self.page.rendered() else []


class SearchRetryTests(unittest.TestCase):
    def test_a_late_result_row_is_read(self):
        page = _FakeSearchPage(15_000, subjects=["S"])
        self.assertEqual(GmailWeb(page).subjects("sent", "S"), ["S"])
        self.assertEqual(page.reloads, 0)

    def test_a_page_that_only_renders_after_a_reload_is_read(self):
        page = _FakeSearchPage(5_000, renders_on_load=2)
        with self.assertLogs("gmail_web", level="INFO") as logs:
            self.assertEqual(GmailWeb(page).subjects("sent", "S"), [])
        self.assertEqual(page.reloads, 1)
        self.assertIn("attempt 1/2: neither", logs.output[0])
        self.assertIn("attempt 2/2: no-match notice", logs.output[1])

    def test_a_page_that_never_renders_still_fails_after_one_reload(self):
        page = _FakeSearchPage(None)
        with tempfile.TemporaryDirectory() as shots, self.assertLogs("gmail_web", level="ERROR") as logs:
            with self.assertRaisesRegex(GmailError, "neither listed messages nor said none matched"):
                GmailWeb(page, shot_dir=Path(shots)).subjects("sent", "S")
        self.assertEqual(page.reloads, 1)
        self.assertEqual(len(page.shots), 1)
        self.assertIn(str(page.shots[0]), logs.output[-1])

    def test_a_failed_screenshot_still_reports_the_search_failure(self):
        page = _FakeSearchPage(None)
        page.screenshot = None
        with tempfile.TemporaryDirectory() as shots, self.assertLogs("gmail_web", level="WARNING"):
            with self.assertRaisesRegex(GmailError, "neither listed messages"):
                GmailWeb(page, shot_dir=Path(shots)).subjects("sent", "S")

    def test_the_most_recent_view_empty_notice_reads_as_no_match(self):
        page = _FakeSearchPage(1_000, notice="No exact matches")
        self.assertEqual(GmailWeb(page).subjects("draft", "S"), [])
        self.assertEqual(page.reloads, 0)


if __name__ == "__main__":
    unittest.main()
