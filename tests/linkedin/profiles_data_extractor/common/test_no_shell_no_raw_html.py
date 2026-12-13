"""Values read from the spreadsheet or its config never reach a shell or raw HTML."""

import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

os.environ.setdefault("LINKEDIN_EXTRACTOR_LOG_FILE", os.path.join(tempfile.gettempdir(), "linkedin_extractor_tests.log"))
sys.path.insert(0, str(Path(__file__).resolve().parents[4] / "tools/linkedin/profiles_data_extractor/common"))

import extract_data  # noqa: E402
import reachout  # noqa: E402


class OpenExcelFileTests(unittest.TestCase):
    def test_the_file_opens_without_a_shell(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            workbook = Path(tmp) / "R&D.xlsx"
            workbook.write_bytes(b"")
            config = Path(tmp) / "linkedin_profiles_data.json"
            config.write_text(json.dumps({"destination_file": str(workbook)}), encoding="utf-8")
            with (
                mock.patch.object(extract_data, "__file__", str(Path(tmp) / "extract_data.py")),
                mock.patch.object(extract_data, "st"),
                mock.patch.object(extract_data.os, "startfile", create=True) as startfile,
                mock.patch.object(extract_data.subprocess, "run") as run,
            ):
                extract_data._open_excel_file()

        startfile.assert_called_once_with(str(workbook))
        run.assert_not_called()


class ProfileLinkTests(unittest.TestCase):
    def render(self, url):
        with mock.patch.object(reachout, "st") as st, \
                mock.patch.object(reachout, "_render_reachout_form", return_value=False):
            st.columns.return_value = [mock.MagicMock() for _ in range(3)]
            st.button.return_value = False
            st.session_state.reachout_editing = True
            st.session_state.reachout_selected_record = {"url_profile": url}
            reachout._render_edit_panel(None, None)
        return st

    def test_the_url_is_passed_as_data_never_as_html(self) -> None:
        url = 'https://example.test/a"><img src=x onerror=alert(1)>'
        st = self.render(url)
        st.link_button.assert_called_once_with("🔗 Open Profile", url, type="primary")
        st.markdown.assert_not_called()

    def test_a_blank_cell_draws_no_link(self) -> None:
        for blank in ("", None, float("nan")):
            with self.subTest(blank=blank):
                self.render(blank).link_button.assert_not_called()


if __name__ == "__main__":
    unittest.main()
