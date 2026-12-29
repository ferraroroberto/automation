"""The cleaner redacts URLs and emails whole before the path pass can split them."""

import sys
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools" / "text"))

import clean_sensitive_data  # noqa: E402


class CleanSensitiveDataTests(unittest.TestCase):
    def setUp(self):
        self.cleaner = clean_sensitive_data.DataCleanerBase()

    def test_url_with_query_string_is_redacted_whole(self):
        cleaned = self.cleaner.clean_sensitive_data("see https://host/report?customer=alice now")
        self.assertEqual(cleaned, "see [REDACTED_URL] now")

    def test_windows_path_is_still_redacted(self):
        cleaned = self.cleaner.clean_sensitive_data(r"opened C:\Users\sample\notes.txt today")
        self.assertEqual(cleaned, "opened [REDACTED_PATH] today")

    def test_email_is_redacted(self):
        cleaned = self.cleaner.clean_sensitive_data("mail alice@example.com please")
        self.assertEqual(cleaned, "mail [REDACTED_EMAIL] please")

    def test_secret_with_base64_characters_is_redacted_whole(self):
        cleaned = self.cleaner.clean_sensitive_data("password: hunter2+xyz= done")
        self.assertEqual(cleaned, "password=[REDACTED_SECRET] done")

    def test_built_in_defaults_match_the_patterns_file_on_secrets(self):
        with mock.patch.object(clean_sensitive_data.os.path, "exists", side_effect=OSError("unreadable")):
            defaults = clean_sensitive_data.DataCleanerBase().patterns
        self.assertEqual(defaults["secrets"], self.cleaner.patterns["secrets"])
        self.cleaner.patterns = defaults
        self.assertEqual(self.cleaner.clean_sensitive_data("token: ab+cd/ef=="), "token=[REDACTED_SECRET]")


if __name__ == "__main__":
    unittest.main()
