"""Cleaning a subscriber's folder never reaches the archive above it."""

import logging
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[3] / "tools" / "image"))

import illustrations_subscribers  # noqa: E402


class SubscriberFolderTests(unittest.TestCase):
    def _clean(self, archive, name):
        with mock.patch("builtins.input", return_value="y"):
            illustrations_subscribers._prepare_subscriber_folders(
                [name], {"metadata_archive_folder": str(archive)}, logging.getLogger("t"))

    def test_a_confirmed_clean_empties_only_the_subscribers_folder(self):
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / "one" / "old").mkdir(parents=True)
            (Path(tmp) / "two" / "kept").mkdir(parents=True)
            self._clean(tmp, "one")
            self.assertEqual(list((Path(tmp) / "one").iterdir()), [])
            self.assertTrue((Path(tmp) / "two" / "kept").is_dir())

    def test_an_empty_name_does_not_delete_the_archive(self):
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / "two" / "kept").mkdir(parents=True)
            with self.assertRaises(ValueError):
                self._clean(tmp, "")
            self.assertTrue((Path(tmp) / "two" / "kept").is_dir())


if __name__ == "__main__":
    unittest.main()
