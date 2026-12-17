"""Offline tests for treesize's folder walkers: both sizes share one walker and cache."""

import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools" / "system" / "treesize"))

import treesize  # noqa: E402 -- needs the tool folder on sys.path first


class FolderWalkerTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.root = Path(self._tmp.name)
        (self.root / "sub").mkdir()
        (self.root / "a.bin").write_bytes(b"x" * 10)
        (self.root / "sub" / "b.bin").write_bytes(b"y" * 5)
        self.analyzer = treesize.TreeSizeAnalyzer()

    def test_deep_size_sums_files_in_nested_folders(self):
        self.assertEqual(self.analyzer.get_folder_size_deep(str(self.root)), 15)

    def test_disk_size_uses_the_disk_size_function_per_file(self):
        with mock.patch.object(self.analyzer, "get_space_on_disk", return_value=4096):
            self.assertEqual(self.analyzer.get_folder_disk_size_deep(str(self.root)), 8192)

    def test_each_size_has_its_own_cache(self):
        self.analyzer.get_folder_size_deep(str(self.root))
        (self.root / "c.bin").write_bytes(b"z" * 100)
        self.assertEqual(self.analyzer.get_folder_size_deep(str(self.root)), 15)
        with mock.patch.object(self.analyzer, "get_space_on_disk", return_value=1):
            self.assertEqual(self.analyzer.get_folder_disk_size_deep(str(self.root)), 3)

    def test_a_file_that_fails_to_size_is_skipped(self):
        with mock.patch.object(self.analyzer, "get_space_on_disk", side_effect=OSError):
            self.assertEqual(self.analyzer.get_folder_disk_size_deep(str(self.root)), 0)


if __name__ == "__main__":
    unittest.main()
