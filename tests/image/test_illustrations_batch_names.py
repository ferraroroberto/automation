"""Batch output is PNG data, so it is named .png without one source hiding another."""

import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools" / "image"))

import illustrations_formatter  # noqa: E402


class BatchNameTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.source = Path(self._tmp.name) / "in"
        self.dest = Path(self._tmp.name) / "out"
        self.source.mkdir()
        self.formatter = illustrations_formatter.IllustrationsFormatter()

    def _add(self, name):
        Image.new("RGB", (40, 40), (10, 20, 30)).save(self.source / name)

    def _run(self):
        return self.formatter.process_folder_fixed_size(str(self.source), str(self.dest), 64, 36)

    def _outputs(self):
        return sorted(p.name for p in self.dest.iterdir())

    def test_jpg_source_is_written_as_png_and_skipped_next_run(self):
        self._add("photo.v2.jpg")
        self.assertEqual(self._run().successful, 1)
        self.assertEqual(self._outputs(), ["photo.v2.png"])
        with Image.open(self.dest / "photo.v2.png") as out:
            self.assertEqual(out.format, "PNG")
        self.assertEqual(self._run().skipped, 1)

    def test_sources_sharing_a_stem_each_keep_an_output(self):
        self._add("art.png")
        self._add("art.jpg")
        self.assertEqual(self._run().successful, 2)
        self.assertEqual(self._outputs(), ["art.png", "art_jpg.png"])


if __name__ == "__main__":
    unittest.main()
