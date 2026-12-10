"""Single-image GUI output is PNG data, so it is named .png and never overwrites a source."""

import queue
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools" / "image"))

import illustrations_formatter  # noqa: E402
import illustrations_formatter_gui  # noqa: E402


class _Var:
    """Stands in for a tkinter variable, so the worker runs without a window."""

    def __init__(self, value):
        self.value = value

    def get(self):
        return self.value


class SingleOutputNameTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.source = Path(self._tmp.name) / "in"
        self.dest = Path(self._tmp.name) / "out"
        self.source.mkdir()

    def _add(self, name):
        path = self.source / name
        Image.new("RGB", (40, 40), (10, 20, 30)).save(path)
        return path

    def _convert(self, input_path, out_dir):
        gui = SimpleNamespace(
            single_input=_Var(str(input_path)),
            single_out_dir=_Var(str(out_dir)),
            single_bg=_Var(""),
            single_extend=_Var(False),
            formatter=illustrations_formatter.IllustrationsFormatter(),
            queue=queue.Queue(),
        )
        illustrations_formatter_gui.IllustrationsFormatterGUI._run_single(gui)
        kind, data = gui.queue.get_nowait()
        self.assertEqual(kind, "complete_single", data)
        written = Path(data[0])
        with Image.open(written) as out:
            self.assertEqual((out.format, out.size), ("PNG", (1920, 1080)))
        return written

    def test_jpg_source_is_written_as_png(self):
        written = self._convert(self._add("art.jpg"), self.dest)
        self.assertEqual(written, self.dest / "art.png")

    def test_jpg_source_survives_output_to_its_own_folder(self):
        source = self._add("art.jpg")
        before = source.read_bytes()
        self.assertEqual(self._convert(source, self.source), self.source / "art.png")
        self.assertEqual(source.read_bytes(), before)

    def test_png_source_survives_output_to_its_own_folder(self):
        source = self._add("art.png")
        before = source.read_bytes()
        self.assertEqual(self._convert(source, self.source), self.source / "art_1920x1080.png")
        self.assertEqual(source.read_bytes(), before)

    def test_png_sibling_in_the_source_folder_is_not_overwritten(self):
        sibling = self._add("art.png")
        before = sibling.read_bytes()
        written = self._convert(self._add("art.jpg"), self.source)
        self.assertEqual(written, self.source / "art_1920x1080.png")
        self.assertEqual(sibling.read_bytes(), before)


if __name__ == "__main__":
    unittest.main()
