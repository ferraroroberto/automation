"""Offline tests for tools/system/word_to_markdown.py (temp dirs, generated .docx only)."""

import tempfile
import unittest
from pathlib import Path
from unittest import mock

from docx import Document

from tools.system import word_to_markdown as w2m


class ConversionFailureTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.folder = Path(self._tmp.name)

    def _corrupt_docx(self) -> Path:
        path = self.folder / "broken.docx"
        path.write_bytes(b"this is not a zip archive")
        return path

    def _valid_docx(self) -> Path:
        path = self.folder / "fine.docx"
        document = Document()
        document.add_paragraph("Hello from a synthetic document")
        document.save(path)
        return path

    def test_corrupt_document_is_reported_as_a_failure(self):
        # convert_document used to turn the exception into an error-markdown
        # string, which was written to the .md and reported as success.
        source = self._corrupt_docx()
        converter = w2m.WordToMarkdownConverter()

        self.assertFalse(converter.convert_single_document(str(source)))
        self.assertFalse(source.with_suffix(".md").exists())

    def test_command_line_exits_non_zero_for_a_corrupt_document(self):
        source = self._corrupt_docx()
        with mock.patch("sys.argv", ["word_to_markdown.py", str(source)]):
            with self.assertRaises(SystemExit) as raised:
                w2m.main()
        self.assertEqual(raised.exception.code, 1)

    def test_valid_document_still_converts(self):
        source = self._valid_docx()
        converter = w2m.WordToMarkdownConverter()

        self.assertTrue(converter.convert_single_document(str(source)))
        self.assertIn("Hello from a synthetic document", source.with_suffix(".md").read_text(encoding="utf-8"))


class HeadingStyleTests(unittest.TestCase):
    def _markdown(self, style: str) -> str:
        paragraph = Document().add_paragraph("Synthetic line", style=style)
        return w2m.WordToMarkdownConverter()._paragraph_to_markdown(paragraph)

    def test_title_style_is_a_level_one_heading(self):
        self.assertEqual(self._markdown("Title"), "# Synthetic line\n\n")

    def test_subtitle_style_stays_a_paragraph(self):
        self.assertEqual(self._markdown("Subtitle"), "Synthetic line\n\n")


if __name__ == "__main__":
    unittest.main()
