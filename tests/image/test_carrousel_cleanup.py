"""Cleanup removes only the images the same PDF produced."""

import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools" / "image"))

# Cleanup never converts, so the optional PDF renderer is stubbed for the import.
with mock.patch.dict(sys.modules, {"pdf2image": mock.Mock()}):
    import carrousel_pdf_to_jpg  # noqa: E402


class CleanupTests(unittest.TestCase):
    def test_images_of_a_pdf_sharing_the_prefix_survive(self):
        with tempfile.TemporaryDirectory() as tmp:
            kept = ["deck-v2_P01.jpg", "deck_P1_P01.jpg", "deck_Poster.jpg", "deck.jpg"]
            for name in ["deck_P01.jpg", "deck_P100.jpg", *kept]:
                (Path(tmp) / name).write_bytes(b"x")
            deleted, failed = carrousel_pdf_to_jpg.clean_up_existing_images(tmp, "deck")
            self.assertEqual(sorted(p.name for p in Path(tmp).iterdir()), sorted(kept))
        self.assertEqual(sorted(deleted), ["deck_P01.jpg", "deck_P100.jpg"])
        self.assertEqual(failed, [])


if __name__ == "__main__":
    unittest.main()
