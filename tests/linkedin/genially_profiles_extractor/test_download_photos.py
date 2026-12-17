import tempfile
import unittest
from pathlib import Path
from unittest import mock

import requests

from tools.linkedin.genially_profiles_extractor import (
    genially_profiles_extractor as gpe,
)


def _profile(name: str, photo: str) -> gpe.Profile:
    return gpe.Profile(
        name=name, role="", company="", email=None, linkedin=None,
        photo=photo, photo_local=None, slide=1, slide_name="",
    )


class DownloadPhotosTests(unittest.TestCase):
    def test_each_photo_goes_through_the_pooled_helper(self):
        profile = _profile("Ada", "https://cdn.example.invalid/ada.png")
        response = mock.Mock(content=b"png-bytes")
        with tempfile.TemporaryDirectory() as tmp, \
                mock.patch.object(gpe, "pooled_request", return_value=response) as pooled, \
                mock.patch.object(requests, "Session", side_effect=AssertionError("raw session")):
            photos = Path(tmp) / "photos"
            gpe.download_photos([profile], photos)

            self.assertEqual((photos / "ada.png").read_bytes(), b"png-bytes")
        pooled.assert_called_once_with(
            "GET", "https://cdn.example.invalid/ada.png",
            headers={"User-Agent": gpe.USER_AGENT}, timeout=30,
        )
        self.assertEqual(profile.photo_local, "photos/ada.png")

    def test_a_failed_download_is_logged_and_skipped(self):
        profile = _profile("Bob", "https://cdn.example.invalid/bob.jpg")
        with tempfile.TemporaryDirectory() as tmp, \
                mock.patch.object(gpe, "pooled_request", side_effect=requests.ConnectionError("down")):
            gpe.download_photos([profile], Path(tmp) / "photos")

        self.assertIsNone(profile.photo_local)


if __name__ == "__main__":
    unittest.main()
