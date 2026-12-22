import tempfile
import unittest
from pathlib import Path
from unittest import mock

import requests

from src import safe_outbound
from tools.linkedin.genially_profiles_extractor import (
    genially_profiles_extractor as gpe,
)

PUBLIC_ADDRESS = "93.184.216.34"


def _profile(name: str, photo: str) -> gpe.Profile:
    return gpe.Profile(
        name=name, role="", company="", email=None, linkedin=None,
        photo=photo, photo_local=None, slide=1, slide_name="",
    )


def _served(status: int, body: bytes = b"") -> safe_outbound.Response:
    return safe_outbound.Response(status=status, headers={}, body=body, url="https://cdn.example.invalid/x")


class _Reply:
    def __init__(self, status: int, headers: dict[str, str]) -> None:
        self.status = status
        self._headers = headers

    def getheader(self, name: str) -> str | None:
        return self._headers.get(name)

    def getheaders(self) -> list[tuple[str, str]]:
        return list(self._headers.items())

    def read(self, _amount: int | None = None) -> bytes:
        return b""


class _ScriptedConnection:
    """Stands in for safe_outbound's pinned connections: no socket, answers from `replies` in order."""

    replies: list[_Reply] = []
    hosts: list[str] = []

    def __init__(self, target, _timeout, _context=None) -> None:
        self._target = target

    def request(self, method, path, body=None, headers=None) -> None:
        type(self).hosts.append(self._target.host)

    def getresponse(self) -> _Reply:
        return type(self).replies.pop(0)

    def close(self) -> None:
        pass


class DownloadPhotosTests(unittest.TestCase):
    def test_each_photo_goes_through_the_safe_outbound_door(self):
        profile = _profile("Ada", "https://cdn.example.invalid/ada.png")
        with tempfile.TemporaryDirectory() as tmp, \
                mock.patch.object(gpe, "safe_fetch", return_value=_served(200, b"png-bytes")) as fetched, \
                mock.patch.object(gpe, "pooled_request", side_effect=AssertionError("unchecked fetch")), \
                mock.patch.object(requests, "Session", side_effect=AssertionError("raw session")):
            photos = Path(tmp) / "photos"
            gpe.download_photos([profile], photos)

            self.assertEqual((photos / "ada.png").read_bytes(), b"png-bytes")
        fetched.assert_called_once_with(
            "https://cdn.example.invalid/ada.png",
            headers={"User-Agent": gpe.USER_AGENT}, timeout=30, max_body=gpe.PHOTO_MAX_BYTES,
        )
        self.assertEqual(profile.photo_local, "photos/ada.png")

    def test_a_failed_download_is_logged_and_skipped(self):
        profile = _profile("Bob", "https://cdn.example.invalid/bob.jpg")
        with tempfile.TemporaryDirectory() as tmp, \
                mock.patch.object(gpe, "safe_fetch", side_effect=ConnectionResetError("down")):
            gpe.download_photos([profile], Path(tmp) / "photos")

        self.assertIsNone(profile.photo_local)

    def test_an_error_status_is_skipped_and_writes_nothing(self):
        profile = _profile("Cy", "https://cdn.example.invalid/cy.jpg")
        with tempfile.TemporaryDirectory() as tmp, \
                mock.patch.object(gpe, "safe_fetch", return_value=_served(404, b"<html>not found</html>")):
            photos = Path(tmp) / "photos"
            gpe.download_photos([profile], photos)

            self.assertFalse((photos / "cy.jpg").exists())
        self.assertIsNone(profile.photo_local)


class DownloadPhotosRefuseInternalTargets(unittest.TestCase):
    def setUp(self) -> None:
        _ScriptedConnection.replies = []
        _ScriptedConnection.hosts = []
        for patch in (
            mock.patch.object(safe_outbound, "_PinnedHTTPConnection", _ScriptedConnection),
            mock.patch.object(safe_outbound, "_PinnedHTTPSConnection", _ScriptedConnection),
            mock.patch.object(safe_outbound, "_system_resolver", lambda _host, _port: [PUBLIC_ADDRESS]),
        ):
            patch.start()
            self.addCleanup(patch.stop)

    def _download(self, photo: str) -> tuple[gpe.Profile, list[Path]]:
        profile = _profile("Dee", photo)
        with tempfile.TemporaryDirectory() as tmp:
            photos = Path(tmp) / "photos"
            gpe.download_photos([profile], photos)
            return profile, list(photos.glob("*"))

    def test_a_photo_url_naming_a_private_or_loopback_address_is_never_requested(self):
        for url in ("http://192.168.1.1/a.png", "http://127.0.0.1:8446/a.png", "http://169.254.169.254/a.png"):
            with self.subTest(url=url):
                profile, written = self._download(url)

                self.assertIsNone(profile.photo_local)
                self.assertEqual(written, [])
        self.assertEqual(_ScriptedConnection.hosts, [])

    def test_a_redirect_to_loopback_is_refused_and_nothing_is_saved(self):
        _ScriptedConnection.replies = [_Reply(302, {"Location": "http://127.0.0.1:8446/admin.png"})]

        profile, written = self._download("https://cdn.example.invalid/a.png")

        self.assertIsNone(profile.photo_local)
        self.assertEqual(written, [])
        self.assertEqual(_ScriptedConnection.hosts, ["cdn.example.invalid"])


if __name__ == "__main__":
    unittest.main()
