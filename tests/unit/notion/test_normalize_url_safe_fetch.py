"""The link check fetches a URL saved in Notion, so it must refuse internal targets, redirects included."""

import sys
import unittest
from pathlib import Path
from unittest import mock

REPO_ROOT = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(REPO_ROOT))
sys.path.insert(0, str(REPO_ROOT / "tools" / "notion"))

import normalize_url  # noqa: E402

from src import safe_outbound  # noqa: E402

PUBLIC_ADDRESS = "93.184.216.34"


class _Reply:
    def __init__(self, status: int, headers: dict[str, str] | None = None) -> None:
        self.status = status
        self._headers = headers or {}

    def getheader(self, name: str) -> str | None:
        return self._headers.get(name)

    def getheaders(self) -> list[tuple[str, str]]:
        return list(self._headers.items())

    def read(self, _amount: int | None = None) -> bytes:
        return b""


class _ScriptedConnection:
    """Stands in for safe_outbound's pinned connections: no socket, answers from `replies` in order."""

    replies: list[_Reply] = []
    requests: list[tuple[str, str, str]] = []

    def __init__(self, target, _timeout, _context=None) -> None:
        self._target = target

    def request(self, method, path, body=None, headers=None) -> None:
        type(self).requests.append((method, self._target.host, (headers or {}).get("Range", "")))

    def getresponse(self) -> _Reply:
        return type(self).replies.pop(0)

    def close(self) -> None:
        pass


class LinkCheckRefusesInternalTargets(unittest.TestCase):
    def setUp(self) -> None:
        _ScriptedConnection.replies = []
        _ScriptedConnection.requests = []
        patches = [
            mock.patch.object(safe_outbound, "_PinnedHTTPConnection", _ScriptedConnection),
            mock.patch.object(safe_outbound, "_PinnedHTTPSConnection", _ScriptedConnection),
            mock.patch.object(safe_outbound, "_system_resolver", lambda _host, _port: [PUBLIC_ADDRESS]),
        ]
        for patch in patches:
            patch.start()
            self.addCleanup(patch.stop)
        self.normalizer = normalize_url.NotionURLNormalizer.__new__(normalize_url.NotionURLNormalizer)

    def test_a_link_to_a_private_address_is_refused_without_a_request(self):
        expected = {
            "http://192.168.1.1/admin": "Refused: private_address",
            "http://169.254.169.254/latest/meta-data/": "Refused: metadata_address",
        }
        for url, message in expected.items():
            with self.subTest(url=url):
                self.assertEqual(self.normalizer._check_url_validity(url), (False, message))
        self.assertEqual(_ScriptedConnection.requests, [])

    def test_a_link_to_loopback_is_refused_without_a_request(self):
        self.assertEqual(self.normalizer._check_url_validity("http://127.0.0.1:8446/"), (False, "Refused: loopback_address"))
        self.assertEqual(_ScriptedConnection.requests, [])

    def test_a_redirect_to_loopback_is_refused_after_the_first_hop_only(self):
        _ScriptedConnection.replies = [_Reply(302, {"Location": "http://127.0.0.1:8446/admin"})]

        result = self.normalizer._check_url_validity("https://links.test/short")

        self.assertEqual(result, (False, "Refused: loopback_address"))
        self.assertEqual([host for _method, host, _range in _ScriptedConnection.requests], ["links.test"])

    def test_a_redirect_to_a_private_address_is_refused(self):
        _ScriptedConnection.replies = [_Reply(301, {"Location": "http://10.0.0.5/"})]

        self.assertEqual(self.normalizer._check_url_validity("https://links.test/a"), (False, "Refused: private_address"))

    def test_a_public_link_is_reported_ok(self):
        _ScriptedConnection.replies = [_Reply(200)]

        self.assertEqual(self.normalizer._check_url_validity("https://links.test/a"), (True, "OK (200)"))

    def test_a_server_that_rejects_head_is_retried_with_a_one_byte_get(self):
        _ScriptedConnection.replies = [_Reply(405), _Reply(206)]

        self.assertEqual(self.normalizer._check_url_validity("https://links.test/a"), (True, "OK (206)"))
        self.assertEqual(
            _ScriptedConnection.requests,
            [("HEAD", "links.test", ""), ("GET", "links.test", "bytes=0-0")],
        )


if __name__ == "__main__":
    unittest.main()
