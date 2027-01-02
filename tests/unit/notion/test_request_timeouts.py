"""Notion helpers bound every request, let a timeout propagate and log an error body."""

import sys
import unittest
from pathlib import Path
from unittest import mock

import requests

sys.path.insert(0, str(Path(__file__).resolve().parents[3] / "tools" / "notion"))

import utils as notion_utils  # noqa: E402

TIMEOUT = requests.exceptions.Timeout("stalled")


def _timeout_of(call) -> float:
    return call.kwargs.get("timeout") or 0


class PaginatedQueryTimeout(unittest.TestCase):
    def test_post_passes_a_timeout_and_the_error_propagates(self):
        with mock.patch.object(notion_utils, "pooled_request", side_effect=TIMEOUT) as post:
            with self.assertRaises(requests.exceptions.Timeout):
                notion_utils.paginated_database_query({}, "db")
        self.assertGreater(_timeout_of(post.call_args), 0)


class PaginatedQueryErrorLoggingTests(unittest.TestCase):
    def test_error_body_is_logged_for_a_4xx_response(self):
        # requests.Response.__bool__ is .ok, so a 4xx response is falsy.
        response = requests.Response()
        response.status_code = 400
        response._content = b'{"message": "bad filter"}'
        error = requests.exceptions.HTTPError("400", response=response)
        with mock.patch.object(notion_utils, "pooled_request", side_effect=error):
            with self.assertLogs(notion_utils.log, level="ERROR") as logs:
                with self.assertRaises(requests.exceptions.HTTPError):
                    notion_utils.paginated_database_query({}, "db")
        self.assertTrue(any("bad filter" in line for line in logs.output))


if __name__ == "__main__":
    unittest.main()
