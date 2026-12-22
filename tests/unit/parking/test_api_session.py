import requests
from requests.adapters import HTTPAdapter

from tools.parking.api import ParkingApi


def test_default_session_is_the_pooled_keep_alive_one():
    api = ParkingApi("https://example.invalid/graphql", "token")

    adapter = api._session.get_adapter("https://example.invalid/graphql")
    assert isinstance(adapter, HTTPAdapter)
    assert adapter._pool_maxsize == 20


def test_injected_session_is_kept_for_tests():
    injected = requests.Session()

    api = ParkingApi("https://example.invalid/graphql", "token", session=injected)

    assert api._session is injected
    assert injected.headers["authorization"] == "Bearer token"
