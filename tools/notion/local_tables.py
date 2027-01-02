"""Rows of the local data service, in the form the hosted database's API gives its pages.

The service is reached only through `fleet_database_client`, the client module its own project ships and
which is installed into this repo's `.venv` from a checkout of that project. It reads the address and
the token from FLEET_DATABASE_URL and FLEET_DATABASE_TOKEN. A table answers to the id of the hosted
database and has the same property names.
"""

import uuid
from collections.abc import Callable
from typing import Any, Optional

from dotenv import load_dotenv


class TableNotAvailable(RuntimeError):
    """The service gave no answer, or this computer is not set up to ask it."""


def as_property(kind: str, value: Any) -> dict[str, Any]:
    """One value of a row as the typed property the extractors in `utils` read."""
    if kind in ("title", "rich_text"):
        value = [{"plain_text": value}] if value else []
    elif kind == "multi_select":
        value = [{"name": name} for name in value or []]
    elif kind == "select":
        value = {"name": value} if value else None
    elif kind == "date":
        value = {"start": value.split("/")[0]} if value else None
    elif kind == "relation":
        value = [{"id": str(uuid.UUID(link))} for link in value or []]
    return {"type": kind, kind: value}


def read_pages(
    table: Any, filter: Optional[dict[str, Any]] = None, sorts: Optional[list[dict[str, Any]]] = None
) -> list[dict[str, Any]]:
    """Every row that passes, each with its id, its two times and its typed properties."""
    kinds = {prop["name"]: prop["type"] for prop in table.describe()["properties"]}
    return [
        {
            "id": str(uuid.UUID(row["id"])),
            "created_time": row["created_at"],
            "last_edited_time": row["edited_at"],
            "properties": {name: as_property(kinds[name], value) for name, value in row["values"].items()},
        }
        for row in table.rows(filter=filter, sorts=sorts)
    ]


def ask(read: Callable[[Any], Any]) -> Any:
    """What `read` gets from an open connection, or `TableNotAvailable` with the reason."""
    load_dotenv()
    try:
        from fleet_database_client import (
            FleetDatabase,
            FleetDatabaseError,
            FleetDatabaseUnreachable,
        )
    except ImportError as exc:
        raise TableNotAvailable("fleet_database_client is not installed in this .venv") from exc
    try:
        with FleetDatabase() as database:
            return read(database)
    except (FleetDatabaseError, FleetDatabaseUnreachable, ValueError) as exc:
        raise TableNotAvailable(str(exc)) from exc
