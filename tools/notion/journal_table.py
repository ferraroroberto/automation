"""The journal's rows from its local table, in the form the hosted database's API gives its pages.

The table is reached only through `fleet_database_client`, the client module its own project ships and
which is installed into this repo's `.venv` from a checkout of that project. It reads the address and
the token from FLEET_DATABASE_URL and FLEET_DATABASE_TOKEN. The table answers to the id of the hosted
database and has the same property names.
"""

from datetime import datetime
from typing import Any

from dotenv import load_dotenv


class TableNotAvailable(RuntimeError):
    """The table gave no answer, or this computer is not set up to ask it."""


def _as_property(kind: str, value: Any) -> dict[str, Any]:
    """One value of a row as the typed property `utils.extract_property` reads."""
    if kind in ("title", "rich_text"):
        value = [{"plain_text": value}] if value else []
    elif kind == "multi_select":
        value = [{"name": name} for name in value or []]
    elif kind == "select":
        value = {"name": value} if value else None
    elif kind == "date":
        value = {"start": value.split("/")[0]} if value else None
    return {"type": kind, kind: value}


def read_pages(table: Any, start_date: datetime, end_date: datetime, date_property: str) -> list[dict[str, Any]]:
    """The rows dated from the first day to the last, both included, the oldest first."""
    kinds = {prop["name"]: prop["type"] for prop in table.describe()["properties"]}
    rows = table.rows(
        filter={"and": [
            {"property": date_property, "date": {"on_or_after": start_date.date().isoformat()}},
            {"property": date_property, "date": {"on_or_before": end_date.date().isoformat()}},
        ]},
        sorts=[{"property": date_property, "direction": "ascending"}],
    )
    return [
        {"properties": {name: _as_property(kinds[name], value) for name, value in row["values"].items()}}
        for row in rows
    ]


def query_journal_table(
    database_id: str, start_date: datetime, end_date: datetime, date_property: str
) -> list[dict[str, Any]]:
    """Open the table and read the week, or raise `TableNotAvailable` with the reason."""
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
            return read_pages(database.table(database_id), start_date, end_date, date_property)
    except (FleetDatabaseError, FleetDatabaseUnreachable, ValueError) as exc:
        raise TableNotAvailable(str(exc)) from exc
