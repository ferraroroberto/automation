"""One week of the journal from its local table, in the form the hosted database's API gives its pages."""

from datetime import datetime
from typing import Any

from local_tables import ask, read_pages


def read_week(table: Any, start_date: datetime, end_date: datetime, date_property: str) -> list[dict[str, Any]]:
    """The rows dated from the first day to the last, both included, the oldest first."""
    return read_pages(
        table,
        filter={"and": [
            {"property": date_property, "date": {"on_or_after": start_date.date().isoformat()}},
            {"property": date_property, "date": {"on_or_before": end_date.date().isoformat()}},
        ]},
        sorts=[{"property": date_property, "direction": "ascending"}],
    )


def query_journal_table(
    database_id: str, start_date: datetime, end_date: datetime, date_property: str
) -> list[dict[str, Any]]:
    """Open the table and read the week, or raise `local_tables.TableNotAvailable` with the reason."""
    return ask(lambda database: read_week(database.table(database_id), start_date, end_date, date_property))
