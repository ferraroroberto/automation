"""Pure counting helpers of the weekly Photos album: tile labels, per-day count checks, settling.

Split from ``photos_weekly_album`` so the browser flow stays small; nothing here touches a page.
"""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import Callable, Optional

# A burst stack's label starts "Burst photo" and ends " - N photos in sequence" after its date.
LABEL_RE = re.compile(r"^(Photo|Video|Burst photo)\b.* - ([A-Z][a-z]{2} \d{1,2}, \d{4}, \d{1,2}:\d{2}:\d{2} [AP]M)"
                      r"(?: - \d+ photos in sequence)?$")


def label_datetime(label: str) -> Optional[datetime]:
    """Date taken from a tile label like ``Photo - Landscape - Oct 3, 2026, 8:23:55 AM`` (or a burst stack's)."""
    match = LABEL_RE.match(" ".join(label.split()))  # also folds the narrow no-break space before AM/PM
    return datetime.strptime(match.group(2), "%b %d, %Y, %I:%M:%S %p") if match else None


def label_date(label: str) -> Optional[date]:
    taken = label_datetime(label)
    return taken.date() if taken else None


def label_kind(label: str) -> str:
    """``Photo``, ``Video``, ``Burst photo``, or ``other`` for a label the sweep cannot date: a kind, never the item."""
    match = LABEL_RE.match(" ".join(label.split()))
    return match.group(1) if match else "other"


def label_shape(label: str) -> str:
    """A label with its digits blanked (``Photo - Landscape - Nov #, #, #:#:# PM``): the form of an item, never which one."""
    return re.sub(r"\d+", "#", " ".join(label.split()))


def days_of(start: date, end: date) -> list[date]:
    return [start + timedelta(days=n) for n in range((end - start).days + 1)]


@dataclass
class Sweep:
    """What the per-tile pass saw and did: per day for the log, per photo for the check."""

    tiles_per_day: dict[date, int] = field(default_factory=dict)  # every dated tile, screenshots included
    ticked_per_day: dict[date, int] = field(default_factory=dict)  # tiles the header missed, ticked one by one
    screenshots_per_day: dict[date, int] = field(default_factory=dict)  # tiles that are excluded items
    unticked_per_day: dict[date, int] = field(default_factory=dict)  # of those, the ones a header had selected
    selected_per_day: dict[date, int] = field(default_factory=dict)  # wanted tiles last seen ticked
    unticked: int = 0
    seen_screenshots: int = 0
    missing_screenshots: int = 0  # excluded items the timeline never showed
    wanted: int = 0  # week tiles that are not screenshots: each must end up ticked
    not_ticked: list[str] = field(default_factory=list)  # labels of wanted tiles last seen unticked or boxless
    screenshots_ticked: list[str] = field(default_factory=list)  # labels of screenshot tiles last seen ticked


# How many failing photos an error names; the rest are counted, so the message stays one line.
NAMED_PHOTOS = 5


def _named(labels: list[str]) -> str:
    more = f" and {len(labels) - NAMED_PHOTOS} more" if len(labels) > NAMED_PHOTOS else ""
    return "; ".join(sorted(labels)[:NAMED_PHOTOS]) + more


def selection_problem(sweep: Sweep, counter: int) -> Optional[str]:
    """Why the selection is not exactly the week minus its screenshots, or None when it is.

    The check is per photo: every wanted tile must have been seen ticked and every screenshot
    unticked, and Photos' own "N selected" counter must agree, which also catches items selected
    that the sweep never saw as tiles. Per-day figures depend on which header a tile was rendered
    under, so they are logged, never checked.
    """
    ticked = sweep.wanted - len(sweep.not_ticked)
    if not sweep.not_ticked and not sweep.screenshots_ticked and counter == sweep.wanted:
        return None
    parts = [f"{sweep.wanted} photos in the week should be selected; {ticked} are ticked and "
             f"Photos' counter reads {counter}"]
    if sweep.not_ticked:
        parts.append(f"not ticked ({len(sweep.not_ticked)}): {_named(sweep.not_ticked)}")
    if sweep.screenshots_ticked:
        parts.append(f"screenshots still ticked ({len(sweep.screenshots_ticked)}): {_named(sweep.screenshots_ticked)}")
    return "; ".join(parts)


@dataclass
class SweepState:
    """What the tile sweep has seen and done so far, kept across its passes (tile id -> value)."""

    week: dict[str, date] = field(default_factory=dict)  # every dated tile of the week: the one day record
    labels: dict[str, str] = field(default_factory=dict)  # week tile id -> its label
    checked: dict[str, Optional[bool]] = field(default_factory=dict)  # week tile id -> last seen ticked (None: no box)
    ticked: set[str] = field(default_factory=set)  # left unticked by the header, ticked by hand
    dropped: dict[str, str] = field(default_factory=dict)  # excluded tiles, by label
    unticked: set[str] = field(default_factory=set)  # excluded tiles a header had selected
    kinds: dict[str, str] = field(default_factory=dict)  # week tile id -> Photo / Video / Burst photo
    outside: dict[str, str] = field(default_factory=dict)  # dated tile id -> "before" / "after" the week
    undated: dict[str, str] = field(default_factory=dict)  # tile id -> label the sweep could not date
    orphans: set[str] = field(default_factory=set)  # labels of item checkboxes with no tile link
    head_day: dict[str, Optional[date]] = field(default_factory=dict)  # tile id -> date of the header it sits under
    misdated: dict[str, str] = field(default_factory=dict)  # week tile id -> its label is "earlier" / "later" than its header
    across_edge: set[str] = field(default_factory=set)  # of those, the ones whose label lies outside the week

    def place(self, scan: dict, start: date, end: date) -> list[tuple[dict, Optional[date]]]:
        """Each tile of ``scan`` with the day it counts under: its day header's, else its label's.

        A day header's select-all takes every tile under it, whatever date the tile's label reads
        (an item taken near midnight can read the neighbouring day), so a week header's tiles count
        on that header's day, dated the way ``select_week`` dates the header: by its first tile. A
        tile under a header outside the week is selected by no week header and is ticked by hand,
        so it counts on its label's day. A scan that has scrolled past a header leaves its tiles
        with no ``head``; they take the day of the tile before them in the scan, else keep the
        one they were last seen under. A pass that first saw a day's tiles before its header was
        rendered may so place them a day off; a later pass corrects them.
        """
        heads = {h["key"]: label_date(h["label"]) for h in scan.get("headers", ())}
        placed: list[tuple[dict, Optional[date]]] = []
        current: Optional[date] = None
        for tile in scan["tiles"]:
            if tile.get("head") is not None:
                self.head_day[tile["id"]] = heads.get(tile["head"])
            elif current is not None:
                self.head_day[tile["id"]] = current
            current = self.head_day.get(tile["id"])
            taken = label_date(tile["label"])
            if current is None or not start <= current <= end:
                placed.append((tile, taken))
                continue
            if taken and taken != current:
                self.misdated[tile["id"]] = "earlier" if taken < current else "later"
                if not start <= taken <= end:
                    self.across_edge.add(tile["id"])
            placed.append((tile, current))
        return placed


    def result(self, wanted: Counter) -> Sweep:
        """The sweep's outcome, every per-day figure read off ``week``, the one day record per tile."""
        def per_day(ids) -> dict[date, int]:
            return dict(Counter(self.week[i] for i in ids if i in self.week))

        keep = [i for i in self.week if i not in self.dropped]
        return Sweep(tiles_per_day=per_day(self.week), ticked_per_day=per_day(self.ticked),
                     screenshots_per_day=per_day(self.dropped), unticked_per_day=per_day(self.unticked),
                     selected_per_day=per_day(i for i in keep if self.checked.get(i)),
                     unticked=len(self.unticked), seen_screenshots=len(self.dropped),
                     missing_screenshots=sum((wanted - Counter(self.dropped.values())).values()),
                     wanted=len(keep), not_ticked=[self.labels[i] for i in keep if not self.checked.get(i)],
                     screenshots_ticked=[self.labels[i] for i in self.dropped if self.checked.get(i)])


@dataclass
class Selection:
    per_day: dict[date, int] = field(default_factory=dict)  # added by each day header's select-all
    tiles_per_day: dict[date, int] = field(default_factory=dict)
    ticked_per_day: dict[date, int] = field(default_factory=dict)  # tiles the header missed, ticked one by one
    screenshots_per_day: dict[date, int] = field(default_factory=dict)
    unticked_per_day: dict[date, int] = field(default_factory=dict)
    selected_per_day: dict[date, int] = field(default_factory=dict)  # wanted tiles last seen ticked
    wanted: int = 0  # week tiles that are not screenshots
    excluded: int = 0  # screenshot tiles in the week's timeline
    excluded_missing: int = 0
    selected: int = 0  # Photos' own "N selected" counter

    @property
    def selectable_per_day(self) -> dict[date, int]:
        """The sweep's tiles minus the excluded ones, per day."""
        return dict(Counter(self.tiles_per_day) - Counter(self.screenshots_per_day))


def settled_value(read: Callable[[], int], pause: Callable[[], None], floor: int,
                  stable_reads: int = 3, max_reads: int = 40) -> int:
    """``read()`` once it has stopped changing for ``stable_reads`` reads in a row.

    Photos counts a big day's items up after a select-all click rather than jumping to the total, so
    a single read right after the click is short. A value still at ``floor`` (nothing selected yet)
    never counts as settled until the reads run out.
    """
    last, run_length = -1, 0
    for _ in range(max_reads):
        value = read()
        run_length = run_length + 1 if value == last else 1
        last = value
        if run_length >= stable_reads and value != floor:
            return value
        pause()
    return last
