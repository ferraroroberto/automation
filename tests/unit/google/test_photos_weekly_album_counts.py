"""Offline tests for the Photos weekly album's per-day counting and its completeness guard
(no browser, no network)."""

import unittest
from datetime import date

from tools.google import photos_weekly_album as pwa


class SettledValueTests(unittest.TestCase):
    """A big day's select-all counts up over a few reads; a single early read is short."""

    @staticmethod
    def _reads(values):
        feed = iter(values)
        return lambda: next(feed)

    def test_a_counter_still_climbing_is_waited_out(self):
        reads = self._reads([100, 180, 260, 290, 290, 290, 290])
        self.assertEqual(pwa.settled_value(reads, lambda: None, floor=100), 290)

    def test_a_value_stuck_at_the_floor_is_not_settled(self):
        pauses = []
        value = pwa.settled_value(lambda: 100, lambda: pauses.append(1), floor=100, max_reads=5)
        self.assertEqual((value, len(pauses)), (100, 5))

    def test_a_small_day_settles_after_the_stable_reads(self):
        pauses = []
        value = pwa.settled_value(self._reads([115, 115, 115, 115]), lambda: pauses.append(1), floor=100)
        self.assertEqual((value, len(pauses)), (115, 2))


class SelectionProblemTests(unittest.TestCase):
    """The per-photo check: each wanted photo ticked, each screenshot unticked, the counter agreeing."""

    @staticmethod
    def _sweep(wanted, not_ticked=(), screenshots_ticked=()):
        return pwa.Sweep(wanted=wanted, not_ticked=list(not_ticked), screenshots_ticked=list(screenshots_ticked))

    def test_every_photo_ticked_and_the_counter_agreeing_passes(self):
        self.assertIsNone(pwa.selection_problem(self._sweep(222), 222))

    def test_the_error_prints_the_real_totals_and_names_the_photos(self):
        got = pwa.selection_problem(self._sweep(222, ["Photo - b", "Photo - a"]), 220)
        self.assertEqual(got, "222 photos in the week should be selected; 220 are ticked and Photos' counter "
                              "reads 220; not ticked (2): Photo - a; Photo - b")

    def test_a_screenshot_left_ticked_fails(self):
        got = pwa.selection_problem(self._sweep(10, screenshots_ticked=["Photo - s"]), 11)
        self.assertIn("screenshots still ticked (1): Photo - s", got)

    def test_a_counter_above_the_ticked_photos_fails(self):
        """An item selected that the sweep never saw as a tile shows only on the counter."""
        self.assertIn("10 are ticked and Photos' counter reads 11", pwa.selection_problem(self._sweep(10), 11))

    def test_a_long_list_names_five_and_counts_the_rest(self):
        got = pwa.selection_problem(self._sweep(20, [f"Photo - {n:02d}" for n in range(8)]), 12)
        self.assertTrue(got.endswith("Photo - 04 and 3 more"))


class CollectGuardTests(unittest.TestCase):
    START, END = date(2026, 10, 24), date(2026, 10, 30)

    def _web(self, sweep, selected):
        web = pwa.PhotosWeb.__new__(pwa.PhotosWeb)
        web.screenshot_labels = lambda s, e: {}
        web.select_week = lambda s, e: {self.START: 0}
        web.drop_excluded = lambda s, e, x: sweep
        web._counter = lambda: selected
        return web

    def test_a_photo_not_ticked_aborts_and_names_it(self):
        sweep = pwa.Sweep(wanted=3, not_ticked=["Photo - Landscape - Oct 24, 2026, 10:00:01 AM"])
        with self.assertRaises(pwa.FlowError) as ctx:
            self._web(sweep, 2).collect(self.START, self.END)
        self.assertIn("3 photos in the week should be selected; 2 are ticked", str(ctx.exception))
        self.assertIn("Oct 24, 2026, 10:00:01 AM", str(ctx.exception))

    def test_every_photo_ticked_passes_whatever_the_day_header_counts(self):
        sweep = pwa.Sweep(tiles_per_day={self.START: 290}, selected_per_day={self.START: 286}, wanted=286)
        sel = self._web(sweep, 286).collect(self.START, self.END)
        self.assertEqual((sel.wanted, sel.selected), (286, 286))


class _LazyTimeline(pwa.PhotosWeb):
    """A timeline that renders ``VIEW`` tiles; scrolling renders and loads more.

    Like Photos, a day header's select-all ticks only that day's tiles loaded so far (up to
    ``AHEAD`` below the view), so a day taller than that is selected short.
    """

    VIEW, AHEAD, STEP = 20, 30, 10

    def __init__(self, days, screenshots=(), unrevealed_days=()):
        self.tiles = [(f"t{d:%m%d}-{n}", d) for d, count in days for n in range(count)]
        self.shots = set(screenshots)  # tile ids that are also in the screenshots collection
        self.unrevealed = set(unrevealed_days)  # days whose header checkbox never shows
        self.selected: set[str] = set()
        self.pos = self.loaded = 0
        self.page = self

    def _move(self, pos):
        self.pos = pos
        self.loaded = max(self.loaded, pos + self.VIEW + self.AHEAD)

    @staticmethod
    def _label(day, tid):
        n = int(tid.rsplit("-", 1)[1])  # one distinct second per tile, as real labels are
        return f"Photo - Landscape - {day:%b} {day.day}, {day.year}, 10:{n // 60:02d}:{n % 60:02d} AM"

    def _scan(self):
        shown = self.tiles[self.pos:self.pos + self.VIEW]
        first = {}
        for tid, day in self.tiles:
            first.setdefault(day, tid)
        shown_heads = {first[day] for tid, day in shown if first[day] == tid}
        return {"visible": True,
                "headers": [{"key": tid, "label": self._label(day, tid), "checked": False}
                            for tid, day in shown if first[day] == tid],
                "tiles": [{"id": tid, "label": self._label(day, tid), "checked": tid in self.selected, "box": True,
                           "head": first[day] if first[day] in shown_heads else None}
                          for tid, day in shown]}

    def _open(self, url):
        self._move(0)

    def _wheel(self):
        if self.pos + self.VIEW >= len(self.tiles):
            return False
        self._move(self.pos + self.STEP)
        return True

    def _counter(self):
        return len(self.selected)

    def _settled_counter(self, before):
        return self._counter()

    def screenshot_labels(self, start, end):
        days = dict(self.tiles)
        return {tid: self._label(days[tid], tid) for tid in self.shots}

    def _click_checked(self, selector, reveal, want, what):
        key = selector.split('"')[1]
        if selector.startswith("[data-pwa-tile"):
            (self.selected.add if want else self.selected.discard)(key)
            return
        day = dict(self.tiles)[key]
        if day in self.unrevealed:
            raise pwa.FlowError(f"{what}: the checkbox could not be scrolled into view and revealed")
        self.selected |= {tid for i, (tid, d) in enumerate(self.tiles) if d == day and i < self.loaded}

    def wait_for_timeout(self, ms):
        pass

    def evaluate(self, js, arg=None):
        if js == pwa.SCROLL_POS_JS:
            return self.pos
        if js == pwa.SCROLL_TOP_JS:
            return self._move(arg)
        if js == pwa.HEAD_NEAR_TOP_JS:
            index = [tid for tid, _ in self.tiles].index(arg)
            self._move(index)
            return True
        return self._scan()


class LazyDayTests(unittest.TestCase):
    def test_tiles_a_short_day_header_left_are_ticked_and_the_week_is_whole(self):
        start, end = date(2026, 10, 24), date(2026, 10, 30)
        counts = {date(2026, 10, 30): 42, date(2026, 10, 29): 74, date(2026, 10, 28): 31,
                  date(2026, 10, 27): 29, date(2026, 10, 26): 25, date(2026, 10, 25): 28, start: 300}
        web = _LazyTimeline([*counts.items(), (date(2026, 10, 23), 30)])
        sel = web.collect(start, end)
        week = {tid for tid, day in web.tiles if start <= day <= end}
        self.assertEqual((sel.selected_per_day, sel.selected, web.selected), (counts, 529, week))
        self.assertLess(sel.per_day[start], 300)  # the header alone fell short, as on the live library


class _LateTileTimeline(_LazyTimeline):
    """A timeline whose tile ``late_id`` is not exposed to the sweep until pass ``from_pass``.

    The day header's select-all still takes it, as on the live library, so the header count
    is one ahead of what the first pass sees.
    """

    def __init__(self, days, late_id, from_pass):
        super().__init__(days)
        self.late_id, self.from_pass, self.passes = late_id, from_pass, 0

    def _scan(self):
        scan = super()._scan()
        if self.passes < self.from_pass:
            scan["tiles"] = [t for t in scan["tiles"] if t["id"] != self.late_id]
        return scan

    def evaluate(self, js, arg=None):
        if js == pwa.SCROLL_TOP_JS:
            self.passes += 1  # drop_excluded starts every pass from the top
        return super().evaluate(js, arg)


class SweepConvergenceTests(unittest.TestCase):
    START, END = date(2026, 11, 7), date(2026, 11, 13)
    DAYS = [(date(2026, 11, 13), 12), (date(2026, 11, 12), 40), (date(2026, 11, 6), 10)]
    LATE = "t1112-20"

    def test_a_tile_exposed_only_on_the_second_pass_is_counted(self):
        web = _LateTileTimeline(self.DAYS, self.LATE, from_pass=2)
        with self.assertLogs("photos_weekly_album", "INFO") as logs:
            sel = web.collect(self.START, self.END)
        self.assertEqual((sel.tiles_per_day[date(2026, 11, 12)], sel.selected), (40, 52))
        self.assertTrue(any("missed (kinds: Photo 1)" in line for line in logs.output))
        self.assertTrue(any("tile sweep kinds: Photo 52; dated outside the week: before" in line
                            for line in logs.output))

    def test_the_sweep_stops_once_a_pass_adds_nothing(self):
        web = _LateTileTimeline(self.DAYS, self.LATE, from_pass=2)
        web.collect(self.START, self.END)
        self.assertEqual(web.passes, 3)  # pass 1 misses it, pass 2 finds it, pass 3 confirms

    def test_a_tile_that_never_appears_still_stops_the_run(self):
        web = _LateTileTimeline(self.DAYS, self.LATE, from_pass=99)
        with self.assertRaises(pwa.FlowError) as ctx:
            web.collect(self.START, self.END)
        # The header selected it, so only the counter sees it: one more selected than the sweep's tiles.
        self.assertIn("51 photos in the week should be selected; 51 are ticked and Photos' counter reads 52",
                      str(ctx.exception))
        self.assertEqual(web.passes, 2)  # a repeat that finds nothing new ends the sweep


class _MisdatedTimeline(_LazyTimeline):
    """A timeline whose tile ``odd_id`` sits under its own day's header but whose label reads ``label_day``,
    as an item taken near midnight can."""

    def __init__(self, days, odd_id, label_day):
        super().__init__(days)
        self.odd_id, self.label_day = odd_id, label_day

    def _scan(self):
        scan = super()._scan()
        for tile in scan["tiles"]:
            if tile["id"] == self.odd_id:
                tile["label"] = self._label(self.label_day, self.odd_id)
        return scan


class DayHeaderDateTests(unittest.TestCase):
    START, END = date(2026, 11, 7), date(2026, 11, 13)
    DAYS = [(date(2026, 11, 8), 12), (date(2026, 11, 7), 11), (date(2026, 11, 6), 10)]

    def test_a_first_day_tile_whose_label_reads_the_day_before_passes_the_preflight(self):
        web = _MisdatedTimeline(self.DAYS, "t1107-10", date(2026, 11, 6))
        with self.assertLogs("photos_weekly_album", "INFO") as logs:
            sel = web.collect(self.START, self.END)
        self.assertEqual((sel.tiles_per_day[self.START], sel.per_day[self.START], sel.selected), (11, 11, 23))
        self.assertTrue(any("1 tile(s) whose label date differs from the day header" in line
                            and "across the week edge 1" in line for line in logs.output))

    def test_a_mid_week_tile_whose_label_reads_the_next_day_counts_on_its_header_day(self):
        web = _MisdatedTimeline(self.DAYS, "t1107-1", date(2026, 11, 8))
        sel = web.collect(self.START, self.END)
        self.assertEqual(sel.selected_per_day, {date(2026, 11, 8): 12, self.START: 11})


class ScreenshotGapTests(unittest.TestCase):
    """Screenshots the day's select-all never ticked are swept but rightly left out of the album."""

    START, END = date(2026, 11, 7), date(2026, 11, 13)
    HEADER_DAY, FALLBACK_DAY, PLAIN_DAY = date(2026, 11, 13), date(2026, 11, 12), date(2026, 11, 11)

    def _timeline(self):
        days = [(self.HEADER_DAY, 55), (self.FALLBACK_DAY, 51), (self.PLAIN_DAY, 30), (date(2026, 11, 6), 30)]
        # The header day's last tile lies past what its select-all reaches; the fallback day has 11.
        shots = {f"t{self.HEADER_DAY:%m%d}-54", *(f"t{self.FALLBACK_DAY:%m%d}-{n}" for n in range(0, 44, 4))}
        return _LazyTimeline(days, screenshots=shots, unrevealed_days=[self.FALLBACK_DAY]), shots

    def test_the_week_is_whole_when_unticked_screenshots_are_swept(self):
        web, shots = self._timeline()
        sel = web.collect(self.START, self.END)
        wanted = {tid for tid, day in web.tiles if self.START <= day <= self.END and tid not in shots}
        self.assertEqual(web.selected, wanted)
        self.assertEqual(sel.selected_per_day, {self.HEADER_DAY: 54, self.FALLBACK_DAY: 40, self.PLAIN_DAY: 30})
        self.assertEqual((sel.wanted, sel.excluded, sel.selected), (124, 12, 124))

    def test_a_tick_that_never_landed_still_aborts_on_the_counter(self):
        web, _ = self._timeline()
        real_click = web._click_checked

        def drop_one_tile(selector, reveal, want, what):
            if want and selector.startswith("[data-pwa-tile") and "t1112-3" in selector:
                return  # a click that reports success but ticks nothing
            real_click(selector, reveal, want, what)

        web._click_checked = drop_one_tile
        with self.assertRaises(pwa.FlowError) as ctx:
            web.collect(self.START, self.END)
        self.assertIn("124 photos in the week should be selected; 115 are ticked and Photos' counter reads 115; "
                      "not ticked (9): ", str(ctx.exception))


class _LateHeaderTimeline(_LazyTimeline):
    """A timeline whose ``late_day`` header is not rendered until sweep pass ``from_pass``.

    Like Photos' page script, each of that day's tiles then carries the key of the header rendered
    above it in the scan (the day before's), so a first pass places them on the wrong day. Its
    header checkbox never shows, so select_week leaves the day to the tile sweep.
    """

    def __init__(self, days, late_day, from_pass):
        super().__init__(days, unrevealed_days=[late_day])
        self.late_day, self.from_pass, self.passes = late_day, from_pass, 0

    def _scan(self):
        scan = super()._scan()
        if self.passes >= self.from_pass:
            return scan
        days = dict(self.tiles)
        scan["headers"] = [h for h in scan["headers"] if days[h["key"]] != self.late_day]
        head = None
        for tile in scan["tiles"]:
            if days[tile["id"]] != self.late_day:
                head = tile["head"]
            else:
                tile["head"] = head
        return scan

    def evaluate(self, js, arg=None):
        if js == pwa.SCROLL_TOP_JS:
            self.passes += 1
        return super().evaluate(js, arg)


class LateDayHeaderTests(unittest.TestCase):
    """A day whose header renders only on a later pass: its tiles are ticked by hand under the day before."""

    START, END = date(2026, 12, 5), date(2026, 12, 11)
    TUE, MON = date(2026, 12, 8), date(2026, 12, 7)
    DAYS = [(TUE, 56), (MON, 26), (date(2026, 12, 6), 55), (date(2026, 12, 4), 10)]

    def test_the_week_passes_when_every_photo_is_ticked_whatever_day_a_pass_gave_it(self):
        web = _LateHeaderTimeline(self.DAYS, self.MON, from_pass=2)
        sel = web.collect(self.START, self.END)
        week = {tid for tid, day in web.tiles if self.START <= day <= self.END}
        self.assertEqual((web.selected, sel.selected), (week, 137))
        self.assertEqual(sel.selected_per_day, {self.TUE: 56, self.MON: 26, date(2026, 12, 6): 55})
        self.assertEqual(sel.ticked_per_day[self.MON], 26)  # its header never showed, so all by hand


if __name__ == "__main__":
    unittest.main()
