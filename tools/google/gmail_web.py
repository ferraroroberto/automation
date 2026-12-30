"""Gmail on the web through an already-open Playwright page: find, draft and send by exact subject.

The caller owns the browser (real Chrome on a signed-in persistent profile, via the repo-root
``common/browser_stealth.py``). Selectors are matched on the English UI; see
``tools/google/photos_weekly_album.md`` for the flow and its failure modes.
"""

from __future__ import annotations

import logging
import re
from datetime import datetime
from pathlib import Path
from typing import Iterable, Optional
from urllib.parse import quote

from tools.system._lib import runtime_files

logger = logging.getLogger("gmail_web")

GMAIL_URL = "https://mail.google.com/mail/u/0/"
# Gmail's empty search: the first wording under its "most recent" result order, the second otherwise.
# A positive notice is required, because an empty list read as "none" would draft or send twice.
NO_MATCH = re.compile(r"No exact matches|No messages matched your search")
# Settle waits are stated guesses (not measurements): Gmail exposes no "finished rendering" signal to wait on.
NAV_SETTLE_MS = 3_000  # guess: the inbox shell paints its list after domcontentloaded
SEARCH_RETRY_MS = 3_000  # guess: a just-sent message needs this long to reach the search index before a retry
ROW_POLL_MS = 500  # pause between checks for the first result row or the empty-search notice
SEARCH_LOAD_MS = 30_000  # guess: a slow Gmail paints neither state for well over 10 s
SEARCH_LOADS = 2  # the navigation, then one reload
BODY_SETTLE_MS = 1_500  # guess: typed text must register before Save & close, or the draft saves truncated
DRAFT_SAVED_SETTLE_MS = 2_000  # guess: the saved draft needs this long to appear in the Drafts list
SENT_SETTLE_MS = 3_000  # guess: the sent copy needs this long to appear in Sent
EMAIL_RE = re.compile(r"[^@\s,;<>]+@[^@\s,;<>]+\.[^@\s,;<>]+")

# Recipient chips in a compose window carry the address in one of these attributes.
RECIPIENTS_JS = r"""(dialog) => [...dialog.querySelectorAll('[email], [data-hovercard-id]')]
  .map(e => e.getAttribute('email') || e.getAttribute('data-hovercard-id') || '')
  .filter(a => a.includes('@'))"""


class GmailError(RuntimeError):
    """Gmail did not behave as the flow expects."""


class GmailNotSignedIn(GmailError):
    pass


def norm(text: str) -> str:
    return " ".join(text.split())


class GmailWeb:
    """Drafts and sends on one Playwright page that is signed in to Google."""

    def __init__(self, page, shot_dir: Optional[Path] = None) -> None:
        self.page = page
        self.shot_dir = shot_dir

    def _go(self, fragment: str = "#inbox") -> None:
        # security-exempt: the host is the constant GMAIL_URL; only the fragment after it varies
        self.page.goto(GMAIL_URL + fragment, wait_until="domcontentloaded")
        self.page.bring_to_front()
        self.page.wait_for_timeout(NAV_SETTLE_MS)

    def require_signed_in(self) -> None:
        self._go()
        compose = self.page.get_by_role("button", name=re.compile(r"^Compose$", re.I))
        try:
            compose.first.wait_for(state="visible", timeout=30_000)
        except Exception as exc:
            raise GmailNotSignedIn("the dedicated Chrome profile is not signed in to Gmail") from exc

    def subjects(self, folder: str, subject: str, expect: bool = False) -> list[str]:
        """Subjects in ``folder`` (``draft`` or ``sent``) equal to ``subject`` (Gmail's search is fuzzy).

        ``expect``: the message was just saved or sent, so search again a few times before
        answering "none" (the search can lag a moment behind).
        """
        query = f'in:{folder} subject:"{subject}"'
        for attempt in range(3 if expect else 1):
            if attempt:
                self.page.wait_for_timeout(SEARCH_RETRY_MS)
            self._go("#search/" + quote(query, safe=""))
            self._await_search(folder)
            found = [norm(t) for t in self.page.locator("[role=main] tr.zA:visible span.bog").all_inner_texts()]
            matches = [s for s in found if s == norm(subject)]
            if matches:
                return matches
        return []

    def _await_search(self, folder: str) -> None:
        """Wait for the open search to list rows or say none matched, reloading once if it does neither."""
        rows = self.page.locator("[role=main] tr.zA:visible")
        empty = self.page.locator("[role=main]:visible", has_text=NO_MATCH)
        for load in range(1, SEARCH_LOADS + 1):
            if load > 1:
                self.page.reload(wait_until="domcontentloaded")
                self.page.wait_for_timeout(NAV_SETTLE_MS)
            state = "neither"
            for poll in range(SEARCH_LOAD_MS // ROW_POLL_MS + 1):
                if poll:
                    self.page.wait_for_timeout(ROW_POLL_MS)
                if rows.count():
                    state = "rows"
                elif empty.count():
                    state = "no-match notice"
                if state != "neither":
                    break
            logger.info("ℹ️ %s search, attempt %d/%d: %s", folder, load, SEARCH_LOADS, state)
            if state != "neither":
                return
        self._save_unreadable(folder)
        raise GmailError(f"the {folder} search neither listed messages nor said none matched")

    def _save_unreadable(self, folder: str) -> None:
        """Keep a local picture of a page read as neither state; it shows mail, so it never leaves the machine."""
        try:
            folder_path = runtime_files.make_dirs(self.shot_dir or runtime_files.runtime_data_dir())
            path = folder_path / f"gmail_{folder}_search_neither_{datetime.now():%Y%m%d_%H%M%S}.png"
            self.page.screenshot(path=str(path))
        except Exception as exc:  # the search failure is the error to report
            logger.warning("⚠️ could not save a screenshot of the %s search: %s", folder, exc)
            return
        logger.error("❌ %s search unreadable; local screenshot: %s", folder, path)

    def _row(self, subject: str):
        exact = re.compile(rf"^\s*{re.escape(norm(subject))}\s*$")
        return self.page.locator("[role=main] tr.zA:visible").filter(
            has=self.page.locator("span.bog", has_text=exact)).first

    def _compose_dialog(self):
        dialog = self.page.locator("[role=dialog]").filter(has=self.page.locator('input[name="subjectbox"]')).last
        dialog.wait_for(state="visible", timeout=20_000)
        return dialog

    def _recipients(self, dialog) -> set[str]:
        return {a.lower() for a in dialog.evaluate(RECIPIENTS_JS)}

    def create_draft(self, to: Iterable[str], subject: str, body: str) -> None:
        """Compose a message, check its recipients, then Save & close. Never sends."""
        wanted = {a.lower() for a in to}
        self._go()
        self.page.get_by_role("button", name=re.compile(r"^Compose$", re.I)).first.click()
        dialog = self._compose_dialog()
        field = dialog.get_by_role("combobox", name="To recipients")
        suggesting = dialog.locator('input[aria-label="To recipients"][aria-expanded="true"]')
        field.click()
        for address in sorted(wanted):
            # Once the suggestion list is open, Tab turns the typed address into a chip, empties the
            # field and closes the list, keeping focus in To. Before it opens, Tab moves on to
            # Subject. A trailing comma leaves the text in the field and the list open over Subject.
            # Escape with no list open closes the compose window.
            field.press_sequentially(address, delay=25)
            try:
                suggesting.wait_for(state="visible", timeout=10_000)
            except Exception as exc:
                raise GmailError("Gmail's suggestion list didn't open for a typed address") from exc
            field.press("Tab")
            try:
                suggesting.wait_for(state="hidden", timeout=10_000)
            except Exception as exc:
                raise GmailError("Gmail's suggestion list stayed open after Tab") from exc
        dialog.locator('input[name="subjectbox"]').click()
        got = self._recipients(dialog)
        logger.info("ℹ️ compose: %d addresses typed, %d recipient chips", len(wanted), len(got))
        if got != wanted:
            dialog.locator('[aria-label^="Discard draft"]').first.click()
            raise GmailError(f"compose shows {len(got)} recipients, not the {len(wanted)} configured; "
                             "draft discarded")
        dialog.locator('input[name="subjectbox"]').press_sequentially(subject, delay=25)
        text = dialog.get_by_role("textbox", name="Message Body")
        text.click()
        self.page.keyboard.press("Control+Home")  # above any signature
        for number, line in enumerate(body.split("\n")):
            if number:
                self.page.keyboard.press("Enter")
            if line:
                self.page.keyboard.insert_text(line)
        self.page.wait_for_timeout(BODY_SETTLE_MS)
        dialog.get_by_role("button", name="Save & close").click()
        dialog.wait_for(state="detached", timeout=20_000)
        self.page.wait_for_timeout(DRAFT_SAVED_SETTLE_MS)

    def send_draft(self, subject: str, to: Iterable[str], must_contain: str) -> None:
        """Open the one draft titled ``subject``; send it only if it carries ``must_contain`` and ``to``."""
        if len(self.subjects("draft", subject)) != 1:
            raise GmailError("expected exactly one draft with this run's subject")
        self._row(subject).click()
        dialog = self._compose_dialog()
        body = dialog.get_by_role("textbox", name="Message Body").inner_text()
        if must_contain not in body:
            raise GmailError("the draft's body doesn't carry this run's share link; not sent")
        if self._recipients(dialog) != {a.lower() for a in to}:
            raise GmailError("the draft's recipients differ from the configured list; not sent")
        dialog.get_by_role("button", name=re.compile(r"^Send\b")).first.click()
        dialog.wait_for(state="detached", timeout=30_000)
        self.page.wait_for_timeout(SENT_SETTLE_MS)
