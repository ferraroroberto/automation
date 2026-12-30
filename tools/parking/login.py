"""One-time (about monthly) manual login that saves the site token to .env.

``python -m tools.parking.login``   opens a dedicated Chrome profile; you sign in by hand
                              (SSO + any 2FA); the token is read from the page's
                              localStorage and written to .env as PARKING_TOKEN.
``python -m tools.parking.login --refresh``  headless: re-reads the token from the saved profile.

The token is never printed or logged; only its expiry is.
"""

from __future__ import annotations

import argparse
import logging
import sys
import time
from datetime import datetime, timezone
from typing import Optional

from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import sync_playwright

from common.browser_stealth import launch_persistent
from tools.parking import auth
from tools.parking.config import PROFILE_DIR, load_env, set_env_value

logger = logging.getLogger("tools.parking.login")


def _read_token(context) -> Optional[str]:
    """Token from any open page; pages mid-navigation (SSO redirects) or on other origins are skipped."""
    for page in context.pages:
        try:
            token = auth.normalize_token(page.evaluate("() => window.localStorage.getItem('token')"))
        except PlaywrightError:
            continue
        if token:
            return token
    return None


def grab_token(site_url: str, headless: bool, wait_seconds: int) -> Optional[str]:
    # runtime-write-exempt: tools/parking/ is its own ROOT, so its state, logs and browser profile sit under it by design and a live job reads them; moving them is owner-gated
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as pw:
        context = launch_persistent(pw, str(PROFILE_DIR), headless)
        try:
            page = context.pages[0] if context.pages else context.new_page()
            # security-exempt: the address is the PARKING_URL the owner sets in .env
            page.goto(site_url)
            deadline = time.monotonic() + wait_seconds
            while time.monotonic() < deadline:
                token = _read_token(context)
                expiry = auth.jwt_expiry(token) if token else None
                if token and expiry and expiry > datetime.now(timezone.utc):
                    return token
                time.sleep(2)
            return None
        finally:
            context.close()


def main(argv: Optional[list] = None) -> int:
    parser = argparse.ArgumentParser(description="Save the parking site token to .env.")
    parser.add_argument("--refresh", action="store_true", help="headless re-read from the saved profile")
    args = parser.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    site_url = load_env().get("PARKING_URL")
    if not site_url:
        logger.error("❌ PARKING_URL missing in .env")
        return 2
    if not args.refresh:
        logger.info("ℹ️ A Chrome window will open. Sign in by hand; it closes by itself (10 min max).")
    token = grab_token(site_url, headless=args.refresh, wait_seconds=60 if args.refresh else 600)
    if not token:
        # security-exempt: logs one of two fixed reason strings, never the token
        logger.error("❌ no valid token found - %s", "sign in did not complete in time"
                     if not args.refresh else "the saved profile is not logged in; run without --refresh")
        return 1
    set_env_value("PARKING_TOKEN", token)
    # security-exempt: logs only the expiry time, never the token
    logger.info("✅ token saved; expires %s", auth.jwt_expiry(token).isoformat())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
