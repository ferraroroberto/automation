# Google

## 🚀 Overview

This folder holds one Google automation, a weekly Google Photos album sharer for the kids, driven through the web UIs.

## 📚 Documentation

- [`photos_weekly_album.md`](photos_weekly_album.md) — builds the week's (Saturday–Friday) Google Photos album by driving the Photos web UI with Playwright in real Chrome, leaving screenshots out, then shares it by link and saves a Gmail draft to the configured list (sent only with `--send`; Gmail helper: `gmail_web.py`); run as `python -m tools.google.photos_weekly_album` from the repo root, or on Saturday mornings by the app-launcher job `run_photos_weekly_album.bat` (`photos_weekly_album_job.py`), which sends a Telegram message with the outcome. The Google Photos Library API cannot see the whole library or share albums, which is why this drives a browser.

## 🔐 Google access

| Script | How it reaches Google | OAuth client and scopes |
| --- | --- | --- |
| `photos_weekly_album.py`, `photos_weekly_album_job.py`, `gmail_web.py` | a dedicated Chrome profile signed in by hand | none |

Nothing here holds an OAuth client or a token. A script that needs a Google API uses the fleet's shared client through project-scaffolding's vendored `google_oauth` component, with its own token and the narrowest scope the component offers; sending mail and full mailbox access are not among them.
