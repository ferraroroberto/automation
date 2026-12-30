# Quick reference: how the automation tools work

A set of independent Python tools for one Windows user: media handling, Notion, LinkedIn, web-mail and photo jobs, and desktop utilities. There is no central app or server: each tool is a script, run by hand, by the app-launcher Jobs tab, by a Windows Scheduled Task or from the tray. Installing it: [start-here.md](start-here.md).

## Processes

| Process | Started by | Does |
|---|---|---|
| Parking poller | app-launcher job `parking-poll`, every 5 minutes, through `tools\parking\run-poll.bat` | books a free parking slot on the configured days, then exits ([doc](../tools/parking/README.md)) |
| Weekly Photos album | app-launcher job, Saturday morning, through `tools\google\run_photos_weekly_album.bat` | builds and shares the week's album and drafts the email, then exits ([doc](../tools/google/photos_weekly_album.md)) |
| Copilot key remap | Scheduled Task `RemapCopilotKey`, at logon | keeps running and rewrites the Copilot key to Ctrl ([doc](../tools/system/copilot_remap/README.md)) |
| HWiNFO restart | an external scheduler | restarts HWiNFO64 once, then exits ([doc](../tools/system/README.md)) |
| Notion articles sync | `tools\notion\articles_sync\notion_articles_sync.bat` | keeps running and syncs every 5 minutes until stopped ([doc](../tools/notion/articles_sync/notion_articles_sync_readme.md)) |
| Text expander | `tools\system\textexpander\run_text_expander.bat` | stays in the tray ([doc](../tools/system/textexpander/README_Text_Expander.md)) |
| Profile dashboard | `tools\linkedin\profiles_data_extractor\common\main.bat` | serves the Streamlit pages in the browser ([doc](../tools/linkedin/profiles_data_extractor/README.md)) |

Everything else runs once and exits, or lives only as long as its window. The [README](../README.md) lists them all.

## Ports

| Port | Serves | Notes |
|---|---|---|
| 8501 | the profile dashboard | Streamlit's default; it takes the next free port when 8501 is busy; listens on this computer only, set in the dashboard's `.streamlit/config.toml` |
| 9222 | Chrome remote debugging | opened by `tools\linkedin\profiles_data_extractor\devtools\start_chrome_debug.bat` for the profile data tools; anything on this PC can drive that Chrome while it is open |

No other tool listens on a port.

## Where state lives

| State | Location | Kept across an update |
|---|---|---|
| Secrets and machine paths | `.env` at the repo root; `tools\parking\.env` for the parking poller | yes, never committed |
| Per-tool settings | a JSON file beside the tool; those with a `.json.sample` are yours and untracked | yes for the untracked ones; a tracked one follows the repo |
| Logs of the tools that use the shared runtime folder | `%LOCALAPPDATA%\automation\` (`AUTOMATION_RUNTIME_DIR` moves it) | yes |
| Parking run state and logs | `tools\parking\state\`, `tools\parking\logs\` | yes |
| Parking sign-in | `tools\parking\.browser-profile\` (`PARKING_PROFILE_DIR` moves it) | yes |
| Photos sign-in | `%USERPROFILE%\.photos-weekly-album-profile` | yes |
| Outlook sign-in | `%USERPROFILE%\.outlook-web-drafts-profile` (`OUTLOOK_WEB_PROFILE_DIR` moves it) | yes |
| Notion sync position | `tools\notion\articles_sync\notion_articles_sync_last_time.txt` | yes |

To update: `git pull`, then `& .\.venv\Scripts\python.exe -m pip install -r requirements.txt`.

## Restart matrix

| You changed | Restart |
|---|---|
| Python of a job or a one-shot tool | nothing, the next run picks it up |
| `copilot_remap.py` or `chord.json` | `Stop-ScheduledTask -TaskName RemapCopilotKey`, then `Start-ScheduledTask -TaskName RemapCopilotKey` |
| Notion sync code or its JSON | stop it with Ctrl+C and run its `.bat` again |
| Text expander code | quit it from the tray and run its `.bat` again |
| Dashboard code | stop it with Ctrl+C and run `main.bat` again |
| `.env` | every running process that reads the changed key; jobs read it on their next run |

No process reports the build it serves. A long-running one holds the code it started with, so restart it after a pull before calling a change live.

## Go deeper

- [layout.md](layout.md): where code and tests go.
- [architecture.mmd](architecture.mmd): the domains and the external services each one talks to.
- [CLAUDE.md](../CLAUDE.md): the Gate and the working rules.
- [git-author-email.md](git-author-email.md): the commit author address.
