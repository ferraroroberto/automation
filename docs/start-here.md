# Start here: install and run the automation tools

This page takes the repo from a fresh clone to a working tool on Windows, one step at a time. Each step has a command, a check that it worked, and what to do if it did not. Run every command in PowerShell from the repo root. How the tools work once they run: [quick-reference.md](quick-reference.md).

## 1. Check the prerequisites

You need Windows 10 or 11, `git`, Python 3.9 or newer, and, for most audio and video tools, FFmpeg on `PATH`.

```powershell
git --version
py -3 --version
ffmpeg -version
```

- **Check:** each prints a version, and Python is 3.9 or newer. Skip the `ffmpeg` line if you use no audio or video tool.
- **If it fails:** install the missing tool (`winget install Git.Git`, `winget install Python.Python.3.14`, `winget install Gyan.FFmpeg`), open a new terminal and run the check again.

## 2. Clone and install

```powershell
git clone https://github.com/ferraroroberto/automation.git
cd automation
py -3 -m venv .venv
& .\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

- **Check:** `& .\.venv\Scripts\python.exe -m pip check` prints `No broken requirements found.`
- **If it fails:** read the first `ERROR:` line of the install. A download error is usually the network (two packages, the fleet's own helpers and checks, come from GitHub rather than PyPI); run the install line again.

## 3. Configure

```powershell
if (-not (Test-Path .env)) { Copy-Item .env.example .env }
```

Some tools also read a JSON file of their own. Where a tool has a `.json.sample` next to it, copy it without the `.sample` suffix and edit the paths. The parking poller keeps its own env file: copy `tools\parking\.env.example` to `tools\parking\.env`.

- **Check:** `Test-Path .env` prints `True`.
- **If it fails:** you are not in the repo root; `cd` into the clone and run the command again.

## 4. Secrets and machine paths (human)

Open `.env` and fill in only the keys of the tools you use. The comments in [`.env.example`](../.env.example) describe each folder path.

| Keys | Unlocks | Where to get them |
|---|---|---|
| `NOTION_API_TOKEN` | the Notion tools | an integration at `notion.so/my-integrations`, shared with the databases it reads |
| `FLEET_DATABASE_URL`, `FLEET_DATABASE_TOKEN` | the illustration samples, and the weekly journal export from its local table | the address and the `.env` of the service that holds the table |
| `IMGUR_ACCESS_TOKEN` | the Imgur rate-limit checker | the Imgur account page |
| `TUYA_API_KEY`, `TUYA_API_SECRET`, `TUYA_API_REGION` | the Smart Life tools | a Tuya IoT cloud project |
| the keys in `tools\parking\.env` | the parking poller | the booking site |

- **Check:** for each key you filled, this prints `False`, which means the sample placeholder is gone (change the key name): `[bool](Select-String -Path .env -Pattern '^NOTION_API_TOKEN=your_' -Quiet)`. Never print the values.
- **If it fails:** the key still holds the placeholder, and the service answers with an authentication error. Replace it and run the check again.

## 5. Run a tool

There is no single app to start: each tool is a script you run when you need it. This one needs no secrets, so it proves the install.

```powershell
& .\.venv\Scripts\python.exe tools\system\word_to_markdown.py --help
```

- **Check:** it prints a usage message and `$LASTEXITCODE` is `0`.
- **If it fails:** a `ModuleNotFoundError` means step 2 did not finish; run its install line again.

The [README](../README.md) lists every tool and links its own page.

## 6. Optional: the profile dashboard

The one tool with a web page. Copy its settings sample, put your own paths in it, then start it.

```powershell
$dir = 'tools\linkedin\profiles_data_extractor\common'
if (-not (Test-Path "$dir\linkedin_profiles_data.json")) { Copy-Item "$dir\linkedin_profiles_data.json.sample" "$dir\linkedin_profiles_data.json" }
& "$dir\main.bat"
```

- **Check:** the browser opens on the dashboard, and from a second terminal `(Invoke-WebRequest http://localhost:8501/_stcore/health).Content` prints `ok`.
- **If it fails:** read the console. If port 8501 is taken, Streamlit picks the next one and prints the address.

## 7. Optional: sign in to the browser tools (human)

Three tools drive a website in their own Chrome profile and need one sign-in by hand. Run only the ones you use.

```powershell
& .\.venv\Scripts\python.exe -m tools.parking.login
& .\.venv\Scripts\python.exe -m tools.google.photos_weekly_album --login
& .\.venv\Scripts\python.exe -m tools.system.outlook_web_mail --login
```

- **Check:** each ends by logging, in order, `token saved`, `profile signed in` and `signed in; profile saved`.
- **If it fails:** the window closed or timed out before the sign-in finished; run the same command again. The tool's page says what else it needs: [parking](../tools/parking/README.md), [Photos album](../tools/google/photos_weekly_album.md), [Outlook mail](../tools/system/outlook_web_mail.md).

## Next

- How the tools work behind the screens, including the scheduled ones: [quick-reference.md](quick-reference.md).

## For an agent

Work the steps in order and run each success check before the next step. Stop and ask the owner at every step marked **human**: step 4 (secrets and machine paths) and step 7 (sign-ins). Steps 6 and 7 are optional: run them only when the owner asks for those tools. Never invent a secret, never write a value into `.env` the owner has not given, and never delete a file to get past a failed step.
