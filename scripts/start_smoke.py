"""Disposable start smoke for the clean-tree ratchet: one render of the Streamlit hub.

Runs the app script once, in process, on a made-up config and workbook in the
scratch folder given as the argument. It opens no port, reads no real config and
reaches no browser or service; exit 0 means every tab rendered without an error.
"""

import json
import sys
from pathlib import Path

import pandas as pd
from streamlit.testing.v1 import AppTest

REPO_ROOT = Path(__file__).resolve().parents[1]
APP_DIR = REPO_ROOT / "tools" / "linkedin" / "profiles_data_extractor" / "common"
sys.path.extend([str(REPO_ROOT), str(APP_DIR)])

from tools.system._lib import runtime_files  # noqa: E402


def main(data_dir: Path) -> int:
    contacts = runtime_files.outside_repo(data_dir / "contacts.xlsx")
    # security-exempt: a fixed made-up row written to a scratch workbook; no outside text reaches a cell
    pd.DataFrame(
        [{"name": "Sample Person", "company": "Sample Co", "search_type": "sample",
          "date_contacted": pd.Timestamp("2026-01-02"), "date_connected": pd.NaT}]
    ).to_excel(contacts, index=False)
    config = data_dir / "config.json"
    runtime_files.save_text(config, json.dumps(
        {"destination_file": str(contacts), "history_file": str(data_dir / "history.xlsx")}
    ))

    import profiles_config

    profiles_config.CONFIG_PATH = config
    app = AppTest.from_file(str(APP_DIR / "main.py"), default_timeout=60).run()

    problems = [str(item.value) for item in [*app.exception, *app.error]]
    if not app.tabs:
        problems.append("the hub rendered no tabs")
    for problem in problems:
        print(problem, file=sys.stderr)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main(Path(sys.argv[1])))
