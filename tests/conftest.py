"""`_lib` names both a package (tools/system) and a module (the profiles extractor).

Each tool puts its own folder on sys.path, so in one pytest process whichever was imported first
would answer for both. Forget the module before each test file is collected.
"""

import sys
from pathlib import Path

MODULE_DIR = Path(__file__).resolve().parents[1] / "tools" / "linkedin" / "profiles_data_extractor" / "common"


def pytest_collectstart(collector) -> None:
    module = sys.modules.get("_lib")
    if module is None or hasattr(module, "__path__"):
        return
    del sys.modules["_lib"]
    sys.path[:] = [entry for entry in sys.path if Path(entry).resolve() != MODULE_DIR]
