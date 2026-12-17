"""Every shipped tool directly under `tools/system/` is named in the root README.

The README's System Utilities index is hand-kept, so a new tool lands without a
bullet and a reader of the root README cannot find it. This test fails when a
top-level `.py` file or tool folder under `tools/system/` is not mentioned in
`README.md` (private `_` helpers and non-tool files are exempt).
"""

from __future__ import annotations

import unittest
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
SYSTEM = REPO_ROOT / "tools" / "system"


def _tool_names() -> list[str]:
    names = []
    for entry in sorted(SYSTEM.iterdir()):
        if entry.name.startswith(("_", ".")) or entry.name == "__pycache__":
            continue
        if entry.is_dir():
            names.append(entry.name)
        elif entry.suffix == ".py":
            names.append(entry.stem)
    return names


class ReadmeSystemToolsIndexed(unittest.TestCase):
    def test_every_system_tool_is_in_the_readme(self) -> None:
        readme = (REPO_ROOT / "README.md").read_text(encoding="utf-8")
        missing = [name for name in _tool_names() if name not in readme]
        self.assertEqual(missing, [], "tools/system entries missing from README.md: " + ", ".join(missing))


if __name__ == "__main__":
    unittest.main()
