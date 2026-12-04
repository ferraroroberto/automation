"""A plain export run writes to the machine-local runtime folder, never into the checkout."""

import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[3] / "tools" / "system" / "wifi"))

import wifi_passwords  # noqa: E402


class DefaultOutputTests(unittest.TestCase):
    def test_plain_run_saves_the_export_in_the_runtime_folder(self):
        rows = [{"ssid": "synthetic", "authentication": "", "encryption": "", "password": ""}]
        with tempfile.TemporaryDirectory() as tmp:
            runtime = Path(tmp) / "runtime"
            with mock.patch.dict(os.environ, {"AUTOMATION_RUNTIME_DIR": str(runtime)}), \
                    mock.patch.object(sys, "argv", ["wifi_passwords.py"]), \
                    mock.patch.object(wifi_passwords, "export_profiles"), \
                    mock.patch.object(wifi_passwords, "parse_profile_xmls", return_value=rows), \
                    mock.patch.object(wifi_passwords, "print_table"):
                wifi_passwords.main()
            saved = json.loads((runtime / "wifi_export.json").read_text(encoding="utf-8"))
        self.assertEqual(saved["networks"], rows)


if __name__ == "__main__":
    unittest.main()
