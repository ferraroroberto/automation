"""The illustration sampler reads the local tables, and a run that got no data never reaches the wipe."""

import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[3] / "tools" / "notion"))

import local_tables  # noqa: E402
import sample_illustrations  # noqa: E402

A, B, C = (digit * 32 for digit in "abc")
CONFIG = {"concepts_db_id": "concepts", "visual_types_db_id": "types", "illustrations_db_id": "illustrations"}
TABLES = {
    "concepts": ({"concept": "title", "type": "multi_select"}, A, {"concept": "growth", "type": ["chart"]}),
    "types": ({"visualtype": "title", "concept": "relation", "illustrations": "relation"}, B,
              {"visualtype": "ladder", "concept": [A], "illustrations": [C]}),
    "illustrations": ({"illustration": "title", "theme": "multi_select", "Tags": "select"}, C,
                      {"illustration": "ladder - one step", "theme": None, "Tags": None}),
}


class FakeDatabase:
    def table(self, name):
        kinds, row_id, values = TABLES[name]
        row = {"id": row_id, "created_at": "2020-01-31T10:00:00.000Z", "edited_at": "2020-02-01T10:00:00.000Z",
               "values": values}
        return mock.Mock(describe=lambda: {"properties": [{"name": n, "type": k} for n, k in kinds.items()]},
                         rows=lambda **_: [row])


class SamplerTests(unittest.TestCase):
    def test_the_tables_join_into_one_sample_row(self) -> None:
        concepts, types, illustrations = sample_illustrations.read_maps(FakeDatabase(), CONFIG)
        ((type_id, visual_type),) = types.items()
        row = sample_illustrations._build_sample_row(type_id, visual_type, concepts, illustrations, Path("in"), Path("out"))
        self.assertEqual((row["concept_type"], row["concept"], row["visual_type"], row["topic"], row["created"]),
                         ("chart", "growth", "ladder", "one step", "2020-01-31T10:00:00.000Z"))

    def test_no_answer_stops_before_the_destination_is_wiped(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            config = Path(folder) / "config.json"
            config.write_text(json.dumps({**CONFIG, "source_folder": folder, "dest_folder": folder,
                                          "xls_output": str(Path(folder) / "x.xlsx")}), encoding="utf-8")
            with mock.patch.object(sys, "argv", ["sample_illustrations.py", "--config", str(config)]), \
                    mock.patch.object(local_tables, "ask", side_effect=local_tables.TableNotAvailable("no answer")), \
                    mock.patch.object(sample_illustrations, "wipe_contents") as wipe, self.assertLogs(level="ERROR"):
                self.assertEqual(sample_illustrations.main(), 1)
            wipe.assert_not_called()


if __name__ == "__main__":
    unittest.main()
