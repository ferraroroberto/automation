"""A `get_*` name promises a looked-up value, so a getter may not be a disguised constant.

The flagged shape takes arguments, reads none of them and returns only literals:
the signature says the answer depends on the input while the body cannot. Name
the value as a constant, with its reason, or do the lookup. A parameterless
getter, or one that reads any argument, is out of scope. Product code only, in
the files `comment_ratchet.in_scope()` counts; there is no baseline.
"""

from __future__ import annotations

import ast
import sys
import unittest
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
sys.path.append(str(REPO_ROOT / "scripts"))
sys.path.append(str(REPO_ROOT))

from fleet_ratchets import comment_ratchet  # noqa: E402


def constant_getters(source: str, filename: str = "<fixture>") -> list[tuple[int, str]]:
    """`(line, name)` of every getter in `source` that ignores its arguments."""
    hits: list[tuple[int, str]] = []
    for node in ast.walk(ast.parse(source, filename=filename)):
        if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            continue
        if not node.name.lstrip("_").startswith("get_"):
            continue
        args = node.args
        params = {a.arg for a in (*args.posonlyargs, *args.args, *args.kwonlyargs, args.vararg, args.kwarg) if a}
        params -= {"self", "cls"}
        body = [child for stmt in node.body for child in ast.walk(stmt)]
        used = {n.id for n in body if isinstance(n, ast.Name)}
        returned = [n.value for n in body if isinstance(n, ast.Return) and n.value is not None]
        if params and returned and not params & used and all(isinstance(v, ast.Constant) for v in returned):
            hits.append((node.lineno, node.name))
    return hits


class NoConstantGetter(unittest.TestCase):
    def test_flags_a_getter_that_ignores_its_argument(self) -> None:
        source = (
            "class A:\n"
            "    def get_block_size(self, path):\n"
            "        try:\n"
            "            if path_is_local():\n"
            "                return 512\n"
            "        except Exception:\n"
            "            pass\n"
            "        return 512\n"
        )
        self.assertEqual(constant_getters(source), [(2, "get_block_size")])

    def test_passes_a_lookup_and_a_parameterless_getter(self) -> None:
        source = (
            "def get_size(path):\n    return stat(path).st_size\n"
            "def get_flag(path):\n    if path:\n        return 1\n    return 0\n"
            "def get_default():\n    return 1\n"
        )
        self.assertEqual(constant_getters(source), [])

    def test_product_code_has_no_constant_getter(self) -> None:
        cfg, vendored = comment_ratchet.load_config(REPO_ROOT)
        if cfg is None:
            self.skipTest("comment_ratchet is not enabled in .fleet.toml")

        violations: list[str] = []
        scanned = 0
        for path in comment_ratchet.tracked_files(REPO_ROOT):
            if Path(path).suffix.lower() != ".py" or not comment_ratchet.in_scope(path, cfg, vendored):
                continue
            scanned += 1
            source = (REPO_ROOT / path).read_text(encoding="utf-8-sig")
            violations += [f"{path}:{line}  {name}" for line, name in constant_getters(source, path)]

        self.assertGreater(scanned, 0, "no product file was scanned, so nothing was checked")
        self.assertEqual(
            violations,
            [],
            "getter(s) ignore their arguments and return literals -- use a named "
            "constant with its reason, or do the lookup:\n" + "\n".join(violations),
        )


if __name__ == "__main__":
    unittest.main()
