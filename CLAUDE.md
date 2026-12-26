# Project Instructions

Canonical agent instructions for this repo; `AGENTS.md` points here.

## This repository

Personal automation monorepo on Windows + PowerShell: independent Python scripts and small tools across domains (`audio`, `video`, `image`, `google`, `notion`, `linkedin`, `system`, …).

## Streamlit

This repo's only Streamlit surface is `tools/linkedin/profiles_data_extractor/common/`. The conventions are owned by `project-scaffolding`'s `CLAUDE.md` § "Streamlit conventions" — read it before touching that code, and never fork a local copy (the copy formerly kept here had already gone stale on tabs-vs-multipage nav). Two that bite existing code here: never introduce new `use_container_width=True` (deprecated — migrate existing uses when you touch them), and never import `streamlit` from non-UI code.

## Verification (before declaring a task done)

One canonical entry point runs the whole sequence: `powershell -File scripts\verify-before-ship.ps1`. It runs, in order:

```powershell
& .\.venv\Scripts\python.exe -m compileall -q -x '\.venv' .
& .\.venv\Scripts\python.exe -m fleet_ratchets.structure_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.instruction_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.doc_refs_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.dead_code_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.static_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.docs_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.start_here_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.comment_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.conventions_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.request_budget_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.glossary_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.personal_data_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.port_host_ratchet
& .\.venv\Scripts\python.exe -m fleet_ratchets.clean_tree_ratchet
& .\.venv\Scripts\python.exe -m unittest discover -s tests/scripts -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/system/foldersearcher -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/system -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/google -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/notion/articles_sync -p "test*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/notion -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/system/wifi -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/audio -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/excel/accounting_stripe -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/linkedin/profiles_data_extractor/devtools -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/linkedin/profiles_data_extractor/common -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/linkedin/check_ip -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/linkedin/open_profiles -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/linkedin/genially_profiles_extractor -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/system/apple -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/system/quickdeck -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/image -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/unit/video -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/text -p "test_*.py"
& .\.venv\Scripts\python.exe -m unittest discover -s tests/smart_life -p "test_*.py"
& .\.venv\Scripts\python.exe -m pytest -q tests/unit/parking
```

All thirty-six must exit 0 / report `OK`. The gate's last stdout line is `GATE-RESULT: PASS` or `GATE-RESULT: FAIL`, also after an early terminating error, so a caller that must pipe it asserts on that line; a run without one is not a pass.

## Where code goes

[`docs/layout.md`](docs/layout.md) lists every top-level folder and subpackage and says where new code and tests go. Tests live under `tests/<domain>/`, mirroring the tool path, never beside the code.

## Gate ratchets

The verification run above is gated by vendored ratchet scripts, each configured in its `.fleet.toml` table; the rule, its exit codes and how to fix a hit are in `docs/<name>-ratchet.md`. Fix a finding instead of baselining it. `tests/scripts/` pins that every ratchet declared in `.fleet.toml` runs as a gate stage that fails on exit 3.

- `[static_ratchet]`: `docs/ratchets/code/static-ratchet.md`.
- `[comment_ratchet]`: `docs/ratchets/code/comment-ratchet.md`.
- `[docs_ratchet]`: `docs/ratchets/writing/docs-ratchet.md`. `[docs_ratchet].include` widens it to every `extra_roots` folder.
- `[start_here_ratchet]`: `docs/ratchets/writing/start-here-ratchet.md`. Keep the baseline empty; a change to install, run, ports, state or restarts updates `docs/start-here.md` or `docs/quick-reference.md` in the same PR.
- `[structure_ratchet]`: `docs/ratchets/code/structure-ratchet.md`. Shape `pipeline-cli` plus the `tools/` root; a file near 1,000 lines is split by stage into a module beside it, never recorded.
- `[instruction_ratchet]`: `docs/ratchets/writing/instruction-ratchet.md`.
- `[doc_refs_ratchet]`: `docs/ratchets/writing/doc-refs-ratchet.md`. Also reads the per-tool Markdown under `tools/`; `tests/scripts/test_tool_doc_venv_depth.py` pins the `..\..\.venv` chains in tool docs, which the ratchet cannot see inside a fenced block.
- `[dead_code_ratchet]`: `docs/ratchets/code/dead-code-ratchet.md`.
- `[conventions_ratchet]`: `docs/ratchets/code/conventions-ratchet.md`. Local: `no-window` means passing `no_window.NO_WINDOW`; `logging-not-print`, `secret-compare` and `git-wrapper` stay off (no `app/` or `src/` folder, no helper to route through).
- `[runtime_write_ratchet]`: `docs/ratchets/safety/runtime-write-ratchet.md`.
- `[request_budget_ratchet]`: `docs/ratchets/web/request-budget-ratchet.md`. This repo serves no HTTP, so only `unwatched-loop` applies; every loop the tools run is declared under `[[request_budget.loops]]`, and `scan-per-request` is off.
- `[personal_data_ratchet]`: `docs/ratchets/safety/personal-data-ratchet.md`. The baseline records existing hits and only shrinks.
- `[glossary_ratchet]`: `docs/ratchets/writing/glossary-ratchet.md`.
- `[port_host_ratchet]`: `docs/ratchets/machine/port-host-ratchet.md`.
- `[clean_tree_ratchet]`: `docs/ratchets/machine/clean-tree-ratchet.md`. The smoke is `scripts/start_smoke.py`, which renders the Streamlit hub on made-up data.
- `[security_ratchet]`: `docs/ratchets/safety/security-ratchet.md`. semgrep, pip-audit and gitleaks are isolated tools on `PATH`.
## Internal architecture

[`docs/architecture.mmd`](docs/architecture.mmd) is a hand-authored Mermaid diagram of this repo's internal structure — the domain folders, shared per-domain helpers (`tools/notion/utils.py`), and the external services each domain talks to. Update it in the same PR as any material structural change: a new domain folder, a shared helper added/moved, a script relocated. Not auto-generated, not covered by any test suite.

## Naming

Before naming anything, read the fleet glossary (`docs/fleet-glossary.md`) and this repo's `GLOSSARY.md`. The glossary ratchet (`fleet_ratchets.glossary_ratchet`) in the gate fails a new use of a word either lists under _Avoid_.
