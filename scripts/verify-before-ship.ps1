# Pre-ship verification gate.
#
# Runs the pipeline documented in CLAUDE.md's "Verification" section as one
# pass/fail: byte-compile, the structure, instruction, doc refs, dead code, static, docs, start here, comment, conventions, design lint, request budget, runtime write, personal data, port host and clean tree ratchets, then the unittest suites inside the runtime write probe (--snapshot before, --probe after: any untracked or ignored file they leave under a code folder fails).
#
# Usage:
#   C:/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -File scripts/verify-before-ship.ps1
#   (never bare pwsh -- it's a 0-byte WindowsApps reparse stub on this machine that fails non-interactively)
#
# Exits non-zero on the first failure with the offending output left visible.
#
# The last stdout line is `GATE-RESULT: PASS` or `GATE-RESULT: FAIL` on every path that can still
# run code. Never pipe the gate when its exit code matters (a pipeline reports its last command's
# status, so `... | tail -40` turns a red run green); a caller that cannot avoid a pipe asserts on
# that line. A run with no such line is not a pass.

$ErrorActionPreference = "Stop"
$sw = [System.Diagnostics.Stopwatch]::StartNew()

# gate-verdict:begin
# The verdict is the last stdout line of every path that can still run code. A terminating error
# under the "Stop" preference above would otherwise print to stderr only and exit 1, leaving a
# piped caller an empty, apparently clean run, so the trap reports it on stdout first. Exit codes
# stay 0 (pass) and 1 (fail).
function Write-GateResult($verdict) {
    Write-Host "GATE-RESULT: $verdict"
}

function Complete-Gate([int]$Code) {
    Write-GateResult $(if ($Code -eq 0) { "PASS" } else { "FAIL" })
    exit $Code
}

trap {
    Write-Host ""
    Write-Host "[X] the gate aborted on an unhandled error:" -ForegroundColor Red
    Write-Host ("    {0}" -f $_.Exception.Message) -ForegroundColor Red
    Complete-Gate 1
}

function Fail($message) {
    Write-Host ""
    Write-Host "[X] $message" -ForegroundColor Red
    Write-Host ("Failed after {0:n1}s." -f $sw.Elapsed.TotalSeconds) -ForegroundColor Red
    Complete-Gate 1
}
# gate-verdict:end

$repoRoot = Split-Path -Parent $PSScriptRoot
$python = Join-Path $repoRoot ".venv\Scripts\python.exe"

if (-not (Test-Path $python)) {
    Fail ".venv missing -- create it and install requirements.txt first."
}

Push-Location $repoRoot

. (Join-Path $PSScriptRoot "box_lock_gate.ps1"); Enter-BoxLockGate
try {
    Write-Host "==> compileall (repo-wide, excluding .venv)..." -ForegroundColor Cyan
    & $python -m compileall -q -x '\.venv' .
    if ($LASTEXITCODE -ne 0) { Fail "byte-compile failed." }

    # Opt-in via .fleet.toml [structure_ratchet]. Exit 1 is a new or grown offender or a
    # root folder outside the declared shape; exit 3 is "not confirmed" (git unusable,
    # unparseable file, unknown shape). Both fail: 3 is never a pass.
    Write-Host "==> structure ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.structure_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "structure ratchet NOT CONFIRMED (exit 3) -- it could not measure the tree." }
    if ($LASTEXITCODE -ne 0) { Fail "structure ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [instruction_ratchet]. Exit 1 is a violation-cap hit count above
    # its baseline or an instruction file past its size cap; exit 3 is "not confirmed" (git
    # unusable, unreadable file). Both fail: 3 is never a pass.
    Write-Host "==> instruction ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.instruction_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "instruction ratchet NOT CONFIRMED (exit 3) -- it could not measure the instruction files." }
    if ($LASTEXITCODE -ne 0) { Fail "instruction ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [doc_refs_ratchet]. Exit 1 is a doc reference to a repo path, module
    # or relative link that does not exist and is not baselined; exit 3 is "not confirmed" (git
    # unusable, a non-UTF-8 doc, an unclosed fence). Both fail: 3 is never a pass.
    Write-Host "==> doc refs ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.doc_refs_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "doc refs ratchet NOT CONFIRMED (exit 3) -- it could not read the docs or the tree." }
    if ($LASTEXITCODE -ne 0) { Fail "doc refs ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [dead_code_ratchet]. Exit 1 is a function, class or method that
    # nothing references and the baseline does not record; exit 3 is "not confirmed" (git
    # unusable, a tracked .py file that does not parse). Both fail: 3 is never a pass.
    Write-Host "==> dead code ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.dead_code_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "dead code ratchet NOT CONFIRMED (exit 3) -- it could not read or parse the tracked Python." }
    if ($LASTEXITCODE -ne 0) { Fail "dead code ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [static_ratchet]. Exit 1 is a duplicated block, unused name or
    # curated ruff finding the baseline does not record; exit 3 is "not confirmed" (no npx,
    # ruff missing, a detector that did not run). Both fail: 3 is never a pass.
    Write-Host "==> static ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.static_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "static ratchet NOT CONFIRMED (exit 3) -- a detector (npx/jscpd or ruff) could not run." }
    if ($LASTEXITCODE -ne 0) { Fail "static ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [docs_ratchet]. Exit 1 is a README over its size budget or past its
    # baseline, or a file whose history-marker count rose; exit 3 is "not confirmed" (git unusable,
    # a non-UTF-8 doc, an unclosed fence or comment). Both fail: 3 is never a pass.
    Write-Host "==> docs ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.docs_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "docs ratchet NOT CONFIRMED (exit 3) -- it could not read the docs or the tree." }
    if ($LASTEXITCODE -ne 0) { Fail "docs ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [start_here_ratchet]. Exit 1 is a missing or hollow start-here or
    # quick-reference page, or a README that does not link the first, beyond the baseline; exit 3
    # is "not confirmed" (a page or the README unreadable). Both fail: 3 is never a pass.
    Write-Host "==> start here ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.start_here_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "start here ratchet NOT CONFIRMED (exit 3) -- it could not read a page or the README." }
    if ($LASTEXITCODE -ne 0) { Fail "start here ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [comment_ratchet]. Exit 1 is a file whose count of issue references in
    # comments rose above its baseline; exit 3 is "not confirmed" (git unusable, a file that could
    # not be scanned). Both fail: 3 is never a pass.
    Write-Host "==> comment ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.comment_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "comment ratchet NOT CONFIRMED (exit 3) -- it could not scan a source file or the tree." }
    if ($LASTEXITCODE -ne 0) { Fail "comment ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [conventions_ratchet]. Exit 1 is a file whose count for an enabled rule
    # (no-window, no-drive-path, subprocess-timeout) rose above its baseline; exit 3 is "not confirmed" (git unusable, a
    # tracked .py file that does not parse). Both fail: 3 is never a pass.
    Write-Host "==> conventions ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.conventions_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "conventions ratchet NOT CONFIRMED (exit 3) -- it could not read or parse the tracked Python." }
    if ($LASTEXITCODE -ne 0) { Fail "conventions ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [design_lint_ratchet]. Exit 1 is a new hard-coded colour or font beside the
    # Streamlit theme, above .ratchets/design-lint.json; exit 3 is "not confirmed". Both fail.
    Write-Host "==> design lint ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.design_lint_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "design lint ratchet NOT CONFIRMED (exit 3) -- it could not read the tree." }
    if ($LASTEXITCODE -ne 0) { Fail "design lint ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [request_budget_ratchet]. Exit 1 is a file whose count for a request-budget
    # rule (fixed-rate poll, poll floor, unwatched loop, default pool, ...) rose above its baseline; exit 3 is
    # "not confirmed" (git unusable, unreadable file, unparseable source). Both fail: 3 is never a pass.
    Write-Host "==> request budget ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.request_budget_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "request budget ratchet NOT CONFIRMED (exit 3) -- it could not read the source files or the tree." }
    if ($LASTEXITCODE -ne 0) { Fail "request budget ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [runtime_write_ratchet]. Exit 1 is a file whose count of write targets
    # resolving under a code folder rose above its baseline; exit 3 is "not confirmed" (a new target
    # it cannot resolve, git unusable, a tracked .py file that does not parse). Both fail.
    Write-Host "==> runtime write ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.runtime_write_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "runtime write ratchet NOT CONFIRMED (exit 3) -- see the unresolved targets above." }
    if ($LASTEXITCODE -ne 0) { Fail "runtime write ratchet failed (see findings above)." }

    Write-Host "==> glossary ratchet (no new use of an avoided word)..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.glossary_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "glossary ratchet NOT CONFIRMED (exit 3) -- it could not read a glossary, a file or the tree." }
    if ($LASTEXITCODE -ne 0) { Fail "glossary ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [personal_data_ratchet]. Exit 1 is a file whose count of personal-data
    # hits (local user path, email, handle, term-list word) rose above its baseline; exit 3 is "not
    # confirmed" (no term list on this machine, git unusable, a file it cannot read). Findings name
    # file, line and rule, never the matched text. Every non-zero exit fails.
    Write-Host "==> personal data ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.personal_data_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "personal data ratchet NOT CONFIRMED (exit 3) -- a rule is unknown (no term list) or the tree could not be read." }
    if ($LASTEXITCODE -ne 0) { Fail "personal data ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [security_ratchet]. Maintained scanners (ruff bandit codes, Semgrep,
    # pip-audit, gitleaks) keyed into one baseline: exit 1 is a new High finding, or a new finding in a touched
    # file; exit 3 is "not confirmed" (a listed scanner missing or silent). Both fail.
    Write-Host "==> security ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.security_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "security ratchet NOT CONFIRMED (exit 3) -- a listed scanner is not installed or did not answer." }
    if ($LASTEXITCODE -ne 0) { Fail "security ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [port_host_ratchet]: a new port or host literal in a script or code file.
    Write-Host "==> port host ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.port_host_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "port host ratchet NOT CONFIRMED (exit 3) -- it could not read the tree." }
    if ($LASTEXITCODE -ne 0) { Fail "port host ratchet failed (see findings above)." }

    # Opt-in via .fleet.toml [clean_tree_ratchet]: the start smoke must leave git status unchanged.
    Write-Host "==> clean tree ratchet..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.clean_tree_ratchet
    if ($LASTEXITCODE -eq 3) { Fail "clean tree ratchet NOT CONFIRMED (exit 3) -- the smoke did not run through." }
    if ($LASTEXITCODE -ne 0) { Fail "clean tree ratchet failed (see findings above)." }

    # Runtime write probe, first half: what already sits untracked or ignored under the code
    # folders, so the probe after the suites names only what they wrote.
    $runtimeSnapshot = Join-Path ([IO.Path]::GetTempPath()) "runtime-write-snapshot-$PID.json"
    Write-Host "==> runtime write probe (snapshot)..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.runtime_write_ratchet --snapshot $runtimeSnapshot
    if ($LASTEXITCODE -ne 0) { Fail "runtime write probe could not take its snapshot (exit $LASTEXITCODE)." }

    Write-Host "==> unittest (tests/scripts)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/scripts -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "gate wiring unittest suite failed." }

    Write-Host "==> unittest (tests/unit/system/foldersearcher)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/system/foldersearcher -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "foldersearcher unittest suite failed." }

    Write-Host "==> unittest (tests/unit/system)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/system -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "system unittest suites (config hygiene, outlook web mail, word to markdown) failed." }

    Write-Host "==> unittest (tests/unit/google)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/google -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "photos weekly album unittest suite failed." }

    Write-Host "==> unittest (tests/unit/notion/articles_sync)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/notion/articles_sync -p "test*.py"
    if ($LASTEXITCODE -ne 0) { Fail "notion articles sync unittest suite failed." }

    Write-Host "==> unittest (tests/unit/notion)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/notion -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "notion request timeout unittest suite failed." }

    Write-Host "==> unittest (tests/unit/system/wifi)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/system/wifi -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "wifi netsh decoding unittest suite failed." }

    Write-Host "==> unittest (tests/unit/audio)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/audio -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "audio unittest suite failed." }

    Write-Host "==> unittest (tests/excel/accounting_stripe)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/excel/accounting_stripe -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "accounting_stripe unittest suite failed." }

    Write-Host "==> unittest (tests/unit/linkedin devtools)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/linkedin/profiles_data_extractor/devtools -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "linkedin devtools unittest suite failed." }

    Write-Host "==> unittest (tests/unit/linkedin common)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/linkedin/profiles_data_extractor/common -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "linkedin common unittest suite failed." }

    Write-Host "==> unittest (tests/unit/linkedin open_profiles)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/linkedin/open_profiles -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "linkedin open_profiles unittest suite failed." }

    Write-Host "==> unittest (tests/unit/linkedin genially_profiles_extractor)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/linkedin/genially_profiles_extractor -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "linkedin genially_profiles_extractor unittest suite failed." }

    Write-Host "==> unittest (tests/unit/system/apple)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/system/apple -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "apple vcard unittest suite failed." }

    Write-Host "==> unittest (tests/unit/system/quickdeck)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/system/quickdeck -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "quickdeck unittest suite failed." }

    Write-Host "==> unittest (tests/unit/image)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/image -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "image unittest suite failed." }

    Write-Host "==> unittest (tests/unit/video)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/unit/video -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "gpu_recovery console decoding unittest suite failed." }

    Write-Host "==> unittest (tests/text)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/text -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "text redaction unittest suite failed." }

    Write-Host "==> unittest (tests/smart_life)..." -ForegroundColor Cyan
    & $python -m unittest discover -s tests/smart_life -p "test_*.py"
    if ($LASTEXITCODE -ne 0) { Fail "smart_life unittest suite failed." }

    Write-Host "==> pytest (tests/unit/parking)..." -ForegroundColor Cyan
    & $python -m pytest -q tests/unit/parking
    if ($LASTEXITCODE -ne 0) { Fail "parking pytest suite failed." }

    Write-Host "==> runtime write probe..." -ForegroundColor Cyan
    & $python -m fleet_ratchets.runtime_write_ratchet --probe $runtimeSnapshot
    if ($LASTEXITCODE -eq 3) { Fail "runtime write probe NOT CONFIRMED (exit 3) -- the snapshot could not be read." }
    if ($LASTEXITCODE -ne 0) { Fail "runtime write probe failed: the suites left a file under a code folder (see above)." }
}
finally {
    Pop-Location
}

$sw.Stop()
Write-Host ""
Write-Host ("[OK] Ready to ship -- all checks passed in {0:n1}s." -f $sw.Elapsed.TotalSeconds) -ForegroundColor Green
Complete-Gate 0
