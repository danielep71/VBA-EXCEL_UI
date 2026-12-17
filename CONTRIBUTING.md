<div align="center">

# 🤝 Contributing to VBA Excel UI

### Reviewable changes to a structured Windows Excel UI controller

[![Contributions](https://img.shields.io/badge/Contributions-Welcome-2ea44f?style=flat-square)](#ways-to-contribute)
[![Conduct](https://img.shields.io/badge/Conduct-Required-6f42c1?style=flat-square)](CODE_OF_CONDUCT.md)
[![Security](https://img.shields.io/badge/Security-Private_reporting-d73a49?style=flat-square)](SECURITY.md)
[![Workflow](https://img.shields.io/badge/Workflow-Source--first-0969da?style=flat-square)](#source-first-vba)
[![License](https://img.shields.io/badge/License-MIT-217346?style=flat-square)](LICENSE)

<br>

**Focused scope · Reviewable source · Reproducible evidence · Honest limitations**

<br>

[Start here](#start-here)
&nbsp;·&nbsp;
[Workflow](#development-workflow)
&nbsp;·&nbsp;
[VBA house style](docs/VBA_HOUSE_STYLE.md)
&nbsp;·&nbsp;
[Validation](#validation-and-evidence)
&nbsp;·&nbsp;
[Pull requests](#pull-requests)
&nbsp;·&nbsp;
[Governance](docs/GOVERNANCE.md)

</div>

---

Thank you for helping improve **VBA Excel UI**.

Contributions are welcome when they strengthen correctness, clarity,
maintainability, compatibility, documentation, tests, or reproducibility. The
standard is not simply that a change works once: another person must be able to
review it, reproduce the evidence, and understand its operational boundaries.

Participation is governed by the [Code of Conduct](CODE_OF_CONDUCT.md).
Report suspected vulnerabilities privately under [SECURITY.md](SECURITY.md);
never disclose sensitive details in a public issue or pull request.

---

<a id="start-here"></a>

## 🧭 Start here

Before opening work:

1. Read the README, this guide, the [VBA house style](docs/VBA_HOUSE_STYLE.md),
   [Governance](docs/GOVERNANCE.md), the [Code of Conduct](CODE_OF_CONDUCT.md),
   [Security Policy](SECURITY.md), and [CHANGELOG.md](CHANGELOG.md).
2. Search open and closed issues and pull requests for related work.
3. Open an issue before a non-trivial feature, public-API change, dependency,
   architectural change, compatibility break, or broad refactor. Use the issue
   forms; [Issue labels & automation](docs/ISSUE_LABELS.md) explains
   priorities, labels, milestones, and dependency status.
4. Agree the observable contract and validation approach before implementation.
5. Keep credentials, personal/client data, proprietary workbooks, and restricted
   reference material out of the repository.

Small documentation corrections and narrowly obvious fixes may go directly to a
focused pull request.

> [!IMPORTANT]
> UI restoration is an ownership problem. A stale snapshot or window handle must
> never be treated as authority to overwrite unrelated current Excel state.

---

<a id="ways-to-contribute"></a>

## 🌱 Ways to contribute

| Contribution | Good first action |
|---|---|
| 🐛 Reproducible defect | Open an issue with minimal inputs, expected behavior, observed behavior, and environment. |
| ✨ Feature or API change | Open an issue describing users, contract, alternatives, compatibility, and validation. |
| 🧪 Tests or reference evidence | Explain provenance, independence, precision, coverage, and expected failure detection. |
| 📖 Documentation | Identify the affected behavior and keep examples executable and current. |
| ⚙️ Repository/tooling | Explain developer impact, failure behavior, portability, and maintenance cost. |
| 🔐 Security concern | Follow [SECURITY.md](SECURITY.md); do not open a public report. |
| 💬 Usage question | Use the repository's supported discussion or issue channel without sensitive data. |

A proposal may be adapted, deferred, or declined when it is out of scope,
duplicates an existing capability, weakens a contract, or creates maintenance
cost disproportionate to its benefit.

---

## 📁 Repository model

This is a **source-first Excel UI library**. The Git diff, not an opaque workbook, is
the review artifact. [docs/REPOSITORY_STRUCTURE.md](docs/REPOSITORY_STRUCTURE.md)
describes each directory and file, and the one directory where binary files
may live.

---

<a id="development-workflow"></a>

## 🌿 Development workflow

1. Fork or clone the repository and start from the base branch described
   below.
2. Create a short, focused branch such as `fix/clear-description`,
   `feat/clear-description`, `docs/clear-description`,
   `test/clear-description`, or `chore/clear-description`.
3. Reproduce the existing behavior before changing it.
4. Define the intended contract, affected callers, compatibility impact, and
   evidence plan.
5. Make the smallest coherent source change; do not mix unrelated formatting,
   refactoring, generated files, or cleanup.
6. Compile and run the relevant static, regression, host, and manual checks.
7. Re-export changed VBA components and review the complete text/binary diff.
8. Update documentation and release notes required by the change.
9. Push the branch and open a pull request with evidence and limitations.

<a id="base-branch"></a>

### Base branch

Start from the open release branch `release/vX.Y.Z`, or from `main` while no
release branch is open. [docs/GOVERNANCE.md](docs/GOVERNANCE.md#base-branch)
states the full policy, including the fixes that go to `main` directly, and the
rulesets every pull request must satisfy.

### Commit discipline

Write imperative, specific subjects, normally in this form:

```text
fix: preserve caller-owned UI snapshots
feat: add an explicit window-targeting option
test: cover cleanup after initialization failure
docs: clarify supported Office environments
chore: harden repository validation
```

Keep commits reviewable. Reference the issue when one exists, as `Refs #N`
in a commit for a release branch; see [closing issues](#closing-issues). Do not
include secrets, private links, generated attribution boilerplate, or
unverifiable test claims in commit messages.

---

<a id="source-first-vba"></a>

## 📦 Source-first VBA

Exported source is authoritative.
[docs/VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md) holds the rules the source
must follow: line endings, exported-source rules, the formatter, the bounded
VBA analyzer, WinAPI error capture, the VBA syntax rules, public contracts and
compatibility, Excel
state ownership, and the project engineering contract. Read it before you
change a module.

### Disposable mutation controls

Create throwaway mutants and local control output only in the repository-root
`/.mutation-scratch/` directory (created locally on demand, never committed).
Do not place mutants beside `src/` or authoritative test fixtures. Do not add
broad `*.bas`, `*mutant*`, `*control*` or evidence-directory ignore rules.

Legacy root-only `MUTANT_*.bas`, `CONTROL_*.bas`, `commit-msg.txt`,
`msg-p2fix.txt` and `wiki/` are also ignored and excluded from source archives.
These narrow rules do not hide similarly named nested source or fixtures. Put
new mutation work in `/.mutation-scratch/` and new message files / Wiki clones
outside the repository. Inspect `git status --short` and stage explicit paths.
Ignore rules do not untrack a file that has already been committed.

The recorded v1.1.3 inventory accounts for ten variants (including the hanging
attempt and the insufficiently isolated generation control):

| Issue | Disposable artifact type | Purpose |
| --- | --- | --- |
| #43 | Four one-runner-at-a-time refusal mutants | Prove caller-owned snapshots survive each refusal |
| #43 | Cleanup-skipping mutant | Prove the success-path snapshot-release assertion detects leakage |
| #26 | Two quiet-scope variants | Detect the old entry-read behavior and missing ownership readback; no dedicated End-side mutation |
| #32 | Retained-Window generation-proof variant | Failed with the earlier distinct-handle seam, which is not a same-numeric-hWnd generation proof |
| #6 / #66 | Title-bar module with the v1.1.2 fallback condition restored | Negative control for captionless recovery; the first attempt hung. The bounded rerun below failed as intended on 2026-11-14, with Excel usable |
| #45 | Active-frame-pair comparison control | Prove disagreement fails at `.Disagreed.Refused` |

This inventories recorded types and purposes, not recoverable local filenames:
the historical throwaway files were not committed. For #32, the unchanged-hWnd
generation control has not been run on Excel: with the retained-Window check
removed, `TST_Case_TitleBarSameHwndGenerationReuse` must fail at `.Crossed`. Do
not count the distinct-handle result as that evidence. Preserve reviewed results
separately from disposable code.

#### Title-bar negative control (#6, #66)

This run is the evidence that
[#66](https://github.com/danielep71/VBA-EXCEL_UI/issues/66) still requires:
with the v1.1.2 captionless fallback condition restored,
`TST_Case_TitleBarShowRejectsCaptionlessBaseline` must fail, put the frame
back and let the pack report, and Excel must stay usable. I recorded this run
on 2026-11-14 at `22b74c7`, on Excel 16.0 build 20430, 64-bit: it produced exactly the result below, and Excel
stayed usable without a restart. Never commit the control; the tool below writes it only into
the ignored scratch folder.

1. Check out the commit under test with a clean `git status`, then write the
   control:

   ```powershell
   py -3 tools\make_titlebar_mutant.py
   ```

   This is the default `v112` variant; `--variant` selects the controls of the
   next section. It writes `.mutation-scratch\titlebar-6\M_EXCEL_UI_TITLEBAR.bas`, which
   differs from `src\M_EXCEL_UI_TITLEBAR.bas` only in the fallback condition of
   `UI_TrySetTitleBarVisibleForHwndWorker`: the two lines
   `If Not m_FrameStates(Slot).HasBaseline _` and
   `Or (RestoreBits And WS_CAPTION) <> WS_CAPTION Then` become
   `If RestoreBits = 0 Then`. It keeps the module's `Attribute VB_Name` and
   CRLF line endings, prints the line it changed and the SHA-256 of the source
   and of the control, and fails without writing anything when the condition
   is not found exactly once or the folder holds any other file. Record its
   output.
2. Build a new development workbook from the commit, then overlay the
   control. The synchronizer imports from `-SourceDir` only the modules it
   finds there, identified by `Attribute VB_Name`, so this replaces
   `M_EXCEL_UI_TITLEBAR` and nothing else. Confirm with `Y` when the listing
   names that one module:

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-EXCEL_UI-VBA.ps1 -WorkbookPath ".\.mutation-scratch\EXCEL_UI_TitleBar6.xlsm" -Mode Development -NewWorkbook
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-EXCEL_UI-VBA.ps1 -WorkbookPath ".\.mutation-scratch\EXCEL_UI_TitleBar6.xlsm" -SourceDir ".\.mutation-scratch\titlebar-6"
   ```

3. Save and close your work and quit every Excel instance. Start a dedicated
   instance, for example with `excel.exe /x`, and open only
   `EXCEL_UI_TitleBar6.xlsm`. No other workbook may be open in it.
4. Enable macros, run **Debug → Compile VBAProject**, and run
   `Test_EXCEL_UI_RunTitleBarOnly` from the Immediate window.

The expected result follows from the source, and the 2026-11-14 run matched it. The
round-trip, owned-bit and no-baseline cases pass, because the v1.1.2
condition still recovers an all-zero baseline. In
`TST_Case_TitleBarShowRejectsCaptionlessBaseline` the show worker keeps the
non-zero captionless baseline, finds nothing to write and reports that no
caption is visible, so:

- the case logs `TRACE` lines up to `show worker returned; assertions: enter`,
  then `restoration helper returned | owned bits read back=True`, then
  `@ FAIL | CaptionlessBaseline.ShowReportsSuccess | CaptionlessBaseline.ShowReportsSuccess expected=True actual=False`;
- `Test_EXCEL_UI_RunTitleBarOnly @ FAIL` follows with error `-2147216803`
  (`TEST_ERR_BASE + 1`, hex `8004125D`) and source
  `CaptionlessBaseline.ShowReportsSuccess`, and Excel shows that run-time
  error; choose **End**;
- the title bar is visible, because the case put the entry style back through
  the harness and read the owned bits back, and Excel responds normally.

Any other first failure means the control did not run as intended. A failure
at `TST_Case_TitleBarShowRejectsCaptionlessBaseline.Precondition` means
Windows did not keep the captionless frame on that host, so the case cannot
detect the defect there. A `TST_Case_TitleBarRoundTrip` or
`TST_Case_TitleBarShowRecoversWithoutBaseline` failure means the workbook
does not hold the control described above. Record the commit, the tool's
output, the Excel version, build and bitness, the Immediate window output
and whether Excel stayed usable without a restart, and attach them to #66.
Then close the workbook without saving, quit the instance and delete the
scratch files.

If Excel stops responding anyway, do not run the control again. VBA cleanup
cannot run once execution has stopped, so recover outside VBA and outside the
API under test:

1. Press **Ctrl+Break** once. If the VBE opens in break mode, record the
   highlighted line and the last `TRACE` line in the Immediate window.
2. End that Excel process alone in Task Manager, under **Details**. The
   title-bar style belongs to that process's windows and disappears with
   them, and no other workbook was open in it, so nothing else is lost.
3. Record the last `TRACE` line: it names the stage that did not return
   (style write, frame refresh, baseline reset, show worker or restoration).
   Report it on #66 with the commit and the tool's output.

Ending the process recovers the machine; it is not the bounded,
host-restoring result #66 asks for.

#### Complete-mask controls (#6)

`WS_CAPTION` is the composite `WS_BORDER Or WS_DLGFRAME`, and the title-bar
module tests the complete mask, `(style And WS_CAPTION) = WS_CAPTION`, in four
places: the visibility reader, the show fallback condition and the two show
readbacks. Four further controls put the any-bit test,
`(style And WS_CAPTION) <> 0`, back. They are built and run exactly like the
control above, with `--variant` naming the one to write, one at a time, each in
a new workbook. None has been run on Excel yet; the table records what the
source predicts and a Python model of the decisions confirms the prediction
(`tests/test_make_titlebar_mutant.py`).

| `--variant` | What it restores | First failing assertion on Excel |
| --- | --- | --- |
| `fallback` | `Or (RestoreBits And WS_CAPTION) = 0 Then` | `TST_Case_TitleBarShowRejectsPartialCaptionBaseline`: `BorderOnly.FireAndForget.CaptionVisible expected=True actual=False`. The no-op readback still sees the partial caption and the show reports `title-bar show completed without a visible caption`, so the frame stays partial. |
| `reader` | `IsVisible = ((StyleValue And WS_CAPTION) <> 0)` | `TST_Case_TitleBarVisibilityRequiresCompleteCaption`: `BorderOnly.ProductionReader expected=False actual=True` |
| `anybit` | all four any-bit tests | `TST_Case_TitleBarVisibilityRequiresCompleteCaption` at `BorderOnly.ProductionReader` (it runs first). With the reader repaired, the show case would fail at `BorderOnly.FireAndForget.CaptionVisible expected=True actual=False`, because the show reports success over the partial caption. |
| `readbacks` | the no-op and post-write readbacks only | None expected. With the fallback condition intact a show merges the full owned frame, so neither readback can see a partial caption. They are defence in depth, and the `fallback` row shows the no-op one working. |

`tools/make_titlebar_mutant.py` prints the SHA-256 of the source and of the
control; record it with the output of the pack. The assertion names above come
from `TST_RunCompleteCaptionShow`, which restores the entry style through the
harness on every exit, so each control that fails must fail with the title bar
visible and Excel usable. A first failure at `.Precondition` means Windows did
not keep the fixture on that host, so the case cannot detect the defect there;
at `.EntryPrecondition`, that the entry frame did not show a title bar.

---

<a id="validation-and-evidence"></a>

## 🧪 Validation and evidence

Validation must be proportional to risk and reproducible from the exact source
under review.

- Compile the complete VBA project.
- Run `Test_EXCEL_UI_RunReleaseCertification` for production changes.
- Exercise `UI_HideExcelUI` / `UI_ShowExcelUI` and capture / hide / reset flows.
- Treat any `INCOMPLETE`, skipped unit, failed unit, or cleanup failure as not passing.
- Run hosted static checks and record their result.
- Record exact commit, Excel/Windows/Office bitness, multi-window scope, verdict, skips, and cleanup.

Hosted CI can validate source and repository invariants but cannot certify VBA behavior inside Excel. Quote the real-host certification verdict in the pull request and state any environment not exercised.

### Required validation

For production code changes:

```text
Debug → Compile VBAProject
Test_EXCEL_UI_RunReleaseCertification
UI_HideExcelUI / UI_ShowExcelUI
capture / hide / reset
```

Certification is the gate. Quote its verdict line in the pull request:

```text
RESULT: PASS | COMPLETE | units=6 failed=0 skipped=0 cleanup=OK
```

A run reporting `INCOMPLETE`, any `skipped` count above zero, or
`cleanup=FAILED` is not a pass, whatever the assertions that did execute
reported. The unit counters and the case inventory are separate parts of the
verdict: the counters say how the dispatched units ended, and the inventory says
that every case in `tools/certification-manifest.json` started and recorded one
status. A `missing`, `duplicate`, `unexpected`, `noStart` or `noResult` line in
the report is `FAIL | INCOMPLETE` even when `failed=0`. The narrower runners
remain useful while iterating, but do not substitute for certification:
`Test_EXCEL_UI_RunAll`, `Test_EXCEL_UI_RunCore` and `Test_EXCEL_UI_RunTitleBarOnly`
record no case inventory, run neither the isolated nor the identity units, and
produce no machine-readable evidence. They still open and close temporary windows
and workbooks.

### Adding a regression case

A case that a release needs is a mandatory case, and it must reach the verdict:

1. Write the case as a `Public` or `Private` `Sub` named `TST_Case_<Name>` in the
   suite module that owns it. A case raises on its first failed assertion.
2. List it under its unit in `tools/certification-manifest.json`, in the order the
   run executes it. A case the release must never lose also goes in
   `required_cases`, with a note saying why.
3. Run it through the wrapper from the pack or runner that executes its unit:
   `TST_CertRunCase "TST_Case_<Name>", IncludeTitleBarTests`.
4. Add one `Case` to `TST_CertManifestCase` and one `Case` to
   `TST_CertDispatchCase` in `test/M_EXCEL_UI_TEST_CERTIFICATION.bas`, and raise
   `TEST_CERT_MANIFEST_VERSION` in the harness together with `manifest_version` in
   the manifest when the list of cases changes.

A write that a case makes through the public API and that a release depends on
belongs to the achieved-state unit instead: observe it with `TST_AchRunScenario`
in `test/M_EXCEL_UI_TEST_ACHIEVED.bas`, so that it is read back and recorded,
and list its element and scope under `achieved_state` in the manifest. The gate
fails when the VBA no longer names a listed element or scope, and the evidence
validator fails a document that lacks one.

A case that is deliberately not mandatory goes under `focused_cases` with its
reason, and a new public `Test_EXCEL_UI_Run*` runner under `interactive_runners`.
The gate (`certification manifest`) fails on a case that is listed in one place
and missing from another, dispatched twice, run outside the wrapper, or not
classified at all.

For every change, run the static checks before you push:

```text
python3 tools/verify.py --ci
```

It runs every static check in one declared order, including the gate
(`tools/check_repo.py`), the house-style check of the VBA modules, the
generated documentation tables, the unit tests, Ruff and `mypy --strict`. Every check runs even after one fails. The
command prints one result line per check and a final `RESULT` line: `PASS`,
`FAIL`, or `INCOMPLETE` when a check was skipped. `--list` prints the checks and
their commands, and `--only` and `--skip` take check names. Without `--ci`, a
check whose tool is missing (Node.js, Ruff or mypy) is reported as `SKIPPED`,
which is not a pass; with `--ci` it fails. Fix formatting drift with
`python3 tools/reformat.py --write src/*.bas test/*.bas demo/*.bas`, then
re-import the affected modules into the VBE. The layout it writes is the house
style, defined in
[docs/VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md#house-style-210). What no
rewrite can settle, such as a header field or a `Case Else`, fails the
*house-style rules* check until you write it.

The gate's *VBA syntax* check catches mistakes that Excel would otherwise
report only when it compiles the project on a Windows host: an unbalanced
parenthesis, an `If`, `Select Case`, `With`, `For`, `Do` or `While` block that
does not close, a statement of more than 24 line continuations, a procedure
whose active code reaches 64 KB (comments and inactive branches do not count, so
this is a conservative proxy of the compiled size, not the compiled size), a
`LongPtr` expression assigned to a `Long` variable, and a bare variable passed
`ByRef` to a parameter of another type. It reads every module of
every configuration of `tools/vba-projects.json`, in each compilation. Run
`python3 tools/vba_syntax.py` to see its findings and what it read, and
[docs/VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md#vba-syntax-rules-203) for each
rule. It does not replace `Debug → Compile VBAProject`.

Two checks hold the documentation to the repository:

- **Generated tables.** The module tables of `INSTALLATION.md` sit between
  `<!-- generated:modules:<configuration> -->` and
  `<!-- /generated:modules:<configuration> -->` marker lines and are written
  from `tools/vba-projects.json`: the configuration's modules in import order,
  with the descriptions in its `module_descriptions`. Edit the manifest, not
  the table, then run `python3 tools/render_docs.py --write`.
  `python3 tools/render_docs.py --check` prints a diff and fails when a table
  differs from the manifest; `tools/verify.py` runs it as `render-docs`.
- **Documented commands.** The gate's *documented commands* check reads every
  tracked Markdown file except `CHANGELOG.md` for invocations of
  `tools/*.py`, `tools/*.ps1` and `tools/*.cmd` in fenced and inline code.
  The tool must be tracked; each `--option` given to a Python tool must be one
  its parser accepts; and each `-Parameter` given to a PowerShell script,
  directly or through a `.cmd` launcher that passes its arguments on, must be
  declared in the script's `param()` block, in any letter case. Python options
  are read from the tool's source, never by running it: the option strings of
  its `add_argument` calls, or, for a tool that reads `sys.argv` itself, the
  option strings it compares the arguments with. Values and placeholders such
  as `<sha>` are not checked. When you rename a tool, an option or a
  parameter, update the documentation in the same change.

CI runs the same command on every pull request, whatever its base, and writes
its table of results to the job summary. A pull request stacked on another
task branch is therefore checked before it is retargeted. Pushes run it only on
`main`, `release/**` and `v*` tags: a push to a task branch starts no run,
because its pull request already runs the check. It cannot execute VBA — a hosted runner has no Excel — so
certification remains a manual step on a real host, and the two are
complementary rather than alternatives.

On Windows, the workbook tools shorten that step:

- `tools\Sync-EXCEL_UI-VBA.cmd` imports the modules of a configuration from
  `tools/vba-projects.json` into a workbook ([docs/WORKBOOK_SYNC.md](docs/WORKBOOK_SYNC.md));
- `tools\Export-EXCEL_UI-VBA.ps1` and `tools/compare_vba_export.py` check that a
  workbook holds exactly the VBA of a commit;
- `tools\Certify-EXCEL_UI.cmd` builds, compiles and certifies a development
  workbook from the checked-out commit and writes an evidence folder that
  `tools/check_excel_evidence.py` validates
  ([docs/EXCEL_CERTIFICATION.md](docs/EXCEL_CERTIFICATION.md));
- `tools\Check-EXCEL_UI.cmd` runs that certification, then the
  `Test_EXCEL_UI_Run*` runners, the demo cleanup harness and the demo build
  and title-bar checks, and writes one bundle with a log per runner and check
  and a `summary.txt` to quote in the pull request
  ([docs/EXCEL_CHECKS.md](docs/EXCEL_CHECKS.md)). It runs with `-Unattended`,
  so it needs no key press and no click: that switch sets
  `msoAutomationSecurityLow` on the Excel instances the scripts start and on
  no other, never writes the Trust Center, the registry or a Trusted Location,
  and fails a step that waits too long instead of asking
  ([Running unattended](docs/EXCEL_CHECKS.md#-running-unattended)). Add
  `-Unattended` to `tools\Certify-EXCEL_UI.cmd` for the same on certification;
  without it, certification asks you to click **Enable Content**.

The required job also runs `tools/check_vba_calls.py`, which resolves calls
across the modules of each configuration
([docs/VBA_CALL_CHECKER.md](docs/VBA_CALL_CHECKER.md)). It is advisory: its
result appears in the job summary and never blocks a merge, because compiling
in Excel remains the authoritative check.

The Python tools under `tools/` need **Python 3.11 or later**, and the static
gate needs only the standard library. The issue-form check
(`python3 tools/check_issues.py --check-config`) and its tests in
`tests/test_check_issues.py` also need Node.js, because they run
`.github/scripts/labels-sync.mjs`; CI provides it. The required check runs
`tools/verify.py` on an exact Python 3.12 release; a second, non-required job
runs it on Python 3.11, without Ruff and mypy, so that a change needing a newer
interpreter is reported before it reaches your machine.

Other workflows run alongside the gate and are not required checks:

- **CodeQL** analyses the Python tooling, the label scripts and the workflows
  with the `security-extended` queries. On a pull request it runs read-only and uploads
  nothing.
- **Workflow lint** runs a checksum-verified actionlint release on every
  workflow, after proving that it rejects `.github/actionlint/invalid-workflow.yml`.
- **Ruleset drift** compares the live rulesets with `.github/rulesets/`, and
  the repository settings it can read with `.github/repository-settings.json`.
- **OpenSSF Scorecard** scores the supply-chain posture of `main` and
  publishes the findings to code scanning. It runs from `main` only: weekly, on
  every push to `main`, when branch protection changes and on demand, and only
  while the repository is public. It does not run until the v1.1.3 release
  merge brings it to `main`.
- **Release** runs when a `v*` tag is pushed: it verifies the tag with
  `tools/release.py`, builds the source archives and `SHA256SUMS`, and
  publishes the GitHub Release, as [RELEASING.md](RELEASING.md#automation)
  describes. Run by hand, it verifies an existing tag and publishes nothing.
- **External links** checks the public URLs in the tracked Markdown weekly and
  on demand.
- **Wiki badges** checks the Wiki against `VERSION`.
- **Sync issue labels**, **Detect issue-label drift**, **Issue triage** and
  **Keep milestones issue-only** manage issues and labels, as
  [docs/ISSUE_LABELS.md](docs/ISSUE_LABELS.md) describes.

Record only environments actually tested.

### Testing the gate itself

The static gate is tested like any other code. `tests/` holds unittest modules
that copy this repository into a temporary Git repository, plant one defect,
and run one check against it:

```text
python3 tools/run_tests.py
```

`tools/run_tests.py` runs the same tests as `python3 -m unittest discover -s tests`,
one test class per worker process, and lists the slowest classes; `--jobs 1`
runs them in one process. `tools/verify.py` uses it. To run one module, use
`python3 -m unittest discover -s tests -p test_release.py`.

Every entry in `CHECKS` in `tools/check_repo.py` has a passing fixture (the
current tree) and at least one failing fixture (a named defect).
`tests/test_coverage.py` fails when a check has no test in either direction, so
a new check needs a `GateTestCase` subclass in `tests/test_gate_checks.py`
before it can merge. Like the gate, the tests use only the standard library,
except that `tests/test_check_issues.py` also needs Node.js, and
`tests/test_certify_script.py`, most of `tests/test_check_script.py` and most
of `tests/test_sync_script.py` need PowerShell 7 (`pwsh`); those tests are skipped where `pwsh` is not installed.
`tools/check_repo.py`, `tools/reformat.py`, `tools/vba_api.py` and
`tools/wiki_badges.py` run their self-tests with `--selftest`; the Node.js
label scripts under `.github/scripts/` use `--self-test`. `test/` is a
different directory: it holds the VBA regression suite.

The Python code under `tools/` and `tests/` must also be clean under Ruff and
`mypy --strict`, both configured in `pyproject.toml` against Python 3.11, the
oldest interpreter I support for the gate. CI installs both from
`tools/requirements-quality-ci.txt`, where every wheel is hash-locked, and
`tools/verify.py` runs them on `tools/` and `tests/`. To run them locally,
install them into a virtual environment the same way:

```text
python3 -m pip install --require-hashes --only-binary=:all: -r tools/requirements-quality-ci.txt
python3 tools/verify.py --only ruff,mypy
```

A finding is fixed in the code, not silenced, unless the fix would change what
a check accepts or rejects. The few complexity exemptions carry their reason
beside them.

### Demo cleanup checks (#71)

The demo cleanup and fast-mode contracts are stated in
[docs/VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md#demo-cleanup-contract-71).
When you change the demo cleanup paths, use disposable worksheets and a
bounded host harness to test ordinary failure, missing/wrong password,
reprotection and selection failure, and read back every captured option at the
exact tested commit. When you change fast mode, fail each entry and
restoration write in turn and read back the Application settings. When you
change the check-box helpers, read and write real Forms and ActiveX controls.
When you change the template's validation, check that an invalid request
leaves an existing sheet and the sheet count unchanged. When you change how
the reset or the template handles page breaks, check that a reset removes
manual breaks and that the template neither removes them nor writes
`DisplayPageBreaks` when the indicators are hidden.

`demo/M_DEMO_CLEANUP_TESTS.bas` is that harness. Build a new demo workbook
from the commit under test:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-EXCEL_UI-VBA.ps1 -WorkbookPath "C:\work\EXCEL_UI_Demo.xlsm" -Mode Demo -NewWorkbook
```

Open it, run **Debug → Compile VBAProject**, and run
`Demo_Test_RunCleanupChecks` from the Immediate window or the Macros dialog, or
let `tools\Check-EXCEL_UI.cmd` build the workbook and run it for you
([docs/EXCEL_CHECKS.md](docs/EXCEL_CHECKS.md)). It
creates a temporary workbook, runs forty-nine scenarios on sheets of its own,
closes the workbook without saving and prints one `PASS`, `FAIL` or `SKIP` line
per scenario, then a summary line that starts with `DEMO CLEANUP CHECKS: PASS`,
`DEMO CLEANUP CHECKS: INCOMPLETE` or `DEMO CLEANUP CHECKS: FAIL`. The line
counts the scenarios run, failed and skipped, and names every skipped one. A
failed run, and a run that skipped a scenario without failing any, also raise an
error after cleanup: a skip is not a pass. An
operation error after a successful unprotect, a failed Protect and a failed
`EnableSelection` restoration have no worksheet cause that can be produced on
demand, and neither has a failed fast-mode or `DisplayFormulaBar` write or a
failed rename of a new sheet, so the harness injects them through the one-shot `DEMO_InternalCleanupProbe*` seams
of `M_DEMO_BUILDER`. Those seams stay inert unless the harness arms them.

The fast-mode scenarios change Application settings. The harness records
`ScreenUpdating`, `EnableEvents`, `DisplayAlerts`, `Calculation`, `Cursor` and
`DisplayFormulaBar` before the first scenario and writes them back on every
exit; a failed write-back fails the run. Each fast-mode scenario starts from
screen updating, events and alerts on, the north-west arrow cursor and the
session's calculation mode, or automatic calculation when the session is
manual, which recalculates the open workbooks. Scenario S15 prints an `INFO`
line with the entry, fast-mode and exit values. Scenarios S32-S34 add ActiveX
controls to the temporary workbook, so they fail when ActiveX controls are
disabled in the Trust Center. Scenarios S45-S48 set manual page breaks or show
the page-break indicators on their own sheets, so Excel consults the default
printer driver for those sheets. When the driver cannot lay a sheet out, Excel
raises error 1004 while the scenario arranges it. The scenario then prints
`SKIP <name>: the default printer driver could not lay out the sheet (<error>)`
and stops, the summary line is `INCOMPLETE` and `Demo_Test_RunLogged` returns
`RESULT: INCOMPLETE`. Only that error, raised by the statements that arrange the
sheet, is a skip
([#199](https://github.com/danielep71/VBA-EXCEL_UI/issues/199)): an error from
`DEMO_Sheet_Reset`, `DEMO_Sheet_BuildTemplate` or any other statement is still a
failure. To check the scenarios themselves, run with a default printer whose
driver can lay out pages, such as Microsoft Print to PDF. Scenario S49 injects
a 1004 error where S45 arranges, and an error of another number, and checks the
first is one skip and the second one failure, so the skip path runs on any
host; it leaves the totals of the run as they were. Record the commit, Excel
build and bitness with the Immediate window output.

### Evidence principles

- Test the behavior, not only the implementation path.
- Add a permanent regression for every corrected defect.
- Include ordinary, boundary, invalid-input, error, and cleanup paths.
- Use an independent source for expected numerical results.
- State skips and unavailable environments explicitly; a skipped check is not a
  pass.
- Do not claim compatibility, accuracy, performance, or certification beyond
  what was actually observed.
- Treat cleanup failures and incomplete runs as failures.
- Never generate expected values with the implementation under test.

### Suggested evidence block

```text
Source
------
Commit / tag:
Files or components changed:

Environment
-----------
Excel:
Office bitness:
Operating system:
Locale / date system:
Deployment or host:

Checks
------
Compile:
Static checks:
Focused tests:
Full regression:
Manual / UI / platform checks:
Cleanup:

Evidence
--------
Independent reference and version:
Inputs / workload:
Tolerance or acceptance rule:
Expected:
Observed:
Worst discrepancy / dispersion:

Limitations
-----------
Skipped or unverified:
Follow-up:
```

Remove non-applicable fields, but do not omit a material limitation.

---

### Three SHAs, three different claims

A release involves three commits, and evidence attached to one of them says
nothing about the others. Naming which is meant is not pedantry: the v1.1.1 and
v1.1.2 tags were published from commits carrying no automated evidence at all,
and the only way to notice that is to keep the three apart.

| SHA | What it is | What evidence on it proves |
|---|---|---|
| **PR head** | The last commit on `release/v1.1.3` before merge | The reviewed tree passed the static gate and the bot reviewed *this* tree. It does not prove anything about `main`. |
| **Merge SHA** | The merge commit created on `main` | `main` contains the reviewed tree. The merge itself is a new commit whose tree can differ from the PR head if anything was resolved during merge. |
| **Tag SHA** | What `v1.1.3` points at | The artefact people install from. It should equal the merge SHA, and until the tag trigger existed nothing checked that it had ever been built. |

Each has a distinct owner. The static gate runs on the PR head and, since the
`v*` trigger, on the tag SHA as well. Binding a certification run to a specific
tree and its hashes belongs to
[#46](https://github.com/danielep71/VBA-EXCEL_UI/issues/46). Proving the tag was
created from the reviewed merge commit belongs to `tools/release_readiness.py`
with `--tag-candidate`
([#49](https://github.com/danielep71/VBA-EXCEL_UI/issues/49),
[release readiness](RELEASING.md#release-readiness)). Do not present
evidence gathered on one as evidence for another; a green check on the PR head
is not a certified tag.


## 📖 Documentation and release notes

Installation or packaging changes must keep [INSTALLATION.md](INSTALLATION.md) current. Release preparation must follow [RELEASING.md](RELEASING.md).

Update the README, API and architecture material, recovery instructions, demo guidance, and the `[Unreleased]` section of `CHANGELOG.md` when behavior changes.

Documentation must say:

- what users can rely on;
- inputs, outputs, defaults, side effects, and failure behavior;
- supported and untested environments;
- installation or migration steps;
- numerical or platform assumptions; and
- any known limitation introduced or exposed by the change.

Do not edit a released version or tag merely to describe unreleased work. Release
numbers, artifacts, hashes, and dates belong to the repository's release
workflow.

### External links

The static gate checks links inside the repository on every pull request. The
**External links** workflow checks every external link in the tracked Markdown
files each Monday, and on demand, with `tools/check_external_links.py`. It is not
a required check: another host can be down for reasons unrelated to your change.
A `404` or `410`, or a link that still fails after retries, fails the run; `401`,
`403` and `429` are reported as unverified. To run it locally:

```text
python3 tools/check_external_links.py
```

Add a prefix to `tools/external_link_exclusions.txt` only for a host that
refuses automated requests, with a comment saying why.

---

### The wiki and the VERSION file

The root `VERSION` file is the single release number this repository states.
Module headers and the wiki track badges both derive from it, and it moves once
per release rather than in several places independently.

The wiki is a separate Git-backed repository with no Actions surface of its own,
so it cannot check itself. `.github/workflows/wiki-badges.yml` clones it
read-only and runs `tools/wiki_badges.py`, which asserts that every content page
carries a `wiki_tracks-vX.Y.Z` badge, that every badge agrees, and that they
agree with `VERSION`. Reserved navigation pages — `_Sidebar.md` and friends —
are exempt by an explicit list rather than by a leading-underscore pattern,
which would silently exempt any future page named that way.

Two things about that arrangement are deliberate. The expected version comes
from this repository and not from the wiki, because deriving it from the first
page read would make the check circular: fourteen pages agreeing on a stale
release would pass. The workflow declares scheduled and push triggers because a Wiki edit does
not touch this repository. Scheduled runs use the workflow as it is on the
default branch, `main`. Do not treat a declared trigger
or the historical badge run as a fresh Wiki check. Before release readiness,
`tools/release_readiness.py` runs the badge check bound to the final repository
head and the recorded final Wiki SHA (#53, #49).

`tools/check_repo.py` never touches the network. It runs the badge rules against
their own fixtures so the policy cannot rot, and leaves the clone to the
workflow.

Every run records what it inspected: the expected track, the wiki commit it read,
and an ordered inventory naming each page and the badge it carried. A passing run
that records nothing cannot be tied to anything later, and a wiki of fourteen
agreeing pages would be indistinguishable from a wiki of one.

The revision is read from an ordinary clone and from a linked Git worktree,
whose `.git` is a file rather than a directory. A copy with no Git metadata
still gets a badge verdict, but its revision reads `(not a Git working copy)`.
The workflow runs the check with `--require-revision`, which turns that case
into a failure: a result that cannot name the wiki commit it read is not
release evidence.

#### What the badge means, and when the two legitimately disagree

`wiki_tracks-v1.1.3` means *this page was written against the v1.1.3 contract*.
It does not mean the tag exists. The badge is a release-candidate claim, and it
has to be, because the wiki is reviewed before the tag is cut rather than after
— a badge that could only be written post-tag would make the gate impossible to
satisfy at the moment it matters.

That produces one deliberate window per release, before the release freeze:

1. Review the governed Wiki pages against the candidate contract, update every
   badge to `wiki_tracks-v1.1.3`, and record the Wiki SHA first, as required by
   [#53](https://github.com/danielep71/VBA-EXCEL_UI/issues/53).
2. Update root `VERSION` and the reviewed module headers together under
   [#36](https://github.com/danielep71/VBA-EXCEL_UI/issues/36).
3. Treat the interval between these separate repository updates as transitional;
   no release evidence is valid during that interval.
4. Run the badge check against the settled repository and recorded Wiki SHAs.
   Require a passing result before the exact-head freeze.

Order matters. Wiki edits do not touch this repository, so re-badging cannot
invalidate a frozen tree — but bumping `VERSION` can, because it is a tracked
file. Bump `VERSION` and re-badge the wiki *before* the release freeze, never
during it.

The currently configured required status check does not include the Wiki job.
`tools/release_readiness.py` therefore reads the Wiki clone itself: a missing
clone, a failed badge rule, a clone at another commit than the recorded final
Wiki SHA, uncommitted Wiki changes or an unreadable Wiki revision each make the
release pull request NOT READY. A historical passing run does not satisfy it.

### Markdown is edited as text

Never edit a Markdown file in a WYSIWYG editor. One escapes every character it
believes is markup, and the result is a document that renders as literal
backslashes: `## 1\. Executive assessment`, `M\_EXCEL\_UI`, `\---` where a
horizontal rule was meant. Both independent review archives arrived that way and
carried 669 escapes between them for two releases before anyone noticed.

`tools/check_repo.py` now fails on escaped Markdown punctuation in any tracked
document. The check is fence-aware and deliberately ignores fenced blocks and
inline code spans, because a backslash there is data — a Windows path, a regular
expression — and flagging it would make the gate wrong about correct documents.
An editor that escapes a fence escapes the prose around it too, so the rule
detects the editor rather than every symptom.


## 🔐 Security, privacy, and provenance

- Follow [SECURITY.md](SECURITY.md) for vulnerability reports.
- Use synthetic, anonymized, or explicitly redistributable examples and data.
- Remove names, email addresses, account identifiers, workbook properties,
  document metadata, credentials, tokens, private URLs, and machine-specific
  paths.
- Verify the license and redistribution rights of copied code, formulas,
  reference tables, images, and generated material.
- Cite material algorithms and external reference data precisely enough for a
  reviewer to verify them.
- You remain responsible for the correctness, licensing, security, and
  reviewability of tool-assisted contributions.

---

### Independent reviews are internal

From v1.1.3 onward this repository does not carry independent review documents.
They are internal working material: they drive the issue set, and the issue set
is the public record. `check_repo.py` denies any path matching
`*INDEPENDENT_CODE_REVIEW*`, in the Git index and in the working tree both — the
index catches the file after a commit, the working tree before one, which is the
only moment the mistake is cheap to undo.

The pattern covers the whole family rather than the documents withdrawn in
v1.1.3, because naming individual files would readmit the next review by the
simple fact of it having a new name.

This is a rule about what the project carries forward, not a claim that the
withdrawn documents were never public. The v1.1.0 and v1.1.1 archives shipped in
the `v1.1.1` and `v1.1.2` tags and remain reachable there and in this branch's
history. Rewriting that would invalidate published tag SHAs, including the exact
tree hashes the reviews themselves cite as what they reviewed.

Cite a finding by its identifier — `ICR-UI-*` for the v1.1.0 review,
`ICR-UI-111-*` for v1.1.1, `ICR-UI-112-*` for v1.1.2. Never quote or attach the
document. Issue bodies must be self-contained, because from v1.1.3 the
identifier is the only public handle a reader has. Those identifiers resolve
against the review finding crosswalk in `CHANGELOG.md` (under
`[1.1.3]`, tracked in
[#48](https://github.com/danielep71/VBA-EXCEL_UI/issues/48)). When you cite an
identifier that is not in the table yet, add its row in the same pull request:
`check_repo.py` fails on a cited identifier without exactly one row. When an
issue in the table changes state, update its rows in the same pull request.
Start each disposition with the issue's state (*Open*, *Reopened*, *Closed* or
*Not planned*), and give a renumbered v1.1.1 row the same issue and state as
the v1.1.2 row it points at; the gate checks both. It cannot read the live
issue, so keeping the state word true is up to you.

<a id="pull-requests"></a>

## 🚀 Pull requests

A pull request should answer:

```text
What problem does this solve?
What observable contract changes?
What remains compatible?
How was it validated from this exact source?
What evidence is independent?
What remains unverified?
```

### Checklist

```text
[ ] Scope is focused and the related issue is linked
[ ] Public API, compatibility, and release impact are assessed
[ ] Exported VBA source and required binary companions are synchronized
[ ] Relevant compile, static, regression, and manual checks are recorded
[ ] Numerical/performance evidence is independent and reproducible where relevant
[ ] Error, boundary, recovery, and cleanup paths are covered
[ ] Caller-owned Excel state and platform/bitness concerns are addressed
[ ] README, contracts, examples, and release notes are updated
[ ] No confidential, restricted, generated, or accidental binary content is added
[ ] Unverified environments and skipped checks are stated plainly
[ ] Final diff contains no unrelated formatting or local artifacts
```

Reviews may request changes to scope, tests, contracts, compatibility,
documentation, or evidence. Discussion must remain technical and respectful
under the [Code of Conduct](CODE_OF_CONDUCT.md). The rulesets a pull request
must satisfy before it merges, including resolved review threads, are in
[docs/GOVERNANCE.md](docs/GOVERNANCE.md#rulesets).

<a id="closing-issues"></a>

### Closing issues

GitHub closes an issue from a closing keyword — `close`, `fix` or `resolve` in
any of their forms, followed by an issue reference — only when the pull request
or the commit reaches the default branch, `main`.

| Base branch | Cite the issue as | How the issue closes |
|---|---|---|
| `release/vX.Y.Z` | `Refs #N`, in the description and in every commit | I close it by hand after the merge, with a *Resolution* section, once its acceptance criteria are met; for a VBA change, after the Excel check |
| `main` | `Closes #N` when the pull request meets every acceptance criterion, otherwise `Refs #N` | GitHub closes it at the merge |

A closing keyword in a pull request into a release branch closes nothing at the
merge. In the description it is ignored. In a commit message it is not inert:
when the release merges into `main`, the keyword in the commit closes the issue
then, whether or not the work it describes is complete. The *Closing keywords* workflow
(`.github/workflows/closing-keywords.yml`, running `tools/closing_keywords.py`)
reads the description and the commit messages of every pull request into
`release/**` and adds a warning for each closing reference. It does not block
the merge. Reword the description, or the commit before it is merged, with
`Refs #N`.

<a id="pull-request-reference"></a>

### Pull request reference

The pull request template asks for the classification and the affected
surface in one line each. Choose from these lists.

#### Change classification

- Defect correction
- Backward-compatible capability
- Breaking API, behavior, deployment, or migration change
- Internal refactor with no intended supported-behavior change
- Test, fixture, reference-data, or validation change
- Performance change
- Security or trust-boundary hardening
- Documentation-only change
- Repository tooling, workflow, or governance change
- Packaging or release preparation
- Excel-state ownership or recovery change
- Window identity, title-bar, Ribbon, or WinAPI change
- Snapshot, diagnostic, or structured-result change

#### Affected surface

- Public `UI_*` facade
- Runtime and application-level UI state
- Snapshot capture and restoration
- Title-bar and native-window integration
- Multi-window targeting and identity
- Diagnostics and recovery
- No runtime or supported surface — documentation/repository-only

<a id="documentation-and-release-hygiene"></a>

### Documentation and release hygiene

Before you request review, check each document your change can affect:

- `README.md` reflects supported behavior and examples.
- `INSTALLATION.md` reflects paths, dependencies, import order, validation, upgrades, and removal.
- `CONTRIBUTING.md` reflects development and evidence requirements.
- `docs/VBA_HOUSE_STYLE.md` reflects the rules for source.
- `docs/GOVERNANCE.md` reflects branch, ruleset, settings and dependency-update rules.
- `docs/REPOSITORY_STRUCTURE.md` reflects added, moved, or removed files and directories.
- `CHANGELOG.md` records material change under `[Unreleased]`.
- `SECURITY.md` reflects supported versions or trust boundaries.
- `RELEASING.md` reflects certification, package, provenance, or recovery changes.
- Source headers, API references, demos, Wiki pages, and counts remain synchronized.
- Version markers remain unchanged unless this is the deliberate release-stamp change.
- No documentation change is required — state the reason in the pull request.

<a id="regression-coverage"></a>

### Regression coverage

State in the pull request which of these hold, and why any other does not:

- Existing tests cover the changed success path.
- New or amended tests cover each corrected defect.
- Boundary, invalid-input, failure, fallback, and cleanup paths are covered as applicable.
- Test entry points and inventory/count metadata remain synchronized.
- Expected results come from the contract or an independent reference.
- No regression change is needed — state the rationale in the pull request.

<a id="security-and-provenance-review"></a>

### Security and provenance review

Every pull request must satisfy these, or state the exception:

- No credential, secret, signing material, internal URL, or personal path is included.
- No client, employer, counterparty, student, personal, or restricted production data is included.
- Test data is synthetic, anonymized, or explicitly redistributable.
- External algorithms, code, datasets, and market/vendor data have attributable provenance and compatible licensing.
- Formula, command, path, callback, deserialization, and external-content injection surfaces were assessed.
- No security-sensitive detail belongs in private disclosure instead of this pull request.
- Generated evidence identifies its inputs, tool/runtime version, candidate SHA, and limitations.

<a id="risk-levels"></a>

### Risk levels

- **Low** — documentation, metadata, or mechanically verified change.
- **Medium** — bounded runtime, tooling, or compatibility impact.
- **High** — numerical integrity, shared Excel state, native API, security,
  release, or breaking impact.

<a id="project-specific-review-profiles"></a>

### Project-specific review profiles

Apply every profile your change touches, and list in the pull request any item
it does not meet. The rules behind them are in
[docs/VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md).

#### 🧱 Module ownership and API manifest

Apply when module boundaries or supported surface can change.

- `M_EXCEL_UI` remains the public facade.
- Runtime and title-bar modules retain their allowed dependency boundary.
- Snapshot state exists only in `M_EXCEL_UI_SNAPSHOT`.
- Title-bar mutable state exists only in `M_EXCEL_UI_TITLEBAR`.
- No circular dependency or duplicated mutable state is introduced.
- Internal modules retain `Option Private Module`.
- `tools/public_api_manifest.txt` intentionally reflects every public-surface change.

> [!IMPORTANT]
> Any change to a Public declaration under src requires an intentional update to
> tools/public_api_manifest.txt, which records the full normalised signature:
> parameter order and names, ByVal/ByRef, types, Optional status, defaults,
> return types and enum values. Regenerate it with tools/vba_api.py --write.
> White space is normalised only outside string literals: a default or constant
> that differs by one space inside its quotes is a different contract.
>
> Passing the manifest gate proves the declared contract matches that file. It
> does not prove behavior. A procedure whose signature is untouched can still
> change what it does, and that belongs under Verification.
>
> A change under [supported] is a Semantic Versioning event for external
> callers and must be declared as one in the pull request and in CHANGELOG.md. The gate
> enforces that: the manifest carries the facade as it stood at the last
> release in its [baseline] section, and when the two differ the CHANGELOG
> Supported API contract row has to name the release type or the build fails.
> Regenerating the manifest alone does not clear it.
>
> A change under [project-public] only has to be deliberate. Neither is the
> same as the deployment rule that all four src modules are replaced together.

#### 📸 Snapshot, identity, and recovery

Apply when capture, restoration, targeting, or reset behavior changes.

- Per-window restoration never relies on collection index.
- Object identity and recycled-window-handle risks are addressed.
- New, missing, closed, and recreated windows have explicit behavior.
- Reset without a valid snapshot is controlled.
- State is never applied to a window that cannot be proven to be the captured target.
- `UI_ShowExcelUI` remains an emergency show-all recovery route.

#### 🪟 Ribbon and WinAPI

Apply for Ribbon, title-bar, or native-frame changes.

- Only owned style bits are changed and unrelated bits are preserved.
- 32-bit and 64-bit declarations are correct.
- Valid zero returns are distinguished from native failures.
- `SetLastError 0` directly precedes each ambiguous-zero call, and
  `Err.LastDllError` is copied to a local in the statement directly after it.
- Required frame refresh is performed and failures remain observable.
- Multi-window behavior is tested with more than one workbook open.

#### 🧾 Diagnostics and cleanup

Apply when failure ordering, results, or Excel state can change.

- Structured diagnostics preserve insertion order and real post-operation state.
- Error handlers cannot replace the original failure.
- `ScreenUpdating` and other caller-owned state are restored.
- Best-effort continuation is deliberate and failures are not discarded.
- Certification reports complete, failed, skipped, and cleanup counters.

---

## 🤝 Review and decisions

Reviewers evaluate correctness, safety, maintainability, compatibility,
evidence, documentation, and fit with the project's direction. Approval of an
idea does not guarantee acceptance of every implementation detail.

A review applies to the commit it read. A completed review is a review state
the reviewer published for a named commit, such as the Codex review state with
status `completed` and the commit SHA it read. Receiving no new comment yet is
not a review: the reviewer may still be running, may have failed, or may have
read an earlier head. A new push makes every earlier review stale. For the
release pull request, `tools/release_readiness.py` checks this relation
([release readiness](RELEASING.md#release-readiness)).

Every review thread must be resolved before a merge, and the rules on `main`
and the release branches enforce it. Resolve a thread by fixing the finding, or
by replying with the reason it does not apply. To accept or defer a P1 or P2
finding instead of fixing it, open an issue for it that meets the
[triage rules](docs/ISSUE_LABELS.md), in the milestone that will fix it, reply
in the thread with the issue link and the rationale, and resolve the thread only
after that reply. The next review of the head must then report no unresolved
findings. Never resolve a P1 or P2 thread without one of these replies.

I may edit, squash, defer, or decline a contribution to protect the
coherence and supportability of the project. Contributors will be credited
through Git history and release notes where appropriate.

---

## 📄 Licensing

By contributing, you agree that your contribution is licensed under the
repository's [MIT License](LICENSE). You must have the right to submit every
part of the contribution, including code, tests, data, images, and generated
material.

---

## 👤 Contact

I, **Daniele Penza**, maintain this repository.

For ordinary contributions, use GitHub issues and pull requests. For sensitive
security matters, use the private channel in [SECURITY.md](SECURITY.md).

---

### Contribution principle

> Make the contract explicit, keep the diff focused, and leave evidence another
> person can reproduce.
