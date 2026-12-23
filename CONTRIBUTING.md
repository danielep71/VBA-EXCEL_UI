# 🤝 Contributing to VBA Excel UI

Thank you for helping. Participation follows the
[Code of Conduct](CODE_OF_CONDUCT.md). Report a suspected vulnerability
privately as [SECURITY.md](SECURITY.md) describes, never in an issue or pull
request.

This is a source-first library: the exported `.bas` files are authoritative
and the Git diff is what I review.
[docs/REPOSITORY_STRUCTURE.md](docs/REPOSITORY_STRUCTURE.md) describes every
directory and file.

<a id="start-here"></a>

## Before you start

- Search open and closed issues and pull requests for related work.
- Open an issue before a feature, a public-API change, a new dependency or a
  broad refactor, and agree the contract and how it will be checked.
- Keep credentials, client or personal data and proprietary workbooks out of
  the repository, issues and pull requests. Use synthetic data.

<a id="issues"></a>

## Issues

Use the issue forms. [docs/ISSUE_LABELS.md](docs/ISSUE_LABELS.md) holds the
triage rules every issue meets: assignee, priority, type and area labels,
milestone, the `## Planning` dates and dependencies. Describe a finding with
its file and line, the evidence, why it matters and the proposed fix.

## Setup

You need:

- **Python 3.11 or later**. The gate (`tools/check_repo.py`) uses only the
  standard library.
- **Node.js**, for the issue-form check
  (`python3 tools/check_issues.py --check-config`) and the label scripts under
  `.github/scripts/`.
- **Ruff and mypy**, hash-locked in `tools/requirements-quality-ci.txt`.
  Install them into a virtual environment:

  ```text
  python3 -m pip install --require-hashes --only-binary=:all: -r tools/requirements-quality-ci.txt
  ```

- **PowerShell 7** (`pwsh`), optional on Linux and macOS: the tests of the
  workbook scripts are skipped without it.
- **Windows with desktop Excel**, for any change to VBA behaviour.

<a id="validation-and-evidence"></a>

## Static checks

Before you push, run every static check:

```text
python3 tools/verify.py --ci
```

It runs the gate, the house-style checks, the generated documentation tables,
the unit tests, Ruff and `mypy --strict`, and ends with one `RESULT` line:
`PASS`, `FAIL` or `INCOMPLETE`. `--list` shows the checks; `--only` and
`--skip` select them by name. Without `--ci` a missing tool is `SKIPPED`, which
is not a pass. CI runs the same command on every pull request.

Fix the findings in the code, not by silencing them:

- Formatting drift: `python3 tools/reformat.py --write src/*.bas test/*.bas demo/*.bas`,
  then re-import the changed modules into the VBE.
- Public API: keep `tools/public_api_manifest.txt` in sync with every `Public`
  declaration under `src/` by running `python3 tools/vba_api.py --write`. A
  change in the `[supported]` section is a Semantic Versioning event: declare
  it in the pull request and in the Supported API contract row of
  `CHANGELOG.md`, or the gate fails.
- Module tables in `INSTALLATION.md`: edit `tools/vba-projects.json`, then run
  `python3 tools/render_docs.py --write`.
- Documented commands: when you rename a tool, an option or a parameter,
  update every Markdown file that uses it in the same change.

Each tool explains its own checks in its `--help` and source header, for
example `python3 tools/vba_syntax.py` for the syntax rules. To run the Python
tests alone, use `python3 tools/run_tests.py`.

A check stays only while it earns its run time: it caught a real problem in
the last two releases, or it guards security, the public API or the Excel
certification. Every `check_*` function in `tools/check_repo.py` gives its
reason in the first line of its docstring. Propose a new check only together
with the problem it would have caught, and give it a passing and a failing test
in `tests/test_gate_checks.py`.

<a id="source-first-vba"></a>

## VBA source

Follow [docs/VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md): line endings,
headers, layout, WinAPI error capture, public contracts and Excel state
ownership. Read it before you change a module.

### Excel rules

Static checks cannot run VBA. A change to VBA behaviour also needs
`Test_EXCEL_UI_RunReleaseCertification` on a real Excel host, at the head of
your pull request. `tools\Certify-EXCEL_UI.cmd` builds, compiles and certifies
a workbook from the checked-out commit
([docs/EXCEL.md](docs/EXCEL.md#certification));
`tools\Check-EXCEL_UI.cmd` also runs the other runners and the demo checks
([docs/EXCEL.md](docs/EXCEL.md#checks)). Quote the verdict line in the
pull request:

```text
RESULT: PASS | COMPLETE | units=6 failed=0 skipped=0 cleanup=OK
```

`INCOMPLETE`, a skipped unit or `cleanup=FAILED` is not a pass. The narrower
runners such as `Test_EXCEL_UI_RunAll` help while you iterate but do not
replace certification. Record only the environments you tested.

### Adding a regression case

Every corrected defect gets a permanent regression case:

1. Write `TST_Case_<Name>` in the suite module that owns it; it raises on its
   first failed assertion.
2. List it under its unit in `tools/certification-manifest.json` in run order
   (and in `required_cases`, with a note, when a release must never lose it).
3. Run it through `TST_CertRunCase "TST_Case_<Name>", IncludeTitleBarTests`.
4. Add a `Case` to `TST_CertManifestCase` and `TST_CertDispatchCase` in
   `test/M_EXCEL_UI_TEST_CERTIFICATION.bas`, and raise
   `TEST_CERT_MANIFEST_VERSION` with the manifest's `manifest_version`.

A write through the public API that a release depends on belongs to the
achieved-state unit instead (`TST_AchRunScenario`, `achieved_state` in the
manifest). The [case inventory](docs/EXCEL.md#case-inventory)
explains the manifest.

### Demo cleanup checks (#71)

When you change the demo cleanup, fast mode, the check-box helpers or the
template ([contract](docs/VBA_HOUSE_STYLE.md#demo-cleanup-contract-71)), build a
demo workbook and run `Demo_Test_RunCleanupChecks`, or let
`tools\Check-EXCEL_UI.cmd` do both:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-EXCEL_UI-VBA.ps1 -WorkbookPath "C:\work\EXCEL_UI_Demo.xlsm" -Mode Demo -NewWorkbook
```

The summary line starts with `DEMO CLEANUP CHECKS: PASS`, `INCOMPLETE` or
`FAIL`; a skip is not a pass. Scenarios S45-S48 need a default printer driver
that can lay out pages, such as Microsoft Print to PDF, and S32-S34 need
ActiveX controls enabled. Record the commit, Excel build and bitness and the
Immediate window output.

### Title-bar mutation controls

`python3 tools/make_titlebar_mutant.py --variant <name>` writes a negative
control of `M_EXCEL_UI_TITLEBAR` into the ignored `.mutation-scratch/` folder;
its source header gives the variants, how to run one in Excel and the expected first
failure. Never commit a control.

<a id="development-workflow"></a>

## Branches and commits

<a id="base-branch"></a>

Start from `main` on a short branch named `fix/`, `feat/`, `docs/`, `test/` or
`chore/` plus a description. Keep one coherent change per branch. Write
imperative commit subjects such as `fix: preserve caller-owned UI snapshots`.
[docs/GOVERNANCE.md](docs/GOVERNANCE.md) holds the base-branch rule, the
rulesets and the repository settings.

<a id="documentation-and-release-hygiene"></a>

## Documentation and the changelog

- Document behaviour in `README.md`, `INSTALLATION.md` or `docs/`, never only
  on the Wiki. The Wiki is one `Home` page that links to those files.
- Add an entry under `[Unreleased]` in `CHANGELOG.md` for every material
  change: one or two sentences under Added, Changed, Deprecated, Removed, Fixed
  or Security, with the issue link.
- The root `VERSION` file is the release number; every module header's
  `VERSION` field follows it. Change it only in a release, as
  [RELEASING.md](RELEASING.md) describes.
- Edit Markdown as text, never in a WYSIWYG editor, which escapes punctuation
  such as `_` and leaves literal backslashes in the rendered page.

Independent review documents are not committed: the gate denies any path
matching `*INDEPENDENT_CODE_REVIEW*`. Cite each finding by the issue that
records it, with a self-contained issue body.

<a id="pull-requests"></a>

## Pull requests

Fill in the pull request template: what changes and why, the issue, the
`tools/verify.py --ci` result, and for a VBA change the certification verdict
on the head. Write `NOT RUN` with a reason rather than claim a check you did
not run. Name any environment you did not test.

<a id="closing-issues"></a>

- Write `Closes #N` only when the pull request meets every acceptance
  criterion of the issue, including the Excel check for a VBA change.
  Otherwise write `Refs #N`; I close the issue by hand with a *Resolution*
  section.
- Resolve every review thread before the merge: fix the finding or reply
  with the reason it does not apply. To defer a P1 or P2 finding, open an
  issue that meets the [triage rules](docs/ISSUE_LABELS.md), reply with its
  link and the rationale, and only then resolve the thread.
- A review applies to the commit it read; a new push makes it stale.

I may edit, squash, defer or decline a contribution to keep the project
coherent.

## Licensing

By contributing, you agree that your contribution is licensed under the
[MIT License](LICENSE), and you confirm that you have the right to submit
every part of it.
