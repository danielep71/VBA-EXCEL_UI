# 📦 Repository structure

This is a **source-first Excel UI library**. The Git diff, not an opaque
workbook, is the review artifact. This page lists what the repository holds and
where each kind of file belongs.

## File tree

```text
VBA-EXCEL_UI/
├─ .github/
├─ addin/
│  ├─ M_EXCEL_UI_ADDIN.bas
│  └─ customUI14.xml
├─ demo/
│  ├─ M_DEMO_BUILDER.bas
│  ├─ M_DEMO_TESTS.bas
│  └─ M_EXCEL_UI_DEMO.bas
├─ docs/
│  ├─ ARCHITECTURE.md
│  ├─ EXAMPLES.md
│  ├─ EXCEL.md
│  ├─ GOVERNANCE.md
│  ├─ ISSUE_LABELS.md
│  ├─ REPOSITORY_STRUCTURE.md
│  ├─ RIBBON_SDI_BEHAVIOR.md
│  ├─ TITLE_BAR.md
│  ├─ TROUBLESHOOTING.md
│  ├─ VBA_CALL_CHECKER.md
│  └─ VBA_HOUSE_STYLE.md
├─ images/
├─ src/
│  ├─ M_EXCEL_UI.bas
│  ├─ M_EXCEL_UI_RUNTIME.bas
│  ├─ M_EXCEL_UI_SNAPSHOT.bas
│  └─ M_EXCEL_UI_TITLEBAR.bas
├─ test/
│  ├─ M_EXCEL_UI_TEST_ACHIEVED.bas
│  ├─ M_EXCEL_UI_TEST_CERTIFICATION.bas
│  ├─ M_EXCEL_UI_TEST_HARNESS.bas
│  ├─ M_EXCEL_UI_TEST_RUNTIME.bas
│  ├─ M_EXCEL_UI_TEST_SNAPSHOT.bas
│  └─ M_EXCEL_UI_TEST_TITLEBAR.bas
├─ tests/
├─ tools/
├─ .editorconfig
├─ .gitattributes
├─ .gitignore
├─ AGENTS.md
├─ CHANGELOG.md
├─ CODE_OF_CONDUCT.md
├─ CONTRIBUTING.md
├─ INSTALLATION.md
├─ LICENSE
├─ README.md
├─ RELEASING.md
├─ SECURITY.md
├─ VERSION
└─ pyproject.toml
```

`tools/` holds the Python static gate and its helpers, the release tool, and
the Windows workbook tools (synchronization, export, certification, the demo
and add-in builds and the scripted Excel checks), `tests/` the unit tests for
those tools, and `images/` the documentation images.

The source repository intentionally contains no versioned demo `.xlsm` or
add-in `.xlam`. Release
binaries are attached to tagged GitHub Releases.

## Directories

| Location | Purpose |
|---|---|
| `src/` | Authoritative production modules for UI, runtime, snapshots, and title-bar control |
| `test/` | Regression and release-certification source |
| `addin/` | The Ribbon module and the Ribbon XML of the Excel add-in |
| `demo/` | Demo and reproducible host setup |
| `tools/` | Static validation, documentation rendering, the release tool (`release.py`), the Ribbon tool of the add-in (`addin_ribbon.py`), and the Windows workbook scripts for synchronization, export, certification, the scripted Excel checks and the builds of the demo workbook and the add-in (`Build-EXCEL_UI-Demo.*`, `Build-EXCEL_UI-AddIn.*`) |
| `tests/` | Unit tests for the tools in `tools/` |
| `docs/` | Examples, troubleshooting, architecture, title-bar WinAPI notes, VBA house style, governance, this page, issue and label rules, the Excel tooling (workbook synchronization, certification and the scripted Excel checks), the VBA call checker, and measured Ribbon SDI behaviour |
| `images/` | Documentation images, the only approved home for binary files; left out of the release source archives |
| `.github/` | Workflows, rulesets, repository settings, issue and pull-request templates, the label catalogue and its scripts, the Excel evidence policy (`excel-evidence-policy.json`), the Dependabot configuration (`dependabot.yml`), and the negative probe that tests the actionlint step (`actionlint/`) |

The root also holds `.editorconfig` (editor formatting settings),
`.gitattributes` (line endings and which files Git treats as binary) and
`.gitignore`.

The current tree is authoritative if a listed optional directory is not
present.

## Binary files

Binary files belong under `images/`. Anywhere else, `tools/check_repo.py`
rejects a tracked file that Git treats as binary (its `text` attribute is unset
in `.gitattributes`) or whose content contains a NUL byte, unless
`tools/binary_allowlist.txt` lists it with the SHA-256 of its exact content. The
digest makes the approval specific to that content: replacing the file fails
the gate until the entry is updated in the same change.

[VBA_HOUSE_STYLE.md](VBA_HOUSE_STYLE.md) holds the rules for the source files
themselves.
