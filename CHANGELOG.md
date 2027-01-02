<div align="center">

# 📜 Changelog

### Release history for the Windows Excel UI controller

[![Format](https://img.shields.io/badge/Format-Keep_a_Changelog-0969da?style=flat-square)](https://keepachangelog.com/en/1.1.0/)
[![Versioning](https://img.shields.io/badge/Versioning-SemVer-6f42c1?style=flat-square)](https://semver.org/spec/v2.0.0.html)
[![Dates](https://img.shields.io/badge/Dates-YYYY--MM--DD-217346?style=flat-square)](#date-and-version-rules)
[![Staging](https://img.shields.io/badge/Staging-Unreleased_first-d97706?style=flat-square)](#unreleased)
[![Contributing](https://img.shields.io/badge/Changes-Contribution_guide-2ea44f?style=flat-square)](CONTRIBUTING.md)

<br>

**User-visible history · Explicit compatibility · Reproducible evidence · Immutable releases**

</div>

---

All notable changes to **VBA Excel UI** are documented here.

This changelog follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/)
and [Semantic Versioning](https://semver.org/spec/v2.0.0.html). It records
released behavior and material unreleased changes; it is not a commit log, issue
tracker, or substitute for release evidence.

Versioning covers the supported `UI_*` API, enums, parameters, result contracts, state-ownership behavior, window identity, failure semantics, and supported host configurations. Internal modules may still need to be deployed together even when public signatures do not change.

---

## 🧭 Maintenance policy

- Add material changes under **Unreleased** in the same pull request as the
  behavior or documentation they describe.
- Write from the user's perspective: describe the observable result, contract,
  compatibility impact, and migration need.
- Write each entry in one or two sentences under Added, Changed, Deprecated,
  Removed, Fixed or Security, and link its issue. A release section opens
  with a short Release intent. The issue and the release evidence carry the
  detail; add no crosswalk, erratum or status tables.
- Keep each version section, Unreleased included, within 100,000 characters:
  the section becomes the GitHub release body, which takes at most 125,000,
  and `python3 tools/check_repo.py` fails above the limit.
- Record only validation actually performed. State skipped environments and
  known limitations plainly.
- Move Unreleased entries into a dated version section during release.
- Do not edit a published release entry except to correct a demonstrable factual
  or link error; annotate material corrections instead of rewriting history.
- Never claim that a tag, binary, workbook, hash, test run, or environment was
  certified unless the evidence binds it to the released source.

See [CONTRIBUTING.md](CONTRIBUTING.md) for change and evidence requirements and
[SECURITY.md](SECURITY.md) for private vulnerability reporting.

<a id="date-and-version-rules"></a>

### Date and version rules

| Rule | Standard |
|---|---|
| Version | `MAJOR.MINOR.PATCH`, without the leading `v` in headings |
| Release heading | `## [X.Y.Z] - YYYY-MM-DD` |
| Date | Gregorian calendar date in ISO `YYYY-MM-DD` format |
| Ordering | Unreleased first; released versions newest to oldest |
| Comparison | Unreleased → latest tag; each release → preceding tag |
| Patch | Backward-compatible correction or hardening |
| Minor | Backward-compatible capability |
| Major | Incompatible public-contract change |

<details>
<summary><strong>Entry categories</strong></summary>

<br>

| Category | Use for |
|---|---|
| **Release intent** | A short summary at the top of a release section: what the release is for |
| **Added** | New supported capabilities, APIs, files, or tests |
| **Changed** | Changes to existing behavior, contracts, tooling, or documentation |
| **Deprecated** | Supported behavior scheduled for removal |
| **Removed** | Removed capabilities or compatibility |
| **Fixed** | Corrected defects |
| **Security** | Safely disclosed security corrections |
| **Documentation** | Material documentation-only changes |
| **Validation** | Evidence actually produced |
| **Compatibility** | Upgrade or migration effects |
| **Known limitations** | Deliberate, unresolved boundaries |

Use only the categories needed by a release. Documentation, Validation,
Compatibility and Known limitations appear in sections up to 1.2.0; new
entries use Release intent and the six after it.

</details>

---

<a id="unreleased"></a>

## [Unreleased]

### ➕ Added

- An Excel add-in, `EXCEL_UI_vX.Y.Z.xlam`, with an **Excel UI** Ribbon tab that shows or hides each element of the active window, drives the snapshot and shows all UI, and Ctrl+Shift+U to show all UI when the Ribbon is hidden. `tools\Build-EXCEL_UI-AddIn.cmd` builds and checks it, and `tools\Check-EXCEL_UI.cmd` drives its actions in Excel ([#388](https://github.com/danielep71/VBA-EXCEL_UI/issues/388)).

### 🔧 Changed

- The Wiki is a user guide again: the add-in, the API, snapshots and the Ribbon policy, the title bar, recipes, the demo, troubleshooting, testing, release verification and development each have a page that links to the repository documents. RELEASING has a step and a checklist line to review it for each release ([#390](https://github.com/danielep71/VBA-EXCEL_UI/issues/390)).
- The README, INSTALLATION, TROUBLESHOOTING and the **Show all UI** tooltip of the add-in say what the code does: **Show all UI** shows the Ribbon and the title bar of the active window only, only the status bar, formula bar and scroll bars are Excel-wide, `UI_RibbonLeaveUnchanged` reports nothing for a closed captured window, and TROUBLESHOOTING lists every Ribbon restore refusal text ([#392](https://github.com/danielep71/VBA-EXCEL_UI/issues/392), [#395](https://github.com/danielep71/VBA-EXCEL_UI/issues/395)).
- The process documents agree with the release tooling: every open issue of a release milestone blocks the tag, whatever its priority; ISSUE_LABELS shows the `## Planning` section; the release proof is section 9 of RELEASING, with the add-in among the declared assets; and the pull request template asks for the CHANGELOG entry ([#397](https://github.com/danielep71/VBA-EXCEL_UI/issues/397)).
- The documents written before the add-in now cover it: the formatting command and the analyzer include `addin/`, the release step updates its version stamp, SECURITY puts it in scope, EXCEL lists both build scripts, TROUBLESHOOTING gives Ctrl+Shift+U for a hidden UI, and the `demo` label covers add-in work ([#396](https://github.com/danielep71/VBA-EXCEL_UI/issues/396)).
- Label pull requests no longer run Sync issue labels or Detect issue-label drift, whose pull-request jobs repeated what Static checks already runs. CodeQL analyses in one job, which uploads unless the pull request comes from a fork. Keep milestones issue-only no longer starts a skipped run for each tag push, OpenSSF Scorecard declares `contents: read` instead of `read-all`, and the bug and enhancement forms offer the add-in as an affected area. Stale workflow comments and the duplicated secret rules of `.gitignore` are gone ([#407](https://github.com/danielep71/VBA-EXCEL_UI/issues/407)).
- The production workbook example in EXAMPLES changes only the workbook's own windows (`UI_TargetActiveWorkbookWindows`), checks each result, undoes a partial change, handles its own save prompt so that a cancelled close or a save that does not complete keeps the snapshot, and says which elements stay Excel-wide. INSTALLATION tells you to show the Ribbon and the title bar in every window before you unload the add-in, since **Show all UI** shows them in the active window only ([#414](https://github.com/danielep71/VBA-EXCEL_UI/issues/414)).
- The Release workflow leaves the release a checked draft. I attach the demo workbook, the add-in and the evidence to the draft, check it with `release.py verify-published --draft`, and only then publish it, so a release is never public without them. From v1.4.0, `verify-published` fails when `EXCEL_UI_DEMO_vX.Y.Z.xlsm` or `EXCEL_UI_vX.Y.Z.xlam` is not declared; the workflow's own draft check passes `--bundle-only` ([#415](https://github.com/danielep71/VBA-EXCEL_UI/issues/415)).
- The add-in's messages name each button by its label on the tab, such as "Title bar" or "Capture", not by its control id. A toggle button whose element the add-in cannot read, for example the sheet tabs with no workbook open, is unavailable instead of looking like a hidden element, and **Restore** and **Clear** are unavailable until a capture ([#405](https://github.com/danielep71/VBA-EXCEL_UI/issues/405)).
- The release source archives leave out `images/`, about 11 MB of documentation images that no document in the archive links to; `release.py bundle` refuses an archive that still holds it. The binary-file check's tests use PNG bytes of their own instead of a file from `images/` ([#408](https://github.com/danielep71/VBA-EXCEL_UI/issues/408)).
- `tools\Check-EXCEL_UI.cmd` builds the demo as `EXCEL_UI-demo's.xlsm`, so every check builds the demo, assigns each button its macro qualified with the workbook name, and runs the demo macros from a workbook name that has to be quoted. The headers of `DEMO_Btn_Add` and `DEMO_Btn_AddGrid` state what they do not check: an empty macro name, a specification that is not zero-based, and an anchor cell on another sheet ([#394](https://github.com/danielep71/VBA-EXCEL_UI/issues/394)).
- `docs/VBA_HOUSE_STYLE.md` describes the names and declaration sections the modules use: constants in `UPPER_SNAKE_CASE`, module variables `m_` plus PascalCase, public enumerations `UI` plus PascalCase, types `t` plus PascalCase, and the five declaration sections in their order. Its examples come from `src/`, it no longer requires a trailing comment on every declaration, and it drops the form rules; the formatter no longer renames `Fail_Num`, which no module uses ([#398](https://github.com/danielep71/VBA-EXCEL_UI/issues/398)).
- Every document puts a glyph on its title and its `##` headings, as the README already did, and the `[Unreleased]` categories use the glyphs of the released sections; an explicit anchor keeps every link the repository or the Wiki makes to a renamed heading. Repeated notes are gone from the README, ARCHITECTURE and REPOSITORY_STRUCTURE, and several sentences are corrected: emergency recovery runs from the Immediate Window, the add-in's SHA-256 is the one GitHub shows next to the asset, the multi-window example visits only visible windows, and the changelog policy lists Release intent ([#399](https://github.com/danielep71/VBA-EXCEL_UI/issues/399)).
- Module comments match the code again: the runtime surface lists `UI_RuntimeSetScrollBarsKeepingTabs`, the `CALLED FROM` lists name the add-in, the Scroll Bars writer and the Ribbon focus return, the add-in names the build script among its callers, and HISTORY sections no longer hold a date without a change. `TITLEBAR_OWNED_STYLE_MASK` is written as the union of the five owned style constants, with the same value ([#404](https://github.com/danielep71/VBA-EXCEL_UI/issues/404)).
- Test and demo comments match the code again: the case counts of the SDI identity runner, the module `UPDATED` dates, the interactive-runner term, and the `DEMO_Btn_Macro` header, which no longer cites the removed call checker. `Demo_AddChoiceList` takes no worksheet argument; it never read one ([#406](https://github.com/danielep71/VBA-EXCEL_UI/issues/406)).

### 🗑️ Removed

- Tooling with no effect: the house-style migration switch with `reformat.py --style legacy` and `--equivalent`, `tools/house_equiv.py`, the empty `document_modules` key of `tools/vba-projects.json`, the import-order check that repeated `render_docs.py --check`, the unused `known-first-party` setting, two unused constants, and the tools listed as required files. The advisory call checker `tools/check_vba_calls.py`, its tests and `docs/VBA_CALL_CHECKER.md` are gone too: it caught nothing in v1.2.0 or v1.3.0. Each remaining checker names the reason it is kept on the first line of its docstring, and the gate tests no longer rerun the VBA syntax check once per rule or the whole gate on a clean tree ([#403](https://github.com/danielep71/VBA-EXCEL_UI/issues/403)).

### 🐛 Fixed

- The check that a change to the supported API is declared in the changelog could not fail: it compared the facade with v1.1.2 and accepted the v1.2.0 row. It now compares with v1.3.0 and reads only the sections above that release; RELEASING rebases the baseline after each release ([#401](https://github.com/danielep71/VBA-EXCEL_UI/issues/401)).
- `tools\Check-EXCEL_UI.cmd -RepoRoot` builds the add-in from that clone too, not from the folder of the script. The build scripts print the `--asset-file` declaration that RELEASING uses, accept pre-release tags such as `v1.4.0-rc.1` as release builds, and `release.py verify-published` no longer takes `--asset NAME=SHA256`. The Ribbon check ignores ids named only in comments, and the add-in is checked for `Stop` and `Debug.Assert` ([#402](https://github.com/danielep71/VBA-EXCEL_UI/issues/402)).

---

<a id="v130"></a>

## [1.3.0] - 2026-12-23

> ✨ **Minor** · leaner release, checks and documentation · no public API change

> [!NOTE]
> I dated this section in the change that moved `VERSION` to `1.3.0` (#385).
> The tag follows the Excel certification of the release pull request on its
> final head; if the tag is taken on a later day, only this date changes.

### 🧭 Release intent

**v1.3.0 — leaner release, checks and documentation.**

The public API and the production modules behave as in v1.2.0. A release is
proved by six commands (#328), the documentation lives in the repository in
under 4,000 lines (#329, #331), static checks that never caught a problem are
gone (#333), and the demo is an example of calling the API (#330, #346).
The final head `ca31694` was certified on Excel 16.0 build 20625, 64-bit, on
2026-12-23, with all 69 cases of the version 4 manifest (#385).

### 🔧 Changed

- A release is proved by six commands: certify, tag, `release.py ready`,
  `evidence`, push and `verify-published`. `ready` checks the merged pull
  request, rules, milestone, alerts, checks and authors of the local tag
  before it is pushed ([#328](https://github.com/danielep71/VBA-EXCEL_UI/issues/328)).
- `release.py verify-published` takes `--evidence DIR` and `--asset-file PATH`,
  so no hash is copied onto the command line ([#328](https://github.com/danielep71/VBA-EXCEL_UI/issues/328)).
- Changelog entries are one or two sentences with their issue link, and
  source comments cite issue numbers instead of review identifiers
  ([#327](https://github.com/danielep71/VBA-EXCEL_UI/issues/327)).
- The documentation lives in the repository: `docs/EXAMPLES.md`,
  `docs/TROUBLESHOOTING.md`, `docs/ARCHITECTURE.md` and `docs/TITLE_BAR.md`
  hold what only the Wiki said, and the Wiki is one page of links
  ([#329](https://github.com/danielep71/VBA-EXCEL_UI/issues/329)).
- The Markdown documentation other than this changelog is cut from about
  8,100 to under 4,000 lines: CONTRIBUTING, SECURITY and the Code of Conduct
  are short, the Code of Conduct adopts the Contributor Covenant 2.1 by
  reference, and one `docs/EXCEL.md` replaces three Excel documents
  ([#331](https://github.com/danielep71/VBA-EXCEL_UI/issues/331)).
- The demo is an example, not a second product: `M_DEMO_BUILDER` only lays
  out `DEMO_UI`, and the three demo modules are about half the size of `src/`
  ([#330](https://github.com/danielep71/VBA-EXCEL_UI/issues/330)).

### 🐛 Fixed

- A demo workbook saved under a name with an apostrophe keeps its buttons
  bound to their macros ([#346](https://github.com/danielep71/VBA-EXCEL_UI/issues/346)).

### 🗑️ Removed

- `tools/release_readiness.py`, its tests, the readiness snapshot and the
  `VBA-EXCEL_UI-X.Y.Z-readiness.json` release asset; `release.py ready` and
  `release.py evidence` hold their checks ([#328](https://github.com/danielep71/VBA-EXCEL_UI/issues/328)).
- The review finding crosswalk check in `tools/check_repo.py`. The crosswalk
  under [1.1.3] stays as published ([#327](https://github.com/danielep71/VBA-EXCEL_UI/issues/327)).
- `tools/wiki_badges.py`, the *Wiki badges* workflow and the Wiki check of
  `release.py ready`, which no longer takes `--wiki`; no release step reads
  the Wiki ([#329](https://github.com/danielep71/VBA-EXCEL_UI/issues/329)).
- Seven static checks that duplicated `reformat.py --check` or never caught a
  problem: banner widths, house labels, Markdown escapes and their self-test,
  the label catalogue table, and the formatter check and its self-test. Every
  remaining check names its reason ([#333](https://github.com/danielep71/VBA-EXCEL_UI/issues/333)).
- The demo cleanup harness `M_DEMO_CLEANUP_TESTS`, its source fixtures
  `tools/demo_cleanup_fixtures.py`, the `demo-cleanup-checks` step of
  `tools/Check-EXCEL_UI.ps1` and its `INCOMPLETE` result (exit code 3).
  `M_DEMO_TESTS` keeps the selector checks and the
  scripted entry points ([#330](https://github.com/danielep71/VBA-EXCEL_UI/issues/330)).

---

<a id="v120"></a>

## [1.2.0] - 2026-12-20

> ✨ **Minor** · opt-in Ribbon activation and a working demo · backward-compatible API addition

> [!NOTE]
> I dated this section in the change that moved `VERSION` to `1.2.0` (#373).
> The tag follows the Excel certification of the release pull request on its
> final head; if the tag is taken on a later day, only this date changes.

### 🧭 Release intent

**v1.2.0 — opt-in Ribbon activation and a working demo.**

Snapshot restore can bring the Ribbon back from any window when the caller
opts in (#44), and changing only the Scroll Bars no longer changes the
Workbook Tabs (#348). The demo sheet separates what you select from what
Excel shows (#22) and is built, checked and saved by one unattended command
(#345). Releases gain build provenance attestations and are published from a
verified draft (#234), and the release and repository gates cover workflows,
settings, credentials, logs, milestones, security alerts, every check and
commit authorship (#233, #235, #236, #357–#363).

The existing public API is unchanged: `RibbonPolicy` is an optional trailing
parameter whose default keeps the v1.1.3 behavior.

| Evidence | State |
|---|---|
| Static validation | `python3 tools/verify.py --ci` passes on the final head |
| Excel runtime certification | The final head `e63635f` certified on Excel 16.0 build 20527, 64-bit, on Windows 11 (2026-12-20): `RESULT: PASS \| COMPLETE`, 69 cases of 6 units, manifest version 4, 70 observations read back |
| Wiki | Tracks v1.2.0 at Wiki commit `d96eb26`, where the badge gate passes |

### ➕ Added

- Snapshot restore can restore the Ribbon from any window
  ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)).
  `UI_ResetExcelUIToSnapshot` and `UI_ResetExcelUIToSnapshot_WithResult` take
  an optional trailing `RibbonPolicy` of the new `UIRibbonRestorePolicy` enum:
  - `UI_RibbonRefuseInactiveWindow`, the default, keeps the v1.1.3 fail-closed
    restore.
  - `UI_RibbonActivateCapturedWindow` activates the captured window, writes
    the Ribbon and activates the window that was active before. It proves each
    activation by `Window.hWnd`. It reports `RibbonActivate` when the captured
    window does not become active, `Ribbon` when the write fails, and
    `RibbonFocus` when focus cannot be returned, in that order.
  - `UI_RibbonLeaveUnchanged` skips the Ribbon.

  Any other value is a `RibbonPolicy` failure that leaves the Ribbon alone. A
  captured window that has closed is refused under every policy. The
  activation fires the caller's window and workbook activation events, and
  `Application.EnableEvents` is not changed.
  While a restore runs, a restore or capture started by one of those event
  handlers returns `False` with a `RestoreInProgress` entry, and a clear takes
  effect when the restore ends, so the handler cannot change the snapshot
  being restored.
- Five mandatory certification cases in the `TitleBarSdiIdentity` unit cover
  the policies and the re-entry guard. The `UI_InternalInjectRibbonActivationFault`
  seam arms the three activation failures, and the
  `UI_InternalInjectRibbonActivationHook` seam runs a macro where the caller's
  activation handlers run. The case manifest is version 4, with 69 cases
  after the #348 case below.
- `tools/Check-EXCEL_UI.ps1` has a `demo-selector-checks` step. It runs
  `Demo_Test_RunSelectorChecks`, which drives the demo actions and checks the
  elements they change, the check boxes they keep and the result they show
  ([#22](https://github.com/danielep71/VBA-EXCEL_UI/issues/22)).
- `tools\Build-EXCEL_UI-Demo.cmd` builds the demo workbook of the checked-out
  commit with one command and no prompt
  ([#345](https://github.com/danielep71/VBA-EXCEL_UI/issues/345)). It creates
  the demo sheet, saves the workbook and checks the saved file: the VBA matches
  the source, document modules hold only `Option Explicit`, every `OnAction`
  names a public parameterless `Sub`, and a cold open runs no macro and keeps
  the saved check boxes. It writes the workbook's SHA-256 for the release
  evidence and `verify-published --asset`.
- `tools/compare_vba_export.py --macros` checks the `OnAction` bindings saved
  in a workbook and refuses `Auto_Open` and the other procedures Excel runs by
  itself.
- The gate checks the controls of every workflow
  ([#233](https://github.com/danielep71/VBA-EXCEL_UI/issues/233)):
  - a `timeout-minutes` on every job;
  - a concurrency group;
  - read-only top-level permissions;
  - write scopes only for the jobs `WORKFLOW_WRITES` lists;
  - `--require-hashes` on every line that runs `pip install`.

  A `jobs` mapping or a job written in flow form is refused, because the gate
  reads block YAML only.
- GitHub requires every action to be pinned to a full-length commit SHA, as
  `.github/repository-settings.json` records (`sha_pinning_required`) and
  `tools/check_settings.py` verifies. Each Dependabot entry has a 14-day
  cooldown, which the branch-coverage check requires
  ([#235](https://github.com/danielep71/VBA-EXCEL_UI/issues/235)).

  The Release workflow gets a concurrency group per tag, so two runs for one tag
  never publish side by side.
- `tools/verify.py` ends with an `unchanged-tree` result that fails when a check
  modifies a tracked file or leaves a new one behind. `--logs DIR` writes each
  check's output to `DIR/<check>.log` and a `DIR/report.json` with the commit,
  its tree and every result; the static-checks workflow uploads them as an
  artifact. The gate refuses tracked private keys, key stores and credential
  files (`*.pem`, `*.key`, `id_rsa`, `.env`, ...)
  ([#236](https://github.com/danielep71/VBA-EXCEL_UI/issues/236)).
- Each release's source archives and `SHA256SUMS` carry a build provenance
  attestation; check one with
  `gh attestation verify <file> --repo danielep71/VBA-EXCEL_UI`. The Release
  workflow creates the release as a draft, checks the draft's notes, asset
  hashes and attestations, and only then publishes it.
  `tools/release.py verify-published --draft` checks a draft
  ([#234](https://github.com/danielep71/VBA-EXCEL_UI/issues/234)).
- The gate refuses a `Stop` or `Debug.Assert` statement in the production
  modules under `src/`, which would halt Excel in break mode
  ([#363](https://github.com/danielep71/VBA-EXCEL_UI/issues/363)).
- The release procedure requires `tools/check_settings.py --strict` with the
  static checks, and lists `gh attestation verify` among the post-publication
  checks
  ([#361](https://github.com/danielep71/VBA-EXCEL_UI/issues/361)).
- `tools/release_readiness.py` reports NOT READY while the version's milestone
  holds an open issue or pull request, or while a `P1` issue is open anywhere.
  An issue the pull request closes does not block; `--allow-open <issue>` names
  one that only the published release can close. The snapshot format is now
  version 2
  ([#357](https://github.com/danielep71/VBA-EXCEL_UI/issues/357)).
- `tools/release_readiness.py` also reports NOT READY for an open high or
  critical code scanning or Dependabot alert, any open secret scanning alert,
  or an alert list it cannot read. The snapshot format is now version 3
  ([#358](https://github.com/danielep71/VBA-EXCEL_UI/issues/358)).
- `tools/release_readiness.py` also requires every check run on the head to
  pass, not only **Repository and module checks**, and the latest run on `main`
  of each scheduled workflow (CodeQL, External links, label drift, Scorecard,
  Wiki badges) to have succeeded. The snapshot format is now version 4
  ([#359](https://github.com/danielep71/VBA-EXCEL_UI/issues/359)).
- `tools/release_readiness.py` also checks every commit since the previous
  release tag: its author must be my GitHub noreply address or a GitHub bot,
  and no `Co-Authored-By` trailer may credit an assistant. The report names the
  previous tag it read
  ([#360](https://github.com/danielep71/VBA-EXCEL_UI/issues/360)).
- `tools/release.py bundle-diff vPREVIOUS` lists the paths the source archive
  gains and loses since the previous release and the change in its size, so an
  unexpected file is seen before tagging
  ([#362](https://github.com/danielep71/VBA-EXCEL_UI/issues/362)).

### 🔧 Changed

- The demo sheet separates what you select from what Excel shows
  ([#22](https://github.com/danielep71/VBA-EXCEL_UI/issues/22)):
  - The check boxes are only the selection for **SHOW SELECTED UI** and
    **HIDE SELECTED UI**; an unchecked element is left unchanged. Only
    **SELECT ALL**, **CLEAR ALL** and **RESET SHEET** change them. Before,
    building the sheet, restoring and **SYNC CHECKBOXES** rewrote them from
    the current state.
  - A read-only **NOW** column shows the state of each element in the active
    window. **REFRESH STATE** replaces **SYNC CHECKBOXES** and reads it
    again.
  - **KIOSK**, **ANALYST** and **MINIMAL** apply a complete view of all eight
    elements and leave the check boxes alone. Before, they set a selection
    that SHOW or HIDE could not turn into the named view.
  - **Target scope** chooses `UIWindowTargetScope` for SHOW, HIDE and the
    views; **Ribbon restore** chooses the `RibbonPolicy` of **RESTORE
    STATE**, the new name of **RESET STATE**. **CLEAR SNAPSHOT** and **SHOW
    ALL UI** are new.
  - **LAST RESULT** shows the outcome of each action, with every failure the
    API returned. A partial restore is shown as a failure.

  The demo is not part of the supported API.

- `tools\Certify-EXCEL_UI.cmd` runs unattended, as `tools\Check-EXCEL_UI.cmd`
  does ([#350](https://github.com/danielep71/VBA-EXCEL_UI/issues/350)). It
  passes `-Unattended` itself and no longer pauses at the end, so a
  certification needs no **Enable Content** click and no key press. To
  certify attended, run `tools\Certify-EXCEL_UI.ps1` without `-Unattended`.

- Releases are prepared, certified and tagged on `main`, without a
  `release/vX.Y.Z` branch
  ([#324](https://github.com/danielep71/VBA-EXCEL_UI/issues/324)). During
  v1.1.3, 41 of 172 merged pull requests only merged the release branch and
  `main` into each other. RELEASING, CONTRIBUTING, GOVERNANCE, SECURITY and the
  templates describe the shorter flow, and `Closes #N` closes an issue at the
  merge again. The workflows no longer trigger on `release/**`, Dependabot has
  one entry per ecosystem, and the gate's **branch coverage** check requires
  exactly that. The rulesets still protect a `release/**` branch if one is ever
  needed to patch an older version.

- The pull request template has 38 lines instead of 215
  ([#325](https://github.com/danielep71/VBA-EXCEL_UI/issues/325)). It asks
  what changes and why, the issue, the `tools/verify.py --ci` result, whether
  VBA changed and, if it did, the certification verdict line, and whether the
  supported API changed. The release pull request records its SHAs in its
  description, as RELEASING describes, and CONTRIBUTING drops the
  classification and surface lists that only the old template used.

- Issue triage is lighter
  ([#326](https://github.com/danielep71/VBA-EXCEL_UI/issues/326)).
  `tools/check_issues.py` still requires an assignee, one priority, an open
  milestone and a target end date before its due date, and rejects labels
  outside the catalogue. It no longer requires a dependency section or checks
  the `blocked` label against the issues a section names, so closing a
  prerequisite no longer fails the issues that named it. The Dependencies field
  of the issue forms is optional, `--repo-name` is gone, and the **Issue
  triage** workflow runs only by hand instead of on every issue and milestone
  event.

- The actionlint lint, with its negative probe, runs as three steps of the
  required **Repository and module checks** job instead of a workflow of its
  own, and the rulesets and repository settings are compared with their
  versioned copies by hand (`docs/GOVERNANCE.md`) instead of daily
  ([#332](https://github.com/danielep71/VBA-EXCEL_UI/issues/332)). The
  **Workflow lint** and **Ruleset drift** workflows are removed; eleven
  workflows remain.

- **CodeQL** uploads the analysis of a pull request to code scanning, so the
  pull request carries the **CodeQL** check and OpenSSF Scorecard counts it as
  analysed ([#338](https://github.com/danielep71/VBA-EXCEL_UI/issues/338)). A
  Dependabot pull request uploads too; one from a fork is analysed without
  uploading.

- **OpenSSF Scorecard** scores `main` weekly and on demand, instead of also on
  every push to `main` and every branch-protection change
  ([#156](https://github.com/danielep71/VBA-EXCEL_UI/issues/156)).

- The unit tests run in parallel and the checks they exercise run faster
  ([#309](https://github.com/danielep71/VBA-EXCEL_UI/issues/309)). The
  *unittest* step of `tools/verify.py` took about ten minutes in one process.
  It now runs `tools/run_tests.py`, which gives each test class to a worker
  process and lists the slowest classes; on four cores the step takes about
  90 seconds. The VBA lexer caches the regions of a line and no longer slices
  it for each match, the formatter compiles its label and word patterns once,
  and the style rules locate a module's banners once rather than once per
  procedure. What the checks report is unchanged.
- A gate test of the review finding crosswalk reads the disposition of its
  row instead of expecting `Open (v1.1.3)`, so it holds after the issue
  closes.

### 🐛 Fixed

- Changing only the Scroll Bars no longer changes the Workbook Tabs
  ([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)). Excel
  changes `DisplayWorkbookTabs` when `DisplayScrollBars` changes, so
  `UI_SetExcelUI(ScrollBars:=UI_Show)` showed the sheet tabs as well, and
  `UI_Hide` hid them, although `WorkbookTabs` was `UI_LeaveUnchanged`.
  `UI_SetExcelUI`, `UI_SetExcelUI_WithResult` and snapshot restore now write
  back the Workbook Tabs each window had; a failed write back is reported as
  `WorkbookTabs [<window>]`. The RegressionPack case
  `TST_Case_ScrollBarsKeepWorkbookTabs` covers both directions.

### 🔗 Compatibility

| Question | Answer |
|---|---|
| Existing VBA calls affected | None need editing: `RibbonPolicy` is optional and trailing, and its default is the v1.1.3 behavior. A call that changes only the Scroll Bars no longer changes the Workbook Tabs (#348) |
| Supported API contract | Minor: `UIRibbonRestorePolicy` is new, and both restore calls gain the optional `RibbonPolicy` |
| Workbook migration required | Replace all four production modules together; no caller-code edit |

### 📖 Documentation

- The README shows the OpenSSF Best Practices badge of
  [project 18296](https://www.bestpractices.dev/projects/18296), which links to
  the project's self-certification answers
  ([#342](https://github.com/danielep71/VBA-EXCEL_UI/issues/342)).
- The README's Stars badge links to the repository page, which shows the star
  count to every visitor. The stargazers page it linked to answers HTTP 404
  without a GitHub session
  ([#369](https://github.com/danielep71/VBA-EXCEL_UI/issues/369)).
- The README's Regression badge counts 69 cases, as the version 4 manifest
  and the case inventory text do, instead of 68
  ([#375](https://github.com/danielep71/VBA-EXCEL_UI/issues/375)).
- The v1.1.3 review finding crosswalk, release-blocker status and *At a
  glance* rows record that #37, #46, #49 and #53 closed with the tag
  `v1.1.3` on `51174dc01c3daf7883a76fc8c2ddefb6c8ac1d44`, the merge commit of
  #320. The release notes published with the tag still show them open, as
  they were when the tag was taken.
- Two module headers agree with README, INSTALLATION and the Wiki
  ([#318](https://github.com/danielep71/VBA-EXCEL_UI/issues/318)).
  `M_EXCEL_UI_TITLEBAR` says it compiles for 32-bit Office and that releases
  are certified on 64-bit Office only, instead of saying it supports 32-bit
  Office. `M_EXCEL_UI_RUNTIME` says that an `Empty` list with a positive
  count means the first entry could not be allocated, and that storing the
  first array in the buffer is part of allocating it. Only comments changed;
  no VBA statement did.
- RELEASING no longer points to
  [#307](https://github.com/danielep71/VBA-EXCEL_UI/issues/307), which I closed
  as not planned: with no second maintainer, an independent approval of the
  last push cannot be required. The completed Codex review of the exact head
  stays the stand-in for an approval.

### 🗑️ Removed

- The *Closing keywords* workflow and `tools/closing_keywords.py`, which warned
  about closing keywords in pull requests into `release/**` (#324).

---

<a id="v113"></a>

## [1.1.3] - 2026-12-17

> 🩹 **Patch** · correctness and hardening release · public API unchanged

> [!NOTE]
> I dated this section in the change that moved `VERSION` to `1.1.3` (#36).
> The tag follows the certification of the release pull request on its final
> head (#49), and the table *At a glance* below states what was still open
> when the section was dated.

### 🧭 Release intent

**v1.1.3 — correctness & hardening.**

The release corrects wrong-target and native-frame identity failures,
strengthens snapshot ownership, and makes cleanup, mandatory-case, public-API,
exact-source, documentation and exact-head evidence genuine release gates.

It contains the repository and contract gates and these corrections:

- destructive test runners preserve caller-owned snapshots (#43), and the
  quiet-update scope claims only a suppression confirmed by readback (#26);
- Ribbon snapshot restore fails closed on another active window (#23), and
  title-bar WinAPI failures report the error their own call left (#27); both
  are certified on Excel 16.0 build 20430, 64-bit;
- certification isolates a failed unit and shows the failure list of a failed
  capture (#135);
- the demo template and sheet reset no longer recatch their own re-raised
  errors (#71), and a demo button without a macro no longer names a missing
  one (#129);
- demo fast mode restores every setting it changed (#70), the demo check-box
  helpers reach ActiveX check boxes (#73), and the demo template checks its
  layout before resetting a worksheet (#74); all three were checked on Excel
  16.0 build 20430, 64-bit;
- diagnostics degrade explicitly when the first failure-list entry cannot be
  allocated (#38), certified on Excel 16.0 build 20430, 64-bit;
- the demo's title-bar read captures `Err.LastDllError` immediately (#144),
  a demo build no longer queries the printer driver for page breaks (#187),
  the frame-registry regression keeps the numeric hWnd and changes only the
  window generation (#32), certification fails closed when it cannot store a
  record (#50), the regression module is split into a harness and four suite
  modules (#90), and one command runs every Excel check (#197); all were
  checked on Excel 16.0 build 20430, 64-bit, on 2026-11-17;
- the structured-result functions no longer loop when the caller's
  `FailureList` cannot take the list (#276), certified on Excel 16.0 build
  20527, 64-bit, on 2026-12-13.

Title-bar capture and persistent frame state now pair each native hWnd with the
Excel Window that owns it. Show now uses baseline state and readback, and the
complete caption-mask correction (#6) is in place and certified. The bounded
control (#66), the untouched-frame evidence (#45), the same-hWnd generation
proof (#32) and the complete caption mask (#6) are complete.

`M_EXCEL_UI_RUNTIME`, `M_EXCEL_UI_SNAPSHOT`, `M_EXCEL_UI_TITLEBAR`, the
regression tests and the demo modules have therefore changed; `M_EXCEL_UI`
changed only in the exit path of its three `WithResult` functions (#276),
`M_DEMO_CLEANUP_TESTS` is new, and the
regression module is split into a harness and four suite modules (#90). The supported
public facade remains unchanged.

The API contract gate was implemented first and deliberately. It records the
shipped v1.1.2 declarations while the production tree was still byte-identical to
the tag, so the recorded contract is the one that was released rather than one
reconstructed from partly edited source. Every later correctness change is
measured against that baseline.

#### At a glance

| Area | Current state |
|---|---|
| Production VBA | Runtime quiet-scope ownership, Ribbon fail-closed restore and title-bar WinAPI error capture implemented; title-bar Window/hWnd identity, registry generation and show verification implemented; #45, #32 and #6 closed |
| Public API | Unchanged from v1.1.2, and now recorded declaration by declaration |
| Supported API contract | Unchanged from the `[baseline v1.1.2]` facade |
| Runtime correctness fixes | #23, #26, #27, #45, #32, #6, #38, #276 and #277 complete |
| Regression and certification fixes | #43, #135, #50, #35, #42, #31 and #28 complete; exact-source evidence (#46) and the exact-head release gate (#49) open |
| Regression VBA | Caller-owned snapshot refusal, ownership-failure, Ribbon wrong-window refusal, WinAPI error-capture and certification unit-isolation coverage added; split into a harness and four suite modules (#90); certified |
| Demo VBA | Template and sheet-reset cleanup corrected with its own Excel harness (#71); buttons without a macro corrected (#129); fast-mode state (#70), ActiveX check boxes (#73) and template validation (#74) corrected and checked on Excel with harness scenarios S15-S44 (2026-11-14); title-bar error capture (#144) and printer-free demo build (#187) checked on Excel with scenarios S45-S48 (2026-11-17) |
| Repository hygiene | Strengthened on `release/v1.1.3` |
| Governance and contributor documentation | Rebuilt on `release/v1.1.3` |
| Static validation | `python3 tools/verify.py --ci` runs every static check, including the 40 checks of `tools/check_repo.py`; the release branch passes |
| Wiki | Tracks v1.1.3; reviewed against the final README and INSTALLATION at Wiki commit `5731bad` (#48), where the badge gate passes (#53) |
| Excel runtime certification | Candidate heads certified on Excel 16.0, 64-bit: build 20430 (2026-11-06, 2026-11-14 and 2026-11-17) and build 20527 (2026-11-27, 2026-12-07 and 2026-12-13); the final head `76db32c` certified on build 20527 (2026-12-16) |
| Release status | Dated 2026-12-17; tagged `v1.1.3` on `51174dc`, the merge commit of #320; #37, #46, #49 and #53 closed on the evidence bound to the tag |

### ➕ Added

- `tools/release_readiness.py` decides whether the release pull request may
  merge ([#49](https://github.com/danielep71/VBA-EXCEL_UI/issues/49)). It
  reports NOT READY when the latest Codex review state has not completed,
  names an earlier head or reports unresolved findings; when a review thread is
  unresolved; when **Repository and module checks** has not passed on the
  head; when anything other than documentation changed after the certified
  commit; when the Wiki clone is missing, dirty, at another commit than the
  recorded final Wiki SHA or fails a badge rule; and when the rules on `main`
  stop dismissing stale approvals, requiring resolved threads or requiring the
  strict check. `--tag-candidate` checks that the commit to tag is the pull
  request's merge commit on `main`, contains the reviewed head and carries its
  tree. `--save-snapshot` records the rules in
  force before the merge for the release evidence. Fixtures in
  `tests/test_release_readiness.py` show the stale-review, unresolved-thread
  and stale-certification failures. The pull request template gained a
  *Release pull request* table, RELEASING a *Release readiness* section, and
  CONTRIBUTING the difference between a completed review and receiving no new
  comment, and how to defer a P1 or P2 finding. Requiring an approval of the
  last push by someone other than the pusher moves to
  [#307](https://github.com/danielep71/VBA-EXCEL_UI/issues/307) (v1.2.0),
  because no second reviewer is eligible.
- A *Closing keywords* workflow warns when a pull request into `release/**`
  uses an issue-closing keyword in its description or in a commit message
  ([#237](https://github.com/danielep71/VBA-EXCEL_UI/issues/237)). A merge
  into a release branch closes no issue, and a keyword in a commit closes it
  later, when the release reaches `main`, as happened to #276. `tools/closing_keywords.py`
  reads the event and the commits and only adds warnings. The pull request
  template now asks for `Refs #`, and CONTRIBUTING has a *Closing issues*
  section that states how an issue closes for each base branch.
- The README opens with two badge rows: the project (Excel VBA, platform, API,
  production modules, release, Excel certification, regression, licence) and
  its activity (last commit, clones, visitors over 14 days, visits, downloads,
  open P1, P2 and P3 issues, stars)
  ([#242](https://github.com/danielep71/VBA-EXCEL_UI/issues/242)). A new
  **Daily traffic export** workflow keeps the GitHub traffic history, which
  GitHub retains for 14 days only, on an orphan `traffic-history` branch and
  writes the files the clones, visitors and visits badges read. It runs from
  `main` only and needs a GitHub App with Administration: read, configured in
  the `analytics` environment as [SECURITY.md](SECURITY.md) describes; until
  then those three badges show no value.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-12).**
  `tools/Check-EXCEL_UI.ps1 -Smoke` runs a
  short check while a change is in progress
  ([#261](https://github.com/danielep71/VBA-EXCEL_UI/issues/261)): it builds
  the development workbook from the checkout, compiles it, runs
  `Test_EXCEL_UI_RunCore` (or the runners `-Runners` names) and closes it,
  without certification or the demo steps. `session.json` records
  `"mode": "smoke"` and the steps left out under `not_run`, `summary.txt`
  names them, and the result line ends in `| SMOKE`. A smoke bundle has no
  `certification` folder, so it is never release evidence. `-Smoke` refuses
  `-SlowBuildSeconds`, which times only the demo builds.
  The smoke run on `89891ce` ended with `RESULT: PASS | SMOKE` in 51 seconds.
- Added `tools/release.py evidence TAG --bundle DIR --repository OWNER/NAME
  --out DIR` ([#46](https://github.com/danielep71/VBA-EXCEL_UI/issues/46)),
  which binds an Excel certification bundle to a release tag in a manifest
  (`tools/release_evidence.py`). It refuses a lightweight tag or one that also
  names a branch, a bundle that fails any check of
  `tools/check_excel_evidence.py`, a field the evidence schema does not define
  or one it lacks, a module digest of the tagged commit that differs from the
  bundle's, a tag whose required check has not passed, and any change after
  the certified commit other than to a `.md` file or `docs/`; the
  documentation paths that changed are recorded, not exempted. The manifest
  records the tag, the tagged and certified commits and trees, the module
  digests, the run, the verdict, the case inventory, cleanup and achieved
  state, the host and session times, and the static check run. The command
  writes the manifest as JSON and text, copies of `certification.json` and
  `certification.txt`, and a checksum file for the four.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-11).** The
  certification evidence is now bound to the source and the run that produced
  it
  ([#46](https://github.com/danielep71/VBA-EXCEL_UI/issues/46)). Evidence
  schema 2 records a run GUID and the commit's tree in `session.json`;
  **tools/Certify-EXCEL_UI.ps1** hands the GUID to the workbook through
  `TST_CertSetRunId`, and `certification.json` records it as `runId` with a
  `timestamp` that carries the UTC offset. A new `export` step exports the
  certified workbook's VBA into the bundle with
  **tools/Export-EXCEL_UI-VBA.ps1**. `tools/check_excel_evidence.py` gains two
  checks: **workbook export** proves the workbook that ran is the one the
  build step recorded and that its exported modules match the source, and
  **run** proves `certification.json` belongs to the session and was written
  during it. The first run exposed one difference: the VBE drops an `Alias`
  that repeats the declared name, so `src/M_EXCEL_UI_TITLEBAR.bas` no longer
  names `SetLastError` twice; its behavior is unchanged. The run on `0a6cd5b`
  passed certification and all 13 evidence checks, including workbook export
  and run.
- **Certified on Excel 16.0 build 20527, 64-bit (2026-12-07).** Release
  certification now reads back the state each managed element achieves after a
  write ([#28](https://github.com/danielep71/VBA-EXCEL_UI/issues/28),
  `ICR-UI-112-P3-06`). The setters stay best effort; a new mandatory unit,
  `AchievedStateVerification` in `test/M_EXCEL_UI_TEST_ACHIEVED.bas`, writes
  each element through `UI_SetExcelUI_WithResult`, reads it back without the
  production getters, and records `verified-no-op`, `verified-write`,
  `write-failed`, `readback-failed`, `state-mismatch`, `restore-failed` or
  `not-verifiable` (the Ribbon only). A failed outcome fails the case, the unit
  and the verdict even when the setter returned `True`. `certification.json`
  and `certification.txt` record every observation; the manifest becomes
  version 2 with six units and 62 cases, and `tools/check_excel_evidence.py`
  rejects a bundle that lacks or fails an observation. No production module
  changed. The run of 2026-12-07 (`5f74b1b`) passed 62 cases with 70
  observations over 14 elements and scopes.
- Added one VBA house style, the formatter that writes it and the checks that
  hold it ([#210](https://github.com/danielep71/VBA-EXCEL_UI/issues/210)).
  `docs/VBA_HOUSE_STYLE.md` defines the style; `tools/reformat.py --style
  house` writes it and refuses any change to the executable tokens other than
  the label and constant renames the style defines;
  `reformat.py --equivalent BASE_DIR NEW_DIR` proves two trees differ only as
  the style allows; and the *house-style rules* check
  (`tools/vba_house_rules.py`) fails on what rewriting cannot settle, with a
  failing and a passing fixture for each rule.
- **Certified on Excel 16.0 build 20527, 64-bit (2026-11-27).** Release
  certification now verifies the exact mandatory case inventory
  ([#42](https://github.com/danielep71/VBA-EXCEL_UI/issues/42),
  `ICR-UI-112-P2-06`). **tools/certification-manifest.json** lists the
  mandatory cases in run order; a missing, duplicate, unexpected or unfinished
  case gives `FAIL | INCOMPLETE` even when every assertion passed. The
  certification self-test and the ownership checks run once, first, as
  isolated units, and the interactive runners are documented as not release
  certification. The gate gains the **certification manifest** check, and
  `tools/check_excel_evidence.py` rejects a bundle without the case inventory.
  No production module changed. The run of 2026-11-27 (`371cede`) passed all
  54 cases with `inventory=OK`.
- Added a limit on the length of a changelog version section
  ([#231](https://github.com/danielep71/VBA-EXCEL_UI/issues/231)). The
  release workflow publishes the section as the release body, which GitHub
  refuses above 125,000 characters, so the **release state** check fails
  above 100,000; this section was condensed from 133,490 characters to fit,
  and the detail stays in the issues and pull requests it cites.
- Added the **VBA syntax** check (`tools/vba_syntax.py`)
  ([#203](https://github.com/danielep71/VBA-EXCEL_UI/issues/203)). It reads
  every module under VBA7 x64, VBA7 x86 and legacy x86 and fails on unbalanced
  parentheses, unpaired blocks, more than 24 line continuations, a procedure
  that reaches 64 KB of active code, a `LongPtr` assigned to a `Long` under
  x64, and a mistyped `ByRef` argument, with a failing and a passing fixture
  for each rule. It does not replace **Debug → Compile VBAProject** on Excel.
- **Certified on Excel 16.0 build 20527, 64-bit (2026-11-27).** Release
  certification now judges cleanup against a baseline of the Excel host it
  owns ([#35](https://github.com/danielep71/VBA-EXCEL_UI/issues/35),
  `ICR-UI-112-P2-05`; the quiet-update handoff of
  [#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26)). Before the
  first unit it records the open windows, the application and window display
  properties, each title bar and frame registry entry, the active window and
  its Ribbon; on exit every difference is a finding with both values, and any
  finding gives `cleanup=FAILED`. What it cannot compare is listed as
  unverified, never as clean. `tools/check_excel_evidence.py` rejects
  `cleanup=OK` with a finding or without a comparison. No production module
  changed. The run of 2026-11-27 (`d79586b`) gave `cleanup=OK` with 15
  comparisons.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-17).** Added
  **tools/Check-EXCEL_UI.ps1** and **tools/Check-EXCEL_UI.cmd**
  ([#197](https://github.com/danielep71/VBA-EXCEL_UI/issues/197)): one command
  runs certification, every default `Test_EXCEL_UI_Run*` runner, the demo
  cleanup checks, two timed demo builds and the demo title-bar check, and
  writes one bundle with a log per step and a final `RESULT:` line. It never
  changes the Trust Center, the registry or a Trusted Location, and closes only
  the Excel instances it started. The supported API is unchanged.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-11-27).** Added
  `-Unattended` to **tools/Check-EXCEL_UI.ps1** and
  **tools/Certify-EXCEL_UI.ps1**
  ([#206](https://github.com/danielep71/VBA-EXCEL_UI/issues/206)). Each Excel
  instance the script starts opens its workbook under
  `msoAutomationSecurityLow`, no other instance is touched, and no step waits
  for input; the evidence records the setting. `tools/Check-EXCEL_UI.cmd`
  passes the switch itself. The supported API is unchanged.
- Added **tools/release.py** and the **Release** workflow. On a pushed `v*`
  tag it checks the tag, `VERSION`, the changelog section and the required
  check on the tagged commit, builds source archives and `SHA256SUMS`,
  publishes the release with the changelog section as its notes and verifies
  what it published. Excel certification stays manual. The workflow has not
  run yet: it runs only once it reaches `main` with this release (#162).
- Added the **branch coverage** check (#159): every Dependabot ecosystem needs
  one entry for the default branch and one for the open release, and CodeQL
  must run on `main` and on pull requests to `main` and `release/**`.
- Added the **OpenSSF Scorecard** workflow, which scores `main` weekly and on
  push. It starts once it reaches `main` with this release (#156).
- Held the documentation to the repository (#160): a **documented commands**
  check fails on a documented tool, option or parameter that does not exist;
  the module tables of `INSTALLATION.md` are generated from
  `tools/vba-projects.json` by `tools/render_docs.py`; and the **module
  inventory** check reads the production set and import order from that
  manifest.
- Added the demo cleanup harness `Demo_Test_RunCleanupChecks` in the new
  **M_DEMO_CLEANUP_TESTS** module
  ([#71](https://github.com/danielep71/VBA-EXCEL_UI/issues/71)). **Checked on
  Excel 16.0 build 20430, 64-bit (2026-11-06):** all 14 scenarios and 89
  checks passed. The supported API is unchanged.
- Added `UI_TryGetActiveFramePair` and `UI_InternalInjectFramePairFault` to
  **M_EXCEL_UI_TITLEBAR**, with a four-branch case that reaches the refusal
  branch through the seam. Two `[project-public]` lines; `[supported]` is
  unchanged.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-17).** Added
  `UI_InternalSimulateFrameGenerationReuse` and `UI_InternalTryReadFrameState`
  to **M_EXCEL_UI_TITLEBAR**
  ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)). They replace
  `UI_InternalSimulateFrameHandleReuse`, so the regression keeps the numeric
  hWnd and changes only the window generation. The supported API is unchanged.
- Added `UI_InternalInjectQuietUpdateFault` to **M_EXCEL_UI_RUNTIME**, a
  one-shot seam for a failed entry read, an ineffective write or a failed
  readback, and a six-branch quiet-scope regression case that uses it. This is
  a `[project-public]` change, not a supported API change.
- Added installation and release documentation: **INSTALLATION.md**, the new
  **RELEASING.md**, and the governance documents and `.editorconfig` with the
  release branch's enforced policies.
- Added the public API contract (**tools/vba_api.py**,
  **tools/public_api_manifest.txt**). Every `Public` declaration becomes one
  normalized line; `[supported]` is the facade covered by Semantic Versioning,
  `[project-public]` the same-project helpers and seams, and
  `[baseline vX.Y.Z]` the facade at the last release. Conditional declarations
  are folded across compilation arms, each arm records its effective predicate,
  and a disagreement or an overlap between arms is reported. The **supported
  API declaration** check requires a Semantic Versioning statement whenever
  the facade differs from the baseline, and `tools/vba_api.py --selftest`
  covers every kind of change with fixtures.
- Added a root **VERSION** file, **tools/wiki_badges.py** and the **Wiki
  badges** workflow, which check that every wiki content page carries one
  `wiki_tracks` badge agreeing with `VERSION`, on push, on pull request and on
  a schedule, with fixtures in the gate.
- Added the **markdown escapes** and **private review denylist** checks, with
  fixtures, so escaped Markdown and private review documents cannot be
  committed.
- Added a `v*` tag trigger to the static checks, and a workflow pin policy:
  every `uses:` must name a full commit SHA with an exact version comment,
  with fixtures for each way a pin can be wrong.
- Added the account of the three SHAs of a release (pull-request head, merge
  commit and tag) to **CONTRIBUTING.md**.
- Added Windows workbook tools (#128): `tools/Sync-EXCEL_UI-VBA.ps1`,
  `tools/Export-EXCEL_UI-VBA.ps1` with `tools/compare_vba_export.py`,
  `tools/Certify-EXCEL_UI.ps1` with `tools/check_excel_evidence.py`, and the
  advisory `tools/check_vba_calls.py`. The gate gained a **VBA project
  manifest** check. None of these tools replaces compiling and certifying in
  Excel.

### 🔧 Changed

- `VERSION` is `1.1.3`, and the header `VERSION` field of every `src/`,
  `test/` and `demo/` module names it
  ([#36](https://github.com/danielep71/VBA-EXCEL_UI/issues/36)). `M_DEMO_CLEANUP_TESTS` gained the field it lacked. The
  release-state check of `tools/check_repo.py` now fails when a module has no
  `VERSION` field, has more than one, or names a release other than the root
  `VERSION`; `UPDATED` and `HISTORY` dates are not read. The Dependabot entries
  for `release/v1.1.3` are removed, as the branch-coverage check requires once
  `VERSION` names that release.
- `RELEASING.md` now binds the Excel certification to the release tag
  ([#46](https://github.com/danielep71/VBA-EXCEL_UI/issues/46)). Section 9 runs
  `tools/release.py evidence` on the local tag before it is pushed, section 11
  uploads the five evidence files to the GitHub Release and declares each one
  to `verify-published` from the checksum file the command wrote, so no hash is
  copied by hand. A tag may follow the certified commit only by documentation
  changes, which the manifest lists; `docs/EXCEL_CERTIFICATION.md` states the
  same rule.
- `main` now follows the open release branch before the release: whenever
  `release/vX.Y.Z` moves, I merge it into `main` in a pull request, so `main`
  runs the current workflows and tooling. A release is its `v*` tag, not the
  head of `main`. Before each alignment I merge `main` back into the release
  branch, so the alignment pull request is up to date.
  [docs/GOVERNANCE.md](docs/GOVERNANCE.md#base-branch) and
  [RELEASING.md](RELEASING.md) state the rule.
- [RELEASING.md](RELEASING.md) now asks for a documentation-diff checklist in
  the release pull request: each behavior change of the release, with the
  README, INSTALLATION, Wiki page, module header and changelog text that
  describes it ([#48](https://github.com/danielep71/VBA-EXCEL_UI/issues/48)).
  The changelog step also forbids calling a P1 or P2 issue fixed before its
  acceptance criteria, regressions, exact-head review and Excel certification
  are complete. The review finding crosswalk states were checked against the
  issues on 2026-12-10 and are unchanged.
- The call checker's repository test now fails on any defect. It used to
  accept the unassigned demo button of
  [#129](https://github.com/danielep71/VBA-EXCEL_UI/issues/129) while `main`
  still held the old demo; `main` now follows the release branch, which
  fixed it.
- **Certified on Excel 16.0 build 20527, 64-bit (2026-12-07).** Moved the
  twelve VBA modules to the house style
  ([#210](https://github.com/danielep71/VBA-EXCEL_UI/issues/210)) with
  `python3 tools/reformat.py --style house --write`. Besides layout, comments
  and label renames, every procedure gained the header fields the style asks
  for, `Const PROC_NAME` became the first declaration of each `DECLARE`
  section (a bare name stays only under a comment that says it is
  deliberate), and each `Select Case` without `Case Else` gained an empty one.
  `python3 tools/reformat.py --equivalent BASE_DIR NEW_DIR` reports no other
  difference between the release branch before and after the change.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-17).** Split
  `test/M_EXCEL_UI_REGRESSION_TESTS.bas` into `M_EXCEL_UI_TEST_HARNESS` and one
  module per suite (`RUNTIME`, `SNAPSHOT`, `TITLEBAR`, `CERTIFICATION`)
  ([#90](https://github.com/danielep71/VBA-EXCEL_UI/issues/90)). Procedures
  moved byte for byte, and every `Test_EXCEL_UI_Run*` runner keeps its name and
  cases. Remove `M_EXCEL_UI_REGRESSION_TESTS` from a development workbook
  before importing the new modules: both declare the same runners.
- The **review finding crosswalk** check now rejects an ambiguous disposition,
  a wrong *Review* column and a renumbered row whose issue or state differs
  from its current row (#48).
- **Repository and module checks** now runs on a pull request to any base;
  **Sync issue labels** starts a push run only on `main` and `release/**`; and
  the **branch coverage** check fails when those triggers drift (#188).
- Narrowed the supported Office bitness to 64-bit: I have no 32-bit host, so
  32-bit Office is not certified. The 32-bit declarations stay and the gate
  still checks every compilation branch (#51).
- While a release branch is open, every change targets it and reaches `main`
  with the certified release; only urgent CI, security and dependency fixes go
  to `main` first (#155).
- Replaced the issue templates with issue forms, and the labels with a
  versioned catalogue (`.github/labels.json`) that **Sync issue labels**
  applies and **Detect issue-label drift** checks; **Issue triage** reports
  open issues that break the rules in
  [docs/ISSUE_LABELS.md](docs/ISSUE_LABELS.md) (#86).
- Corrected the demo template and sheet-reset cleanup (#71) so saved errors do
  not re-enter their own handlers, and reset re-protects only a sheet it
  unprotected. Checked with `Demo_Test_RunCleanupChecks` on Excel 16.0 build
  20430, 64-bit (2026-11-06). Reset is still destructive, not transactional.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-14).** The title-bar
  refusal cases now prove that a refused call leaves the active frame's
  `GWL_STYLE` untouched
  ([#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45)), with two new
  cases in the `TitleBarSdiIdentity` unit.
  [docs/EXCEL.md](docs/EXCEL.md#certification) maps each
  scenario to its cases. The restore-time Window/hWnd mismatch has no seam; it
  occurs only when Windows reuses a closed frame's handle.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-14).** The title-bar
  cases restore the frame they hide on every exit and fail when they cannot
  ([#66](https://github.com/danielep71/VBA-EXCEL_UI/issues/66)). With the
  v1.1.2 fallback restored, `Test_EXCEL_UI_RunTitleBarOnly` now fails at
  `CaptionlessBaseline.ShowReportsSuccess` and Excel stays usable, instead of
  hanging. `TST_WaitUI` is a fixed delay capped at five seconds, and the gate
  rejects a discarded restoration result. `tools/make_titlebar_mutant.py`
  writes the #6 negative control; [CONTRIBUTING.md](CONTRIBUTING.md) describes
  how to run it. That run has not been performed.
- **Certified on Excel 16.0 build 20527, 64-bit (2026-11-27).** Added the
  complete-caption regressions for
  [#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6): the readers, and
  show through `UI_ShowExcelUI` and `UI_SetExcelUI_WithResult`, must require
  both `WS_BORDER` and `WS_DLGFRAME` from every partial or empty baseline and
  leave unrelated bits unchanged. `tools/make_titlebar_mutant.py` gained
  `--variant fallback|reader|readbacks|anybit`; none of these controls has been
  run on Excel, and `tests/test_make_titlebar_mutant.py` checks them against a
  model of the show decision.
- Strengthened the static VBA analysis (#31) and hardened the formatter (#52)
  with independent defect fixtures. These are tooling checks; they do not
  establish Excel runtime results.
- Moved the active-frame identity rule into `UI_TryGetActiveFramePair`, which
  `M_EXCEL_UI_SNAPSHOT` and `UI_TryGetActiveTitleBarHwnd` now share; no
  signature or manifest line changed.
- Removed both independent review archives from `docs/`; the issues are the
  public record, and the private-review denylist covers the whole family. The
  archives remain at the `v1.1.1` and `v1.1.2` tags. The review identifiers
  they define are resolved by the crosswalk below.
- Pinned every Action to a commit SHA with its exact version beside it, and set
  `persist-credentials: false` on the wiki checkout. Dependabot updates (#98)
  have since moved the pins to checkout v7.0.1 and setup-python v7.1.0.
- **tools/public_api_manifest.txt** now records the complete normalized
  declaration of each public member, and the public API check diffs them
  section by section and names `tools/vba_api.py --write` as the way to record
  an intended change. Arm-structure fixtures now name and compare only the
  member under test.
- Rebuilt **.gitignore** as a source-first policy; the hygiene gate reads the
  Git index, fails on a tracked Office binary or lock file, and fails when
  `.gitignore` hides a tracked authoritative file.
- Rebuilt the pull-request, bug-report and feature-request templates around
  exact source identity, acceptance criteria, compatibility and Excel evidence.
- Moved the Excel evidence contract into `.github/excel-evidence-policy.json`
  ([#158](https://github.com/danielep71/VBA-EXCEL_UI/issues/158)), which
  `tools/Certify-EXCEL_UI.ps1` and `tools/check_excel_evidence.py` both read;
  a test fails when they or
  [docs/EXCEL.md](docs/EXCEL.md#certification) disagree with it.
  The bundle format is unchanged.
- Replaced the separate static-check commands with one entry point,
  **tools/verify.py**
  ([#154](https://github.com/danielep71/VBA-EXCEL_UI/issues/154)), which runs
  every check in one declared order and prints one result line per check.
  Both jobs of the static-checks workflow run it.

### 🐛 Fixed

- *Keep milestones issue-only* starts again on pull-request events
  ([#232](https://github.com/danielep71/VBA-EXCEL_UI/issues/232)). GitHub
  blocks `pull_request_target` on public repositories by default, and every
  run on that event had ended in `startup_failure` since 2026-12-07. The
  workflow now triggers on `pull_request` with the same types. A pull request
  from a fork or from Dependabot runs with a read-only token, so its run
  reports a warning instead of failing and the daily scan removes the
  milestone. `docs/ISSUE_LABELS.md` and `SECURITY.md` describe the trigger.
- `tools/wiki_badges.py` reads the wiki revision from a linked Git worktree
  as well as from a clone
  ([#53](https://github.com/danielep71/VBA-EXCEL_UI/issues/53)). It accepted
  only a `.git` directory, so a worktree, whose `.git` is a file, passed with
  the revision `(not a Git working copy)`. The new `--require-revision` option
  fails a run whose wiki commit cannot be read, and the *Wiki badges* workflow
  uses it, so a result that cannot name its wiki commit is not release
  evidence. The self-test builds a clone and a linked worktree and checks
  both. Tooling only; no Excel run is needed.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-14).** The truncation
  marker of a failure list that cannot grow is written in place through the
  caller's `Variant` ([#277](https://github.com/danielep71/VBA-EXCEL_UI/issues/277)).
  `UI_RuntimeMarkFailureListTruncated` copied the list into a local `String`
  array and back, two full allocations under the memory pressure that had just
  stopped the list from growing, so the marker could be lost and the list look
  complete. `TST_Case_FailureAccumulatorDegradesSafely` now also marks a
  one-slot `Variant()` list, which the old copy could not take. The README and
  the module header describe the in-place write. Certification on
  `2644f45` passed with all 63 cases of the six units.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-13).** `UI_SetExcelUI_WithResult`,
  `UI_CaptureExcelUIState_WithResult` and `UI_ResetExcelUIToSnapshot_WithResult`
  no longer loop when the caller's `FailureList` variable cannot take the list
  ([#276](https://github.com/danielep71/VBA-EXCEL_UI/issues/276)). Each one
  published its list in its exit path with its error handler still active, and
  the handler resumed at the same copy, so a `FailureList` declared `As String`
  made the call loop forever once a failure was recorded. The list is now
  copied by the new `UI_RuntimePublishFailureList`, which never raises. A copy
  that fails leaves the caller's variable as it was, and the call returns
  `False` and counts one more failure. A `FailureList` declared `As Variant`,
  as the README examples do, behaves as before. The new certification case
  `TST_Case_WithResult_ListPublishFailure` covers a scalar and a typed `String()`
  list; the case manifest is now version 3, with 63 cases. Certification on
  `c642f0e` passed with all 63 cases of the six units.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-10).** Every button of
  the demo sheet now has its macro checked statically
  ([#227](https://github.com/danielep71/VBA-EXCEL_UI/issues/227)). The nine
  macros of the `DEMO_Btn_AddGrid` specifications were plain strings that no
  tool read; `Demo_CreateDemoSheet` now names them through the new
  `DEMO_Btn_Macro`, which returns its argument unchanged and which
  `tools/vba-projects.json` lists as a macro-name function. The call checker
  reports a new `VBA-CALL-032` when a target of `OnAction`, `OnTime`, `OnKey`
  or a macro-name function has a required parameter, and a test requires all
  eleven demo buttons to resolve to a `Public` procedure that needs no
  argument. Demo only; no production module changed. The run on `77b4eee`
  passed certification, the eight runners, both workbook compiles, the demo
  cleanup checks, two demo builds and the demo title-bar check.
- Closed the two CodeQL alerts open on `main`
  ([#246](https://github.com/danielep71/VBA-EXCEL_UI/issues/246)): the gate's
  heading-anchor rule now removes an HTML comment that spans lines or ends with
  `--!>`, and a formatter fixture gives its temporary file owner-only access.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-08).** `M_DEMO_BUILDER`
  no longer carries code that nothing runs: `DEMO_Format_OutputCell`, `DEMO_Apply_BoolValidation`,
  `DEMO_Create_Table`, `DEMO_Clear_TableBody`, `DEMO_Append_TableRow`,
  `DEMO_Create_TableSection` and `DEMO_SB_SetProgress` had no caller in any
  module, and `COLOR_HEADER`, `COLOR_SUBHEADER`, `COLOR_TABLE` and `COLOR_HELP`
  had no reader once they were gone
  ([#226](https://github.com/danielep71/VBA-EXCEL_UI/issues/226)). The members
  that only `M_DEMO_BUILDER` uses, among them `DEMO_Sheet_GetOrCreate` and
  `DEMO_Btn_Click`, are now `Private`; `COLOR_BUTTON` stays `Public` because it
  is the default fill colour of `DEMO_Btn_Add`. Demo only; no production module
  changed. The run on `41cc809` passed certification, the eight runners, both
  workbook compiles, the demo cleanup checks, two demo builds and the demo
  title-bar check.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-08).** A demo build
  that fails after creating its worksheet now makes the sheet that was active before the call active again,
  instead of leaving the neighbour Excel picks when it deletes that worksheet
  ([#225](https://github.com/danielep71/VBA-EXCEL_UI/issues/225)). The header
  of `DEMO_Sheet_BuildTemplate` now states who owns the active sheet and the
  selection on success and on failure; scenarios S13 and S42 of
  `Demo_Test_RunCleanupChecks` check the restored sheet, and the gate's demo
  cleanup fixtures reject a failure path without it. Demo only; no production
  module changed. The run on `9965bc1` passed certification, the eight
  runners, both workbook compiles, the demo cleanup checks, two demo builds
  and the demo title-bar check.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-08).** Building the
  demo sheet can no longer stop on its own click feedback:
  `Demo_CreateDemoSheet` plays it through `DEMO_Btn_PlayFeedback`, which
  absorbs a failed effect, like every other demo action, and `DEMO_Btn_Click`
  exits quietly when the active sheet is not a worksheet
  ([#224](https://github.com/danielep71/VBA-EXCEL_UI/issues/224)). Demo only;
  no production module changed. The run on `3df1a80` passed certification, the
  eight runners, both workbook compiles, the demo cleanup checks, two demo
  builds and the demo title-bar check.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-07).** The demo builder
  no longer deletes a sheet it created while confirmation prompts may be on,
  and no longer leaves `DisplayAlerts` changed without saying so
  ([#223](https://github.com/danielep71/VBA-EXCEL_UI/issues/223)).
  `DEMO_Sheet_DeleteOwned` skips the `Delete` when it could not turn the alerts
  off, writes the setting back whenever it wrote it, and names each failed step
  in the original error. No test seam reaches these branches; the run on
  `197cb87` passed every check, including the demo cleanup checks.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-07).** A printer driver
  that cannot lay out a sheet now makes scenarios S45-S48 of the demo cleanup
  checks a skip, not an unexpected error
  ([#199](https://github.com/danielep71/VBA-EXCEL_UI/issues/199)). Only error
  1004 from the page-break statements is a skip; any other error is still a
  failure. A skip is not a pass: the summary reads `INCOMPLETE`, and
  `tools/Check-EXCEL_UI.ps1` ends with `RESULT: INCOMPLETE` and exit code 3.
  Scenario S49 injects both errors, so the skip path runs on any host.
- Fixed the public API gate normalizing white space inside string literals
  ([#47](https://github.com/danielep71/VBA-EXCEL_UI/issues/47)), so an
  `Optional` default or a `Public Const` that changed only in its spaces
  passed. White space is now collapsed only outside literals and bracketed
  identifiers, also where conditional arms are folded and predicates compared.
  The API self-test grows from 40 to 67 rules. Tooling only.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-14).** Documented and
  tested how diagnostics degrade when the first `FailureList` entry cannot be
  allocated ([#38](https://github.com/danielep71/VBA-EXCEL_UI/issues/38),
  `ICR-UI-112-P3-04`): `FailureCount > 0` with an `Empty` list means that
  entry could not be stored, and a count above the number of entries means the
  list is truncated. The accumulator now also resets a non-array buffer to
  `Empty`. A new seam, `UI_InternalInjectFailureListFirstAllocationFailure`,
  drives a certification case. The README example no longer loops up to
  `FailureCount`, which raised on an `Empty` or shortened list. The
  `[supported]` facade is unchanged.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-06).** Ribbon snapshot
  restore now fails closed instead of applying the captured value to whichever
  window is active
  ([#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23),
  `ICR-UI-112-P1-01`). Capture records the window the Ribbon was read from;
  restore writes only while that window is open and active, compared by
  `Window.hWnd`, and otherwise reports a `Ribbon | …` failure, writes nothing
  and activates no window. No public signature changes.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-06).** Release
  certification now shows the failure count and list of a failed
  structured-result assertion, and releases a snapshot a failed unit left
  behind, so one failed case no longer reads as every later unit failing
  ([#135](https://github.com/danielep71/VBA-EXCEL_UI/issues/135)). The leak
  still fails cleanup; a snapshot that existed before certification is still
  refused, never cleared.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-17).** Release
  certification no longer reports a verdict from a record it could not
  complete ([#50](https://github.com/danielep71/VBA-EXCEL_UI/issues/50),
  `ICR-UI-112-P3-03`). Units and skips are recorded through one path that
  publishes the count only after every field is stored; an entry that cannot
  be stored makes the run `FAIL | INCOMPLETE`, and the evidence records
  `recording`, which `tools/check_excel_evidence.py` checks. The `[supported]`
  facade is unchanged.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-06).** A demo button
  created without a macro no longer names the missing
  `DEMO_DEMOButton_NotAssigned`; it has no macro, so clicking it does nothing
  ([#129](https://github.com/danielep71/VBA-EXCEL_UI/issues/129)).
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-14).** The demo
  builder's fast mode no longer leaks Application state after a partial entry
  or a failed restoration
  ([#70](https://github.com/danielep71/VBA-EXCEL_UI/issues/70)): it owns only
  the settings it changed, attempts every restoration and reports each
  failure. Scenarios S15-S30 cover each write.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-14).** The demo
  check-box helpers now reach ActiveX check boxes as well as Forms ones
  ([#73](https://github.com/danielep71/VBA-EXCEL_UI/issues/73)), refuse a
  mixed state and any other control with a diagnostic, and moved to
  `M_DEMO_BUILDER` as `DEMO_CB_TryGetState` and `DEMO_CB_TrySetState`.
  Scenarios S31-S34 cover them.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-14).** The demo
  template checks its sheet name and layout inputs before it resets an
  existing worksheet, and deletes a worksheet it created when it fails later
  ([#74](https://github.com/danielep71/VBA-EXCEL_UI/issues/74)). Rebuilding an
  existing worksheet remains destructive once the inputs are valid. Scenarios
  S35-S44 cover it.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-17).** The demo's
  title-bar read captures `Err.LastDllError` right after its
  `GetWindowLong[Ptr]` call
  ([#144](https://github.com/danielep71/VBA-EXCEL_UI/issues/144)), and the
  **WinAPI error capture** check now covers `demo/`.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-17).** Building the demo
  sheet no longer makes Excel query the printer driver for page breaks
  ([#187](https://github.com/danielep71/VBA-EXCEL_UI/issues/187)). A rebuild
  keeps manual page breaks; `DEMO_Sheet_Reset` still removes them by default.
  Scenarios S45-S48 cover both and need a default printer whose driver can lay
  out pages (see #199).
- Fixed the active title-bar frame being trusted without the host agreeing it
  is active: the Window/hWnd pair is now compared with `Application.hWnd` and
  refused when they disagree. This narrows an SDI activation race without
  closing it, and no retry is attempted. Reported on
  [#63](https://github.com/danielep71/VBA-EXCEL_UI/pull/63).
- **Title-bar Window/hWnd identity is now paired and retained**
  ([#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45),
  [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)). Registry slots
  keep the Excel Window as their generation token and discard a slot whose
  window no longer owns the stored handle.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-17).** The
  recycled-handle regression keeps the numeric hWnd unchanged
  ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32),
  `ICR-UI-112-P2-02`): `TST_Case_TitleBarSameHwndGenerationReuse` gives a slot
  to another window generation and fails when any stored state crosses to it.
  Its negative control has not been run on Excel.
- **Certified on Excel 16.0 build 20527, 64-bit (2026-11-27).** A title bar is
  visible only when the complete `WS_CAPTION` mask (`WS_BORDER` and
  `WS_DLGFRAME`) is set
  ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)); one bit alone no
  longer counts. Show uses a stored baseline only when it carries the complete
  mask, otherwise the full owned frame merged into the live style, and returns
  `False` with a `TitleBar` diagnostic when the readback lacks the mask. The
  demo and the test harness use the same rule. The supported API is
  unchanged.
- Fixed four public destructive runners clearing a snapshot they had just
  refused because it belonged to the caller
  ([#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43)).
- Fixed the quiet-update scope recording an attempted change as an achieved
  one ([#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26)). It now
  claims ownership of `ScreenUpdating` only when a readback confirms the
  suppression, so a refused or ignored write leaves the caller's setting
  alone, and both `ByRef` outputs are set before anything fallible runs.
- Repaired the 669 backslash escapes in the two review archives then in
  `docs/` without changing anything else.
- Fixed the escaped-Markdown check's fence handling and case-sensitive
  denylist, and made its findings list the exact sequences.
- Fixed the static gate: a check that raises is now a finding instead of a
  successful exit, a missing `VERSION` no longer stops the run, and a
  directory no longer satisfies a required file.
- Fixed the public API gate seeing only added and removed members: a
  reordered parameter, a `ByVal` turned `ByRef`, a changed type or default or
  a renumbered enum member now fails it
  ([#47](https://github.com/danielep71/VBA-EXCEL_UI/issues/47)).
- Fixed the hygiene gate failing on correctly ignored local files, and made it
  report tracked files that the ignore rules hide.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-06).** Title-bar
  WinAPI failures now report the error their own call left
  ([#27](https://github.com/danielep71/VBA-EXCEL_UI/issues/27),
  `ICR-UI-112-P3-05`), for example
  `GetWindowLongPtrA failed; operation=read GWL_STYLE; LastDllError=1400; hWnd=<h>`.
  The new seam `UI_InternalInjectWindowStyleFault` adds one `[project-public]`
  line, and the **WinAPI error capture** check rejects a late capture.
- Fixed the Markdown scanner behind the link, escape and documented-command
  checks misreading fenced code blocks inside list items
  ([#150](https://github.com/danielep71/VBA-EXCEL_UI/issues/150)); list items
  now end where CommonMark 0.31.2 and GitHub end them.

### 📖 Documentation

- Reviewed the headers of every `src/`, `test/` and `demo/` module against the
  v1.1.3 behavior (#36). They now name the members and modules each one calls,
  state which failures are raised, logged or suppressed, list every public
  runner and entry point, and record the limitations #22 leaves in the demo:
  sync replaces the check-box selection, the demo does not show a partial
  result, and the exported source holds no `ThisWorkbook` code. The headers
  and the README also said that writing the truncation marker copies the
  failure list and can fail; since #277 the marker is written in place. Only
  comments changed; no VBA statement did.
- The README, INSTALLATION and CONTRIBUTING describe v1.1.3 as the current
  release instead of the state of `release/v1.1.3` (#36). The README adds a
  v1.1.3 section under *Release status*, counts 63 cases in its regression
  badge, and states that #45 and #32 are closed; the release boundaries in
  INSTALLATION compare v1.1.2 with v1.1.3.
- The review finding crosswalk, the release-blocker status and the
  INSTALLATION release boundaries record #23 and #36 as closed, and the Ribbon
  measurement note says the fail-closed restore ships in v1.1.3.
- The review finding crosswalk records #38 as closed: the Wiki states the
  failure-list degradation contract, including that an `Empty` list with a
  positive count means a failed first allocation only when `FailureList` was
  passed.
- The README, INSTALLATION, CONTRIBUTING and the title-bar headers describe the
  complete-mask rule for a title bar, `(style And WS_CAPTION) = WS_CAPTION`
  ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)).
- Brought the review finding crosswalk, the erratum to v1.1.2 and the
  release-blocker tables up to date with the issue states of 2026-11-15 and
  2026-12-07 (#48). Every disposition starts with its issue's state, and the
  README carries an erratum to its v1.1.2 release notes: #43 corrected the
  self-test at `32baef384ee306082483ea5dcaf40abfe3224118`.
- Reviewed the Wiki against the final README and INSTALLATION (#48). Wiki
  commit `5731badb0039dd0991f15b5174b125974a252c79` states the Ribbon restore
  exception, that `ScreenUpdating` is restored only after a confirmed
  suppression (#26), that the failure-list contract applies when you pass
  `FailureList` (#38, #276), the import order and the v1.1.3 compatibility
  note; the badge gate passes there (#53). The README states that v1.1.3
  closes #32 and documents when the three setters and capture refuse to write:
  no active window, or an `Application.hWnd` that names another frame than
  `Application.ActiveWindow.hWnd`. INSTALLATION lists the
  `FailureList` type and the quiet-update readback among the upgrade notes.
- `docs/GOVERNANCE.md` states when a merge of `main` into the release branch
  needs no new automated review: only when its diff against the release branch
  is empty (#189).
- Corrected the Markdown documents against the repository, its tooling and the
  issue states (#175, #176, #177, #178), and the commentary of
  `tools/check_repo.py`, `tools/reformat.py`, `tools/wiki_badges.py` and the
  workflows that overstated what they prove.
- Gave reference material its own documents (#157):
  `docs/VBA_HOUSE_STYLE.md`, `docs/GOVERNANCE.md` and
  `docs/REPOSITORY_STRUCTURE.md`; `CONTRIBUTING.md` keeps the contributor
  workflow and links to them. Removed the v1.1.3 implementation sequence,
  which had drifted from the issues it copied.
- Added a weekly, non-blocking check of every external link in the tracked
  Markdown files (#85).
- Shortened the pull-request template from 348 to 199 lines without changing
  any verification table (#89), and corrected what it says the manifest gate
  proves and does not prove.
- Wrote my decisions and responsibilities in first person in the contributor
  and release documents, and replaced the `.gitattributes` renormalization
  recipe with one that can be inspected and undone (#88).
- Documented what a wiki track badge claims and the order of the release
  window (bump `VERSION`, re-badge the wiki, then freeze); that Markdown is
  edited as text; and that the private v1.1.2 review is cited by finding
  identifier only.
- Separated three promises in **README.md**, **CONTRIBUTING.md** and the
  pull-request template: compatibility of the `[supported]` facade, deliberate
  `[project-public]` changes, and deployment of all four `src/` modules
  together.
- Rebuilt **CODE_OF_CONDUCT.md**, **SECURITY.md** and **INSTALLATION.md** for
  this project. INSTALLATION is the four-module deployment and upgrade guide,
  with a current-release boundary section; no document presents hidden Excel
  UI as a security boundary.
- The issue and pull-request templates distinguish static analysis from Excel
  execution, refuse evidence from another source state, and keep private
  material out.

### 🔐 Security

- Pinned every Action to an immutable commit and enforced the pin policy in the
  gate, so a compromised upstream tag cannot reach this repository unchanged.
- Hardened continuous integration (#76, #77, #78): no persisted checkout
  token, job time limits, cancelled superseded runs, an exact Python on a fixed
  runner image, Dependabot for the pinned Actions, CodeQL for the tooling and
  workflows, and actionlint.
- Versioned the rulesets in `.github/rulesets/` (#87) and the other repository
  settings in `.github/repository-settings.json` (#161); the daily **Ruleset
  drift** workflow fails when a live ruleset or setting differs.
- Documented the fixed Ribbon command surface, the native title-bar trust
  boundary, ignored secret material, and the isolation a future self-hosted
  Excel runner would need.

### ✅ Validation

The `release/v1.1.3` branch passes `python3 tools/verify.py --ci`, the single
command that runs every static check in one declared order. The run below is
from 2026-12-07:

~~~text
python3 tools/verify.py --ci

PASS     check-repo
PASS     reformat
PASS     render-docs
PASS     labels
PASS     check-issues
PASS     unittest
PASS     ruff
PASS     mypy
RESULT: PASS | checks=8 passed=8 failed=0 skipped=0
~~~

Its first step is the static gate, `python3 tools/check_repo.py`, which prints
one line per check. Each policy that could silently accept everything carries
its own fixtures, and `tools/reformat.py --selftest`, `tools/vba_api.py
--selftest` (67 rules) and `tools/wiki_badges.py --selftest` pass alongside
the gate. The API contract gate was also exercised by mutation: a `ByVal`
turned `ByRef`, a dropped `Optional`, a changed enum value, default, parameter
name or return type, a divergent or deleted `#Else` arm and an overlapping
`#If Win64` declaration each produced a finding, and a regenerated manifest
still fails until the changelog declares the release type.

This is **static validation**, not release certification:

- hosted static checks are not an exact-source certification of a release head;
- hosted static checks do not execute Excel or VBA;
- the Excel certification of the final v1.1.3 head is recorded below, under
  *Final head certification*;
- no claim is made for Win32 or Office 32-bit runtime execution, and none is
  planned (#51).

#### Excel runtime evidence

Static checks do not execute the Excel behavior under test; each entry above
names the Excel run that checked or certified it.
`Test_EXCEL_UI_RunReleaseCertification` passed on candidate heads on Excel
16.0, 64-bit, Windows 11 10.0.26200: build 20430 on 2026-11-06 (`e43837d`,
`fdaf91b`, `ea50bfc` and `02965d7`, with
`RESULT: PASS | COMPLETE | units=3 failed=0 skipped=0 cleanup=OK`), 2026-11-14
and 2026-11-17, and build 20527 on 2026-11-27 and 2026-12-07 (`5f74b1b`, six
units and 62 cases). `tools/check_excel_evidence.py` accepted each evidence
folder, and the VBA export of `fdaf91b` matched its commit
(`RESULT=PASS; modules=5; differences=0; binding=VERIFIED`, #128).

Ten throwaway variants tested the corrections of #43, #26, #45, #32 and #6;
none was committed. Eight failed at the assertion that guards their
correction. The #32 variant also changed the numeric hWnd, so it was not a
valid same-hWnd control, and the same-hWnd regression that replaced it passed
on 2026-11-17. The #6 variant hung Excel until #66 bounded the title-bar
cases; the bounded rerun of 2026-11-14 failed at
`CaptionlessBaseline.ShowReportsSuccess`, restored the frame and left Excel
usable. The mutant variants added later for #6 and #32 were checked against
models, not run on Excel.

These runs are runtime evidence for candidate heads; the final head is
certified below. 32-bit Office is not certified (#51). Disposable source
belongs in `/.mutation-scratch/`.

#### Final head certification

On 2026-12-16 `tools/Certify-EXCEL_UI.ps1 -Unattended` certified the final
release head `76db32c07567abf2eb101de8ff5863106893417e` (tree
`2c23d4b18c9bee04a60f947b5802030a6f3a329d`) from a clean checkout, on Excel
16.0 build 20527, 64-bit, Windows 11 Enterprise 10.0.26200 build 26200.9974
([#49](https://github.com/danielep71/VBA-EXCEL_UI/issues/49)):

~~~text
RESULT: PASS | COMPLETE | units=6 failed=0 skipped=0 cleanup=OK
~~~

`tools/check_excel_evidence.py` accepted the bundle: 63 cases of six units
under manifest version 3, each started once and passed; 70 achieved-state
observations read back; the ten development modules of the workbook and its
VBA export match the commit. On the same day `tools/release_readiness.py`
reported `RESULT: READY` for that head: the Codex review completed on it with
no unresolved findings, no review thread was open, **Repository and module
checks** passed, and the Wiki at `9d40ec79d2ddb827f1e4623b5405fb42718e90ec`
tracked v1.1.3. Only documentation may change between this commit and the
tag; `tools/release.py evidence` checks that at the tag.

### 🔗 Compatibility

| Question | Answer |
|---|---|
| Existing VBA calls affected | None |
| Public API changed | No |
| Production modules changed | Yes — runtime, snapshot and title-bar modules; `M_EXCEL_UI` only in the exit path of its three `WithResult` functions (#276) and in comments |
| Demo modules changed | Yes — `M_DEMO_BUILDER` (#70, #71, #73, #74, #129, #187, #223, #224, #225, #226, #227); `M_EXCEL_UI_DEMO` (#70, #73, #144, #224, #227); `M_DEMO_CLEANUP_TESTS` is new (#71) and extended (#70, #73, #74, #187, #225) |
| Runtime behavior changed | Quiet-update ownership; Ribbon restore fails closed when the captured window is closed or not active (#23); title-bar WinAPI failure text names the API, the operation, `LastDllError` and the hWnd (#27); title-bar Window/hWnd identity, registry generation and show verification (#45, #32, #6); a `FailureList` the caller cannot receive is counted as a failure instead of looping (#276) |
| Workbook migration required | Replace all four production modules together; no caller-code edit |
| Developer tooling behavior changed | Yes — repository hygiene evaluates the Git index, and the public API gate now protects full declarations |
| Release type | Patch |

- No public procedure was added, removed or renamed.
- No existing parameter changed name, position, type or default.
- No enum member or value changed.
- The runtime corrections change only defective behavior. A caller that passes
  a `FailureList` it cannot receive, such as a scalar `String`, now gets
  `False` from the `WithResult` function instead of a hang; declare that
  argument `As Variant`.

### 🔎 Review finding crosswalk

Source comments, tests, this changelog and the documentation cite findings
from three independent reviews. Each review's document is withdrawn (#40), so
this table is the public resolution layer: every identifier cited anywhere in
the repository maps here to exactly one issue. Identifiers without a version
come from the v1.1.0 review, `ICR-UI-111-*` from the v1.1.1 review, and
`ICR-UI-112-*` from the v1.1.2 review. The v1.1.2 backlog renumbered several
v1.1.1 findings; the *Current v1.1.2 identifier* column gives the new number,
and both rows name the same issue. The v1.1.2 review never assigned P2 numbers
09 and 10, so its P2 rows run from 01 to 08 and then 11 and 12.

Two identifiers look alike and are different findings. `ICR-UI-111-P3-08` is
the CI supply-chain finding, renumbered as `ICR-UI-112-P3-07` (#37).
`ICR-UI-112-P3-08` is the x86 and second-build certification finding (#51).

Each disposition starts with the state of its issue: *Open*, *Reopened*,
*Closed* or *Not planned*. An open issue can already be implemented or
certified; it stays open until every acceptance criterion is met, and the rest
of the disposition names what remains. A merged implementation is therefore not
a closure. The static gate fails when a cited identifier has no row or more
than one, when a disposition starts with any other word, when the *Review*
column disagrees with the identifier, or when a renumbered row and the row it
points at name different issues or different states.

The v1.1.2 and v1.1.1 entries below still name the withdrawn review documents
(`docs/INDEPENDENT_CODE_REVIEW_V1.1.*.md`) as published. Those paths no longer
exist in the tree; use this table instead.

Dispositions are as of 2026-12-10 and are updated with the issues.

| Cited identifier | Review | Current issue | Current v1.1.2 identifier | Disposition |
|---|---|---|---|---|
| `ICR-UI-P1-01` | v1.1.0 | [#14](https://github.com/danielep71/VBA-EXCEL_UI/issues/14) | — | Closed; corrected in v1.1.1 |
| `ICR-UI-P2-01` | v1.1.0 | [#21](https://github.com/danielep71/VBA-EXCEL_UI/issues/21) | — | Closed; characterized in v1.1.1 (`docs/RIBBON_SDI_BEHAVIOR.md`); fail-closed restore continues in #23 |
| `ICR-UI-P2-02` | v1.1.0 | [#17](https://github.com/danielep71/VBA-EXCEL_UI/issues/17) | — | Closed; corrected in v1.1.1 |
| `ICR-UI-P2-03` | v1.1.0 | [#16](https://github.com/danielep71/VBA-EXCEL_UI/issues/16) | — | Closed; corrected in v1.1.1 |
| `ICR-UI-P2-04` | v1.1.0 | [#15](https://github.com/danielep71/VBA-EXCEL_UI/issues/15) | — | Closed; corrected in v1.1.1 |
| `ICR-UI-P2-05` | v1.1.0 | [#20](https://github.com/danielep71/VBA-EXCEL_UI/issues/20) | — | Closed; corrected in v1.1.1 |
| `ICR-UI-P2-06` | v1.1.0 | [#19](https://github.com/danielep71/VBA-EXCEL_UI/issues/19) | — | Closed; corrected in v1.1.1 |
| `ICR-UI-P2-07` | v1.1.0 | [#18](https://github.com/danielep71/VBA-EXCEL_UI/issues/18) | — | Closed; corrected in v1.1.1 |
| `ICR-UI-P3-03` | v1.1.0 | [#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26) | — | Closed; corrected on `release/v1.1.3` |
| `ICR-UI-111-P1-01` | v1.1.1 | [#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23) | `ICR-UI-112-P1-01` | Closed; fail-closed restore certified on Excel 16.0 build 20430 x64 (2026-11-06); README and Wiki describe it (#53, #36) |
| `ICR-UI-111-P2-01` | v1.1.1 | [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32) | `ICR-UI-112-P2-02` | Closed (v1.1.3); retained-Window generation identity merged (PR #63) and the same-numeric-hWnd regression certified on 2026-11-17 (PR #198); the v1.1.2 closure was incomplete, see the erratum below |
| `ICR-UI-111-P2-02` | v1.1.1 | [#33](https://github.com/danielep71/VBA-EXCEL_UI/issues/33) | — | Closed; corrected in v1.1.2 |
| `ICR-UI-111-P2-03` | v1.1.1 | [#34](https://github.com/danielep71/VBA-EXCEL_UI/issues/34) | — | Closed; corrected in v1.1.2 |
| `ICR-UI-111-P2-04` | v1.1.1 | [#35](https://github.com/danielep71/VBA-EXCEL_UI/issues/35) | `ICR-UI-112-P2-05` | Closed (v1.1.3); full cleanup proof certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| `ICR-UI-111-P3-03` | v1.1.1 | [#36](https://github.com/danielep71/VBA-EXCEL_UI/issues/36) | `ICR-UI-112-P3-01` | Closed |
| `ICR-UI-111-P3-07` | v1.1.1 | [#38](https://github.com/danielep71/VBA-EXCEL_UI/issues/38) | `ICR-UI-112-P3-04` | Closed; corrected and certified on Excel 16.0 build 20430 x64 (2026-11-14); the README and the Wiki state the degradation contract |
| `ICR-UI-111-P3-08` | v1.1.1 | [#37](https://github.com/danielep71/VBA-EXCEL_UI/issues/37) | `ICR-UI-112-P3-07` | Closed (v1.1.3); the tag run succeeded on `51174dc` and the release evidence names it; the CI supply-chain finding, not `ICR-UI-112-P3-08` |
| `ICR-UI-112-P1-01` | v1.1.2 | [#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23) | — | Closed; fail-closed restore certified on Excel 16.0 build 20430 x64 (2026-11-06); README and Wiki describe it (#53, #36) |
| `ICR-UI-112-P2-01` | v1.1.2 | [#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45) | — | Closed; certified on Excel 16.0 build 20430 x64 (2026-11-14) |
| `ICR-UI-112-P2-02` | v1.1.2 | [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32) | — | Closed (v1.1.3); retained-Window generation identity merged (PR #63) and the same-numeric-hWnd regression certified on 2026-11-17 (PR #198) |
| `ICR-UI-112-P2-03` | v1.1.2 | [#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6) | — | Closed (v1.1.3); bounded negative control passed (#66, 2026-11-14); the complete `WS_CAPTION` mask correction certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| `ICR-UI-112-P2-04` | v1.1.2 | [#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43) | — | Closed; corrected on `release/v1.1.3` at `32baef384ee306082483ea5dcaf40abfe3224118` |
| `ICR-UI-112-P2-05` | v1.1.2 | [#35](https://github.com/danielep71/VBA-EXCEL_UI/issues/35) | — | Closed (v1.1.3); full cleanup proof certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| `ICR-UI-112-P2-06` | v1.1.2 | [#42](https://github.com/danielep71/VBA-EXCEL_UI/issues/42) | — | Closed (v1.1.3); mandatory case inventory certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| `ICR-UI-112-P2-07` | v1.1.2 | [#46](https://github.com/danielep71/VBA-EXCEL_UI/issues/46) | — | Closed (v1.1.3); `release.py evidence` bound the certification of `76db32c` to the tag |
| `ICR-UI-112-P2-08` | v1.1.2 | [#47](https://github.com/danielep71/VBA-EXCEL_UI/issues/47) | — | Closed (v1.1.3); the v1.1.2 and v1.1.3 supported facades are identical at `398c1ec`; the comparison is repeated against the tagged head under #49 |
| `ICR-UI-112-P2-11` | v1.1.2 | [#48](https://github.com/danielep71/VBA-EXCEL_UI/issues/48) | — | Closed (v1.1.3); this crosswalk and the erratum below are part of it, and the Wiki was reviewed at `5731bad` |
| `ICR-UI-112-P2-12` | v1.1.2 | [#49](https://github.com/danielep71/VBA-EXCEL_UI/issues/49) | — | Closed (v1.1.3); readiness READY on the final head and on the tag candidate; the approval rules are deferred to #307 |
| `ICR-UI-112-P3-01` | v1.1.2 | [#36](https://github.com/danielep71/VBA-EXCEL_UI/issues/36) | — | Closed |
| `ICR-UI-112-P3-02` | v1.1.2 | [#31](https://github.com/danielep71/VBA-EXCEL_UI/issues/31) | — | Closed (v1.1.3); unresolved-call analysis and manifest resolution in the gate; tooling only, no Excel run needed |
| `ICR-UI-112-P3-03` | v1.1.2 | [#50](https://github.com/danielep71/VBA-EXCEL_UI/issues/50) | — | Closed (v1.1.3); certification fails closed when a record cannot be stored, certified on 2026-11-17 (PR #198) |
| `ICR-UI-112-P3-04` | v1.1.2 | [#38](https://github.com/danielep71/VBA-EXCEL_UI/issues/38) | — | Closed; corrected and certified on Excel 16.0 build 20430 x64 (2026-11-14); the README and the Wiki state the degradation contract |
| `ICR-UI-112-P3-05` | v1.1.2 | [#27](https://github.com/danielep71/VBA-EXCEL_UI/issues/27) | — | Closed; corrected on `release/v1.1.3`; certified on Excel 16.0 build 20430 x64 (2026-11-06) |
| `ICR-UI-112-P3-06` | v1.1.2 | [#28](https://github.com/danielep71/VBA-EXCEL_UI/issues/28) | — | Closed (v1.1.3); achieved-state verification certified on Excel 16.0 build 20527 x64 (2026-12-07) |
| `ICR-UI-112-P3-07` | v1.1.2 | [#37](https://github.com/danielep71/VBA-EXCEL_UI/issues/37) | — | Closed (v1.1.3); the tag run succeeded on `51174dc` and the release evidence names it |
| `ICR-UI-112-P3-08` | v1.1.2 | [#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51) | — | Not planned: support narrowed to 64-bit Office, the only certified bitness; the x86 and second-build finding, not `ICR-UI-111-P3-08` |
| `ICR-UI-112-P3-09` | v1.1.2 | [#52](https://github.com/danielep71/VBA-EXCEL_UI/issues/52) | — | Closed; corrected on `release/v1.1.3`; tooling only, no Excel run needed |
| `ICR-UI-112-P3-10` | v1.1.2 | [#29](https://github.com/danielep71/VBA-EXCEL_UI/issues/29) | — | Closed; corrected on `release/v1.1.3`; tooling only, no Excel run needed |
| `ICR-UI-112-P3-11` | v1.1.2 | [#53](https://github.com/danielep71/VBA-EXCEL_UI/issues/53) | — | Closed (v1.1.3); the badge gate passed at Wiki commit `5731bad` |

### 📝 Erratum to v1.1.2

Recorded on 2026-11-02 (#48). The v1.1.2 entry below is kept as published;
two of its closure claims were incomplete:

- **Recycled window handles** (`ICR-UI-111-P2-01`, [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)): v1.1.2
  invalidates a registry slot when the owned style bits contradict it, but
  equal owned bits can still let a recycled handle reuse stale state. #32 is
  reopened for v1.1.3; style equality is a consistency check, not identity.
  `release/v1.1.3` adds generation identity: each registry slot retains the
  Excel Window that owns its handle.
- **Self-test snapshot refusal** (`ICR-UI-112-P2-04`, [#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43)): the
  v1.1.2 self-test refused a pre-existing snapshot, but its unconditional
  cleanup still cleared it. Corrected on `release/v1.1.3` at
  `32baef384ee306082483ea5dcaf40abfe3224118`.

The captionless baseline (`ICR-UI-112-P2-03`,
[#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)) is not a v1.1.2
claim: the v1.1.2 entry does not list it. It is recorded here because #6 is
reopened for v1.1.3. The title-bar recovery fallback covers an all-zero
baseline, not a non-zero baseline without `WS_CAPTION`, and a visible baseline
requires the complete `WS_CAPTION` mask, `WS_BORDER` and `WS_DLGFRAME` together.
Its bounded negative control passed on 2026-11-14
under [#66](https://github.com/danielep71/VBA-EXCEL_UI/issues/66), which is
closed; the complete-mask correction is on `release/v1.1.3` and was certified
on Excel on 2026-11-27, and #6 is closed.

### ⚠️ Release-blocker status

The historical v1.1.2 entry below records what that release claimed and the
evidence available when it was published. It is not rewritten retroactively.
Post-release verification and the current public issue backlog supersede the
practical closure status of any item that has since been reopened.

#### Runtime correctness

| Issue | Required v1.1.3 outcome | Current status |
|:---:|---|---|
| [#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23) | Ribbon wrong-target restoration fails closed | Closed; certified on Excel 16.0 build 20430 x64 (2026-11-06); README and Wiki describe it (#53, #36) |
| [#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45) | Pair Excel Window and native hWnd identity defensibly | Closed; certified on Excel 16.0 build 20430 x64 (2026-11-14) |
| [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32) | Reject recycled-hWnd same-style registry collisions | Closed; same-numeric-hWnd generation regression certified on Excel 16.0 build 20430 x64 (2026-11-17) |
| [#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6) | Prevent false title-bar show success from a non-zero captionless baseline | Closed; bounded negative control passed (#66); complete caption-mask correction certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| [#66](https://github.com/danielep71/VBA-EXCEL_UI/issues/66) | Bounded title-bar mutation control that fails instead of hanging | Closed |
| [#70](https://github.com/danielep71/VBA-EXCEL_UI/issues/70) | Demo builder restores application state after partial fast-mode entry or cleanup failure | Closed; Excel harness passed 44 scenarios and 295 checks on build 20430 x64 (2026-11-14) |
| [#71](https://github.com/danielep71/VBA-EXCEL_UI/issues/71) | Demo template and sheet-reset handlers do not recatch their own re-raised errors | Closed; Excel harness passed 14 scenarios and 89 checks on build 20430 x64 (2026-11-06) |
| [#73](https://github.com/danielep71/VBA-EXCEL_UI/issues/73) | Demo checkbox helpers reach their OLE fallback for ActiveX controls | Closed; Excel harness passed 44 scenarios and 295 checks on build 20430 x64 (2026-11-14) |
| [#74](https://github.com/danielep71/VBA-EXCEL_UI/issues/74) | Demo template validates its layout inputs before resetting the worksheet | Closed; Excel harness passed 44 scenarios and 295 checks on build 20430 x64 (2026-11-14) |
| [#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43) | Preserve caller-owned snapshots across all destructive-runner refusals | Closed; implementation, regression and mutation evidence verified |

#### Certification and release assurance

| Issue | Required v1.1.3 outcome | Current status |
|:---:|---|---|
| [#35](https://github.com/danielep71/VBA-EXCEL_UI/issues/35) | Full cleanup proof | Closed; certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| [#42](https://github.com/danielep71/VBA-EXCEL_UI/issues/42) | Mandatory certification case inventory | Closed; certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| [#46](https://github.com/danielep71/VBA-EXCEL_UI/issues/46) | Exact-source certification evidence | Closed; `tools/release.py evidence` bound the certification of `76db32c` to the tag |
| [#37](https://github.com/danielep71/VBA-EXCEL_UI/issues/37) | Tag CI and immutable Action pins | Closed; the tag run succeeded on `51174dc` |
| [#47](https://github.com/danielep71/VBA-EXCEL_UI/issues/47) | Full public API contract gate | Closed; supported facade unchanged from v1.1.2 at `398c1ec`; repeated on the tagged head under #49 |
| [#48](https://github.com/danielep71/VBA-EXCEL_UI/issues/48) | Accurate v1.1.2/v1.1.3 closure documentation | Closed; Wiki reviewed at `5731bad` |
| [#49](https://github.com/danielep71/VBA-EXCEL_UI/issues/49) | Exact-head review and certification gate | Closed; `tools/release_readiness.py` reported READY on the final head and on the tag candidate `51174dc` |
| [#150](https://github.com/danielep71/VBA-EXCEL_UI/issues/150) | Markdown scanner handles fenced code inside list containers | Closed (#185) |
| [#175](https://github.com/danielep71/VBA-EXCEL_UI/issues/175) | Release guides verify the tag before pushing it and name `tools/verify.py` and 64-bit-only certification | Closed (#179) |

P1 and P2 items block release until implementation, regression coverage,
documentation, static checks, runtime certification and final exact-source
evidence are verified together.

Automatic Ribbon activation
([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)) and the rebuilt
demo ([#22](https://github.com/danielep71/VBA-EXCEL_UI/issues/22)) remain
v1.2.0 features and are outside v1.1.3.

---

## [1.1.2] - 2026-08-21

> 🩹 **Patch** · correctness release · public API unchanged

### 🧭 Release intent

A correctness release. Four of the five defects come from an independent review
of `v1.1.1` recorded in `docs/INDEPENDENT_CODE_REVIEW_V1.1.1_2026-08-20.md`; the
fifth was found while writing the regression case for one of them.

What they have in common is the direction of the failure. A registry that
answered for a window it could not identify, a certification runner that
returned silently after failing, a cleanup check that reported a leak where none
existed, a diagnostic that lost the error it was describing, a formatter that
rewrote the text it was meant to align — each reported success, or the wrong
failure, and none of them announced anything. The public API is unchanged.

#### At a glance

| Finding | Issue | What it was |
|---|:--:|---|
| 🟠 `ICR-UI-111-P2-01` | [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32) | A recycled window handle could retrieve another window's frame state |
| 🟠 `ICR-UI-111-P2-02` | [#33](https://github.com/danielep71/VBA-EXCEL_UI/issues/33) | Cleanup reported a leak whenever a run started inside a quiet scope |
| 🟠 `ICR-UI-111-P2-03` | [#34](https://github.com/danielep71/VBA-EXCEL_UI/issues/34) | Certification destroyed the error it re-raised, so a failed run returned silently |
| ⚪ — | [#39](https://github.com/danielep71/VBA-EXCEL_UI/issues/39) | A diagnostic read `Err` after suppressing errors and described nothing |
| ⚪ — | [#25](https://github.com/danielep71/VBA-EXCEL_UI/issues/25) | The formatter rewrote text inside string literals |
| ⚪ — | [#42](https://github.com/danielep71/VBA-EXCEL_UI/issues/42) | Two frame-state cases never ran under release certification |
| ⚪ — | [#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43) | A test runner replaced and then discarded a caller's snapshot |

🟠 P2 — priorities as assigned by the independent review. ⚪ — found during this
release.

> [!NOTE]
> Added on 2026-11-06 (#113): this table gives the correct breakdown, three
> findings from the review and four defects found during the release. The
> opening sentence of this section counts five defects.

### ➕ Added

- Added a re-entrancy guard to `Test_EXCEL_UI_RunReleaseCertification`. A nested
  invocation previously reset the outer run's unit records and cleared its
  active flag on exit, leaving the outer verdict describing work it never did.
  The refusal is raised before the error handler is armed, so it reaches the
  caller without disturbing the run in progress.
- Added `TST_CertEvaluateCleanup`, which extracts the certification cleanup
  decision from the runner so it can be tested with crafted inputs instead of a
  full destructive run, and gives the further state comparisons planned for this
  suite one place to live.
- Added `TST_Case_CertificationCleanupUsesBaseline` to the core regression pack,
  which asserts that a suppressed state matching its baseline is clean and that
  a genuine difference is still reported with both values named.
- Added `Test_EXCEL_UI_RunCertificationSelfTest`, which asserts that a failure
  inside certification reaches the caller with its error number and description
  intact. It is a standalone runner rather than a pack case, because the only
  errors travelling the handler path are raised after the counters have been
  reset, and the re-entrancy guard deliberately prevents reaching that path from
  inside a run.
- Added `tools/reformat.py --selftest`, a fixture set asserting the formatter's
  own transformation rules, wired into `check_repo.py` so it runs on every push.
  The formatter is the one tool whose defects the VBA suite cannot observe, and
  `--check` passing proves only that today's modules contain no construct that
  trips it.
- Added `TST_Case_TitleBarStaleFrameEntryNotReused` to the title-bar pack, which
  contradicts a registry entry that claims the frame and asserts the live window
  survives the next show untouched. A reissued handle cannot be produced on
  demand, so the case presents the registry with the same evidence one would:
  an entry claiming a hidden frame against a window carrying owned bits the
  component never wrote.

### 📖 Documentation

- `CONTRIBUTING.md` now states both rules that protect a diagnostic from
  destroying the failure it describes: nothing reachable from an error handler
  may raise, and `Err` must never be read after a call or after any `On Error`.
  Both had been violated twice, each time by someone who had just fixed the
  other instance. The safe exception — passing `Err.Number` as a call argument,
  where evaluation precedes the call — is stated explicitly, because a sweep
  that does not know it will "fix" correct code.

### 🐛 Fixed

- Fixed `Test_EXCEL_UI_RunCertificationSelfTest` destroying a caller's snapshot.
  It captured one unconditionally to establish the precondition it tests, and
  capture replaces any existing snapshot outright rather than merging, so a
  caller who already held one lost it — and the runner's own cleanup then
  discarded the replacement. It now refuses to run while an explicit snapshot
  exists, which is what every other destructive runner in the module already
  did. Found by automated review of the release pull request. (#43)
- Fixed the release-certification runner not reaching two title-bar
  regression cases. `TST_RunRegressionPack` is the body of the `RegressionPack`
  certification unit, but `TST_Case_TitleBarFrameRefreshDebtRetried` and
  `TST_Case_TitleBarStaleFrameEntryNotReused` were registered only in the
  title-bar-only pack. Both passed there and neither appeared in the evidence a
  release is tagged on — including the case written for this release's own
  frame-registry fix. Every frame-state case is now registered in both. (#42)
- Fixed `tools/reformat.py` rewriting text inside string literals. Two
  transformations shared the assumption that an apostrophe or a keyword means
  the same thing everywhere on a line. Label renaming rewrote `GoTo Fail` inside
  quoted text, changing what a module printed at run time rather than where it
  jumped; and declaration alignment treated the first apostrophe as the start of
  a comment, so a `Const` whose literal contained one had the alignment padding
  written into the literal itself. Both now split the line at the comment marker
  that sits outside quoted text, and substitute only outside literals. Neither
  defect was reachable from any module in the repository, which is why the gate
  stayed green over them, and why the correction ships with its own fixtures.
  (#25)
- Fixed the title-bar frame registry treating a handle match as proof of
  identity. Windows reissues a window handle once the window holding it has
  closed, and `IsWindow` answers for whichever window holds the handle now, so
  liveness could not separate the two. An entry left by a closed window could
  therefore be applied to an unrelated window that had inherited its handle,
  and a show would write a frame that window never had. Every write now records
  the owned bits it leaves behind, and an entry that claims the frame — because
  this component hid it, or still owes it a repaint — must still match those
  bits before it is reused. An entry that cannot be proved is discarded and the
  window treated as one the component has never touched.
  (`ICR-UI-111-P2-01`, #32)
- Fixed certification cleanup reporting false leakage. It required
  `Application.ScreenUpdating` to be `True` rather than comparing it with the
  value captured on entry, so a run started from within a quiet-update scope
  failed certification even though the regression pack had correctly restored
  the suppressed value it found. `OldScreenUpdating` was captured and never
  read. Every cleanup check now compares the exit state with the entry state,
  and a genuine change names both values so it can be diagnosed from the
  evidence file alone. (`ICR-UI-111-P2-02`, #33)
- Fixed `Demo_GetRuntimeErrorText` reading the `Err` object after
  `On Error Resume Next`. Every form of `On Error` resets `Err`, so every
  unexpected-error diagnostic the demo produced reported `0:` with an empty
  description — the failure text was lost at exactly the moment it was needed.
  The fields are now captured before errors are suppressed. (#39)
- Fixed release certification destroying the error it re-raises. The handler
  called `TST_Log`, which contains `On Error Resume Next` and therefore clears
  `Err`, then read `Err` to re-raise. `Err.Number` was zero by that point, and
  `Err.Raise 0` does not raise — so **a failed certification returned silently**
  and a programmatic caller saw a normal return. All fields are now captured
  into locals before anything is called. (`ICR-UI-111-P2-03`, #34)

### ✅ Validation

Certified in desktop Microsoft Excel for Windows via
`Test_EXCEL_UI_RunReleaseCertification`.

| Host | Value |
|---|---|
| 🖥️ Excel | `16.0` build `20131` |
| 🪟 Operating system | Windows (64-bit) NT 10.00 |
| ⚙️ Bitness | x64 |
| 🧾 VBA generation | VBA7 |
| 🕒 Certified | 2026-08-21 11:30:06 |
| 🔖 Tree certified | `ef7455f511ba93da73d9b675f71ae942147cc0d6` |

```text
RESULT: PASS | COMPLETE | units=3 failed=0 skipped=0 cleanup=OK
  PASS  RegressionPack
  PASS  SnapshotIdentity
  PASS  TitleBarSdiIdentity
```

The certified tree is named so the claim can be checked rather than trusted.
Commits after it change this Validation block and nothing else: no `.bas`
module, no tool, no gate.

Earlier runs were superseded rather than reused. Each certified a tree that was
then changed — once by module-header corrections touching only comment lines,
once by a guard in a runner this suite never dispatches. Neither change could
have altered the result, and reusing the earlier evidence on that reasoning is
exactly what this release exists to distrust: a verdict is only about the tree
it ran against.

Both title-bar frame-state cases appear in this run.
`TST_Case_TitleBarFrameRefreshDebtRetried` and
`TST_Case_TitleBarStaleFrameEntryNotReused` were registered only in the
title-bar-only pack until `#42`, so certification reported these same four
counters over runs that never dispatched them — including the run that certified
`1.1.1`.

All four counters are part of the verdict. `failed=0` alone is not a pass:
`skipped=0` confirms nothing was silently omitted, and `cleanup=OK` confirms no
snapshot, stray workbook or suppressed screen update was left behind. None of
them confirms that a given case ran, which is what the case names in the log
are for.

Static checks additionally run on every pull request via
`.github/workflows/static-checks.yml`, now including the formatter's own
`--selftest` fixtures. They cannot execute VBA — a hosted runner has no Excel —
so the two gates remain complementary rather than alternatives.

### 🔗 Compatibility

| Question | Answer |
|---|---|
| Existing calls affected | ✅ none |
| Backward compatible | ✅ yes |
| Release type | 🩹 patch |
| Modules to replace | ⚠️ all four, together |

- No public procedure was added, removed or renamed.
- No existing parameter changed name, position, type or default.
- No enum member or value changed.
- One title-bar behaviour is newly observable. While this component holds a
  frame hidden, a frame change made by Excel or another add-in now discards the
  stored baseline instead of overriding it: the next show adopts the live frame
  rather than restoring the one captured before the hide. From inside the
  component that case cannot be told apart from a handle Windows has issued to a
  different window, and adopting the live bits is the same self-healing rule
  that already applied while the component owned nothing. A caller that hid a
  frame, watched something else change it, and expected a show to undo both
  changes will now see only its own undone.
- `tools/reformat.py` no longer alters text inside a string literal. A module
  quoting a label name in a diagnostic, or placing an apostrophe inside a quoted
  string, was previously rewritten by `--write`. No module in this repository
  does either, so no tracked file changes as a result.

### ⚠️ Known limitations

- Ribbon snapshot restoration is still not window-identity-safe. Ribbon
  visibility is **per workbook window**, and every Ribbon mechanism Excel
  exposes acts on the active window and accepts no window argument, so reaching
  a captured window requires activating it — an observable side effect that does
  not belong in a patch release. Unchanged from `1.1.1`; deferred to `1.2.0`.
  See `#23` and `docs/RIBBON_SDI_BEHAVIOR.md`.
- A frame-state registry entry that claims nothing is reused on a handle match
  alone. That is safe, because its baseline is recaptured from the live window
  before anything is restored from it, but it is a weaker guarantee than the
  retained `Window` object the snapshot layer holds. The strong check exists
  only where a capture and a restore are paired.
- Ribbon behavior has been measured on one host only. It can vary by Office
  channel, update ring and administrative policy.
- The static gate cannot execute VBA, because a hosted runner has no Excel. It
  covers what is decidable from repository text and does not replace
  `Test_EXCEL_UI_RunReleaseCertification`.

---

## [1.1.1] - 2026-08-20

> 🩹 **Patch** · corrective release · public API unchanged

### 🧭 Release intent

A corrective release addressing the findings of the independent `v1.1.0` review
recorded in `docs/INDEPENDENT_CODE_REVIEW_V1.1.0_2026-08-19.md`. The public API
is unchanged: no procedure, enum or parameter is added, removed or renamed, and
no existing call site requires modification.

#### At a glance

| Finding | Issue | What it was |
|---|:--:|---|
| 🔴 `ICR-UI-P1-01` | [#14](https://github.com/danielep71/VBA-EXCEL_UI/issues/14) | Title-bar restoration wrote to whichever window was active |
| 🟠 `ICR-UI-P2-04` | [#15](https://github.com/danielep71/VBA-EXCEL_UI/issues/15) | One frame baseline per process, silently displaced by a second window |
| 🟠 `ICR-UI-P2-03` | [#16](https://github.com/danielep71/VBA-EXCEL_UI/issues/16) | A failed frame repaint reported as a successful no-op |
| 🟠 `ICR-UI-P2-02` | [#17](https://github.com/danielep71/VBA-EXCEL_UI/issues/17) | Diagnostics could raise and destroy the failure being recorded |
| 🟠 `ICR-UI-P2-07` | [#18](https://github.com/danielep71/VBA-EXCEL_UI/issues/18) | A green run could not be distinguished from a partial one |
| 🟠 `ICR-UI-P2-06` | [#19](https://github.com/danielep71/VBA-EXCEL_UI/issues/19) | Tagged documentation still described a pre-release state |
| 🟠 `ICR-UI-P2-05` | [#20](https://github.com/danielep71/VBA-EXCEL_UI/issues/20) | No automated check had ever run on any commit |
| 🟠 `ICR-UI-P2-01` | [#21](https://github.com/danielep71/VBA-EXCEL_UI/issues/21) | Ribbon scope documented without evidence |

🔴 P1 · 🟠 P2 — priorities as assigned by the independent review.

### ➕ Added

- Added explicit-target title-bar entry points to `M_EXCEL_UI_TITLEBAR`:
  `UI_TryGetActiveTitleBarHwnd`, `UI_TryGetTitleBarVisibleForHwnd`,
  `UI_TrySetTitleBarVisibleForHwndIfNeeded` and
  `UI_InternalIsTitleBarFrameAlive`. Callers that must read a frame now and
  write it back later can resolve the target window once and keep it, rather
  than re-resolving `Application.Hwnd` at each end of the operation.
- Added `UI_SnapshotTryGetActiveWindow` and
  `UI_SnapshotTryResolveTitleBarFrame` to `M_EXCEL_UI_SNAPSHOT`, which capture
  the identity of the top-level frame a title-bar value was read from and prove
  that frame is still present before anything is written back to it.
- Added `UI_RuntimeTryAppendFailureEntry` and
  `UI_RuntimeMarkFailureListTruncated` to `M_EXCEL_UI_RUNTIME`, which separate
  the fallible allocation from the infallible status update, and record a
  truncation marker in a slot that already exists when the list cannot grow.
- Added the regression seams `UI_InternalIsFrameRefreshPending`,
  `UI_InternalInjectFrameRefreshFailure` and
  `UI_InternalInjectFailureListGrowthFailure`. They exist because neither a
  `SetWindowPos` failure nor an exhausted allocation can be produced on demand,
  and a recovery path that cannot be executed is indistinguishable from one
  that was never written. Each seam has a caller: a seam without one is the
  same defect wearing different clothes.
- Added `Test_EXCEL_UI_RunTitleBarSdiIdentity`, a regression runner covering
  title-bar restoration across two workbook windows. It verifies that a
  snapshot restores the frame it was captured from while a different window is
  active, and that a captured frame which has since closed is reported rather
  than redirected. The runner is destructive and is invoked explicitly; it is
  not part of `Test_EXCEL_UI_RunAll`.
- Added `TST_Case_TitleBarFrameRefreshDebtRetried` to the title-bar regression
  pack, which injects a frame-refresh failure and verifies that the outstanding
  repaint is recorded and retried on the next call rather than short-circuited
  as a no-op.
- Added `.github/workflows/static-checks.yml`, the first automated check this
  repository has ever carried. It runs on every pull request and push to `main`
  and `release/**`, using only the Python standard library so that it cannot be
  broken by an upstream release and runs identically on a maintainer's machine.
- Added `tools/check_repo.py`, a static gate covering required files, module
  names against filenames, `Option` policy, encoding and line endings, banner
  widths, procedure and directive balance, label vocabulary, jump-target
  resolution, `PtrSafe` on VBA7 declarations, duplicate procedure names, the
  public API manifest, documentation release state, tracked binaries, markdown
  links and house-style conformance.
- Added `tools/public_api_manifest.txt`, recording all 38 public members
  declared in `src/`. A public member can no longer be added or removed without
  an intentional edit to the manifest, which is otherwise invisible in a diff of
  several thousand lines.
- Added `--check` and `--write` modes to `tools/reformat.py`, and module-name
  detection from the file's own `Attribute VB_Name`. Taking the name from the
  file removes a class of caller error: a mismatched name silently changes what
  the hoisting and title passes do, and the result still looks plausible.
- Added `TST_Case_FailureAccumulatorDegradesSafely` to the core regression
  pack, which injects a failure-list growth failure and verifies that the
  status outputs survive, the truncation is reported, and nothing raises.
- Added `Test_EXCEL_UI_RunRibbonSdiProbe`, a characterization probe that records
  Ribbon visibility through `CommandBars("Ribbon").Visible`, the same object's
  `Height`, and the legacy `Get.ToolBar` query, across five scenarios spanning
  two workbook windows and a window created after a hide. It is deliberately a
  probe rather than a test: it asserts nothing, because writing assertions
  before the host behavior is known would encode the assumption the exercise
  exists to remove.
- Added `Test_EXCEL_UI_RunReleaseCertification`, a single runner that executes
  every mandatory regression unit, counts units, failures, skips and cleanup
  separately, verifies the host state afterwards rather than assuming it, and
  emits a JSON evidence document and a text report naming the exact Excel
  build, bitness and operating system the verdict was obtained on. It refuses
  to start when an explicit snapshot already exists, rather than degrading into
  a partial run that reads like a complete one.

### 🔧 Changed

- Replaced the single process-wide title-bar baseline with a frame-state
  registry keyed by top-level window handle. Operating on one workbook window
  no longer discards the baseline captured for another, and entries whose
  window has closed are reclaimed before the registry grows.
- The title-bar baseline is now refreshed rather than captured once. While the
  component does not own a hidden state for a window, the live owned style bits
  are re-adopted on every call, so a legitimate frame change made by Excel or
  another add-in survives the next hide and show instead of being reverted to
  bits captured earlier in the session.
- The snapshot now retains the top-level window handle, the owning Excel
  `Window` object and a diagnostic label for the captured title bar, and
  restores through them. A captured frame that is no longer open is reported as
  a title-bar failure naming the window, instead of the captured value being
  applied to whichever workbook window is active at restore time.
- `FailureCount` is now documented as authoritative and `FailureList` as best
  effort. The list can hold fewer entries than the count when an allocation
  fails, but never silently: a `Diagnostics` truncation marker is written into
  an existing slot whenever growth failed.
- A skipped regression case is now counted rather than only logged. Under the
  certification runner a skipped mandatory case makes the run `INCOMPLETE` and
  therefore not a pass; the legacy runners keep their previous behavior
  exactly, because the accounting is inert outside a certification run.
- `UI_TryGetTitleBarVisible` and `UI_TrySetTitleBarVisibleIfNeeded` are now
  documented and implemented as active-window wrappers over the explicit-target
  entry points. Their signatures and behavior for existing callers are
  unchanged.
- Normalised all seven `.bas` modules to the formatter's normal form. Six had
  drifted from it, by 160 bytes in total: `Const PROC` declarations aligned on
  the `Dim` grid, which the formatter reserves for `Dim`, and between two and
  three trailing blank lines at end of file. No executable token changed.

### 🐛 Fixed

- Fixed title-bar snapshot restoration not being identity-safe under the Single
  Document Interface. `Application.Hwnd` reports the active workbook window's
  handle, and the snapshot re-resolved it on restore, so activating a different
  workbook between capture and restore applied one window's captured title-bar
  state to another. Every API call succeeded, so the misdirection was silent and
  the originally captured frame was left unrestored.
  (`ICR-UI-P1-01`, #14)
- Fixed the title-bar owned-bit baseline being a single process-wide value that
  a second workbook window silently displaced, and that was never refreshed
  after another component legitimately changed the owned frame bits.
  (`ICR-UI-P2-04`, #15)
- Fixed a title-bar style write and its non-client frame refresh not being
  treated as one unit of work. `SetWindowLong` could succeed while
  `SetWindowPos` failed, after which the desired style already matched the
  current style and the next call short-circuited, reporting success over a
  frame Windows had never re-measured. The outstanding refresh is now recorded
  against the window and retried before the no-op test.
  (`ICR-UI-P2-03`, #16)
- Fixed failure accumulation being able to raise from inside an error handler.
  `UI_RuntimeAddFailure` grew the failure list with no error boundary and
  assumed the buffer already held a `String` array whose bound agreed with the
  count. An allocation failure, or a buffer holding anything else, replaced the
  original failure with the failure to record it, could abort a pass designed
  to continue, and could bypass the `ScreenUpdating` restoration in
  `UI_RuntimeEndQuietUpdate`. The status outputs are now set before anything
  fallible is attempted, the entry text degrades rather than failing, and the
  allocation is isolated behind a Boolean contract.
  (`ICR-UI-P2-02`, #17)

- Fixed the regression harness being unable to distinguish a complete pass from
  a partial one. `Test_EXCEL_UI_RunAll` executed no multi-window case, could
  skip the snapshot cases silently when a snapshot already existed, suppressed
  cleanup failures, and reported its outcome only as Immediate Window prose with
  no counters. A green result therefore carried far less information than it
  appeared to. `Test_EXCEL_UI_RunAll` is unchanged and remains the interactive
  runner; release certification now has its own gate.
  (`ICR-UI-P2-07`, #18)

### 📖 Documentation

- Added `docs/INDEPENDENT_CODE_REVIEW_V1.1.0_2026-08-19.md`, the independent
  code and repository review of the `v1.1.0` tag at commit
  `96360379a4bca7703cf649a69a2162961dfa6c9e`. Every issue in the `1.1.1`
  milestone cites it as a stable in-repo reference.
- Added `docs/RIBBON_SDI_BEHAVIOR.md`, recording the measured behavior of the
  Ribbon across multiple workbook windows, the reasoning that selects one model
  from four candidates, and the split between what is corrected in `1.1.1` and
  what is deferred. Measured on Excel 16.0 build 20131, Windows x64, VBA7.
- Corrected `README.md`, which described a pre-release state after `v1.1.0` had
  been merged and tagged: a Release Candidate badge, an entirely unchecked
  release checklist, a remaining-maintenance list of work already completed, and
  references to a branch line that no longer exists. All are removed.
- Corrected the Ribbon's documented scope in `README.md` from *Excel
  application* to *active window*, matching the measurement, and recorded that
  Ribbon restoration is the one managed element that is not window-identity-safe.
- Corrected the title bar's documented scope to name the captured window rather
  than `Application.Hwnd`, and documented the per-window frame registry, the
  self-healing baseline and the retried frame refresh.
- Documented that `FailureCount` is authoritative while `FailureList` is best
  effort, and that a truncated list is always marked rather than silently short.
- Separated source compatibility from package migration in `README.md`: the
  public API is unchanged from `1.0.1`, but all four `src/` modules must be
  replaced together, because the boundaries between them changed at `1.1.0`.
- Documented `Test_EXCEL_UI_RunReleaseCertification` as the release gate, and
  `Test_EXCEL_UI_RunAll` explicitly as not being one.
- Corrected `INSTALLATION.md`, which stated that the title bar retained its
  established scope. It did not: the title bar follows the window a value was
  captured from, and `TargetScope` never applied to it. The section now
  separates the three genuinely application-level elements from the Ribbon and
  the title bar, and states how far the component can keep the per-window
  promise for each.
- Corrected the `INSTALLATION.md` title-bar troubleshooting section, which
  predated per-window frame state and offered no help to a reader who has hit a
  reported `TitleBar` failure or changed the frame of the wrong window. Both
  cases are now covered, along with the add-in interaction the self-healing
  baseline was written for.
- Corrected the branch-naming examples in `CONTRIBUTING.md`, which offered
  `release/v1.1.0` — a branch line that no longer exists.
- Restyled `.github/PULL_REQUEST_TEMPLATE.md`: glyphed type and surface
  sections, the affected-surface list regrouped by actual scope so that the
  Ribbon and title bar are no longer presented as application-level, the
  certification verdict promoted to a required field, and the five
  subsystem-specific sections collapsed behind `<details>` so a documentation
  change is not asked nine questions about WinAPI. Every checklist item is
  retained; the documentation items are consolidated onto one line. The
  environment section now says that attaching the certification evidence file
  replaces the hand-typed fields.
- Restyled `INSTALLATION.md` to match the other repository documents: a
  requirements table, glyphed headings, a routing table that sends a reader to
  the one upgrade path that applies to them, an indexed symptom table above the
  troubleshooting entries, and an emergency-recovery section placed before the
  problem list rather than buried inside it. A same-line upgrade section is
  added, naming the two outcomes that become newly observable without any call
  site changing. The guide is no longer pinned to a version, and the demo asset
  filename is a pattern rather than a fixed name.
- Restyled `CONTRIBUTING.md` to match `README.md` and `CHANGELOG.md`: glyphed
  headings, a priorities table stating why each non-negotiable is
  non-negotiable, a quick-reference block for the three commands a contributor
  needs, branch-prefix and error-policy tables, and a copyable pull-request
  checklist. The project layout now shows `tools/`, `docs/` and the workflow,
  and the public API manifest is explained where a contributor will meet it.
- Replaced the recommended validation sequence in `INSTALLATION.md`,
  `CONTRIBUTING.md`, the pull-request template and the bug-report template with
  `Test_EXCEL_UI_RunReleaseCertification`. All four still listed the four
  pre-`1.1.1` runners, so every document that told a reader how to validate a
  change directed them away from the gate. The narrower runners are retained as
  iteration aids, with `Test_EXCEL_UI_RunAll` marked explicitly as not a
  substitute.
- Documented in `CONTRIBUTING.md` that `tools/check_repo.py` is the same gate CI
  runs and can be run locally, that `tools/reformat.py --write` fixes style
  drift mechanically, and that a change to the public surface requires an
  intentional edit to `tools/public_api_manifest.txt`.
- Documented in `INSTALLATION.md` that the snapshot retains a top-level window
  handle and a `Window` object for the captured title-bar frame, and why neither
  identifies the frame on its own.
- Cross-referenced `docs/RIBBON_SDI_BEHAVIOR.md` from `INSTALLATION.md`, so a
  reader troubleshooting Ribbon behavior reaches the measurements.
- Removed the remaining version pins from `README.md`. The four-module
  requirement and the window-targeting compatibility note were both worded as
  properties of `1.1.0` rather than of the component, so each would have needed
  editing at every release.
- Recorded in `README.md` that the most recently published demo workbook is the
  `v1.1.0` asset, that it does not exercise the current feature set and that its
  preset controls do not work. The release-asset name is now given as a pattern
  rather than a fixed filename.
- Corrected the `diff.vba.xfuncname` recipe documented in `.gitattributes`. Git
  renders capture group 1 when a pattern has one, so the previous regex — which
  grouped only the visibility keyword — produced hunk headers reading `Public`
  instead of the procedure signature. The whole declaration is now the outer
  group.
- Broadened the binary-workbook exclusion in `.gitignore` from `demo/*.xlsm` to
  every macro-enabled and binary Office format, anywhere in the tree. The
  narrower rule left a workbook saved at the repository root, in `test/`, or
  with any other extension silently trackable, while the file's stated policy
  and `tools/check_repo.py` both said such files must not be tracked. The two
  now agree, instead of the gate catching what the ignore rules let through.
- Extended `.gitignore` coverage: merge and patch artifacts (`*.orig`, `*.rej`),
  release-certification evidence copied into the working tree, further Windows,
  macOS and Linux desktop metadata, and local state written by editors and
  coding assistants.
- Extended `.gitattributes` coverage: the remaining Office formats
  (`.dotm`, `.potm`, `.ppsx`, `.ppsm`, `.accde`, `.accdr`, `.mde`, `.ade`,
  `.xlw`, `.xll`, `.thmx`), Office lock files (`~$*`, `.laccdb`, `.ldb`),
  further archive, library, media, font and image formats. Lock files are
  already excluded by `.gitignore`; stating them here as well means one that
  reaches the index by accident still cannot be normalized or line-merged.

### ✅ Validation

Certified in desktop Microsoft Excel for Windows via
`Test_EXCEL_UI_RunReleaseCertification`.

| Host | Value |
|---|---|
| 🖥️ Excel | `16.0` build `20131` |
| 🪟 Operating system | Windows (64-bit) NT 10.00 |
| ⚙️ Bitness | x64 |
| 🧾 VBA generation | VBA7 |
| 🕒 Certified | 2026-08-20 20:13:12 |

```text
RESULT: PASS | COMPLETE | units=3 failed=0 skipped=0 cleanup=OK
  PASS  RegressionPack
  PASS  SnapshotIdentity
  PASS  TitleBarSdiIdentity
```

All four counters are part of the verdict. `failed=0` alone is not a pass:
`skipped=0` confirms nothing was silently omitted, and `cleanup=OK` confirms no
snapshot, stray workbook or suppressed screen update was left behind.

The runner also emits a JSON document and a text report naming the exact host,
written to the temporary folder, so a result can be attached to a release rather
than retyped from the Immediate Window.

Static checks additionally run on every pull request via
`.github/workflows/static-checks.yml`. They cannot execute VBA — a hosted runner
has no Excel — so the two gates are complementary rather than alternatives.

### 🔗 Compatibility

| Question | Answer |
|---|---|
| Existing calls affected | ✅ none |
| Backward compatible | ✅ yes |
| Release type | 🩹 patch |
| Modules to replace | ⚠️ all four, together |

- No public procedure was added, removed or renamed.
- No existing parameter changed name, position, type or default.
- No enum member or value changed.
- The `Stage | Detail` diagnostic format is unchanged. Two new entries can now
  appear: a `TitleBar` entry reporting that the captured frame is no longer
  available, where the previous build silently applied the captured value to the
  active window; and a `Diagnostics` entry reporting that the failure list could
  not be grown.
- `FailureList` may now hold fewer entries than `FailureCount` under memory
  pressure. Callers that assumed the two always agreed should read the count as
  authoritative and treat the list as descriptive.
- Snapshot storage remains in memory only and does not survive a VBA project
  reset or an Excel restart. It now also retains one `Window` reference for the
  captured title-bar frame, released by `UI_ClearExcelUIStateSnapshot`, by a
  replacing capture, or by a project reset.

### ⚠️ Known limitations

- Ribbon visibility is **per workbook window**, not application-wide. Restoring
  a snapshot therefore applies the captured Ribbon value to whichever window is
  active, which need not be the window it was captured from. Every Ribbon
  mechanism Excel exposes acts on the active window and none accepts a window
  argument, so reaching the captured window requires activating it — an
  observable side effect that does not belong in a patch release. Deferred to
  `1.2.0`; see `#23` and `docs/RIBBON_SDI_BEHAVIOR.md`.
- Ribbon behavior has been measured on one host only. It can vary by Office
  channel, update ring and administrative policy.
- The static gate cannot execute VBA, because a hosted runner has no Excel. It
  covers what is decidable from repository text and does not replace
  `Test_EXCEL_UI_RunReleaseCertification`, which remains the behavioral gate and
  is run by a maintainer on a real host.

## [1.1.0] - 2026-08-19

> ✨ **Minor** · backward-compatible feature release

Backward-compatible feature release. Every public `UI_...` procedure and enum
member from `1.0.1` is preserved, with unchanged names, parameter order and
defaults. No migration is required.

### ➕ Added

- Added `UIWindowTargetScope`, a public enum selecting which Excel windows
  receive window-level UI changes:
  - `UI_TargetAllExcelWindows` (0) - every current Excel window;
  - `UI_TargetActiveWindow` (1) - `Application.ActiveWindow` only;
  - `UI_TargetActiveWorkbookWindows` (2) - every window of the active workbook.
- Added an optional trailing `TargetScope` argument to `UI_SetExcelUI` and
  `UI_SetExcelUI_WithResult`, defaulting to `UI_TargetAllExcelWindows`.
  Targeting affects only Headings, Workbook Tabs and Gridlines; the Ribbon,
  Status Bar, Scroll Bars, Formula Bar and Title Bar keep their existing
  application-level and main-window scope.
- Added `UI_CaptureExcelUIState_WithResult`, returning the established
  `Boolean` + `FailureCount` + ordered `FailureList` contract for snapshot
  capture.
- Added `UI_ResetExcelUIToSnapshot_WithResult`, returning the same contract for
  snapshot restoration.
- Added `INSTALLATION.md`, documenting the four-module production package,
  import order, dependency graph, fresh installation, upgrade from the
  single-module architecture, upgrade from intermediate `1.1.0` builds,
  validation and troubleshooting.
- Added a snapshot-lifetime section to `INSTALLATION.md`, documenting that a
  captured snapshot retains one live `Window` reference per captured window,
  that those references are released only by `UI_ClearExcelUIStateSnapshot`, a
  replacing capture or a project reset, and that restoring deliberately retains
  the snapshot rather than releasing it.
- Added `tools/reformat.py`, a deterministic house-style reformatter for
  exported `.bas` modules.
- Added regression coverage for identity-safe window restoration, structured
  snapshot capture and restore results, title-bar owned-bit preservation,
  active-window targeting, active-workbook-window targeting, invalid target
  scopes, title-bar show recovery without a captured baseline, and per-element
  application-level capture and restoration.
- Added the `Test_EXCEL_UI_RunSnapshotIdentity` regression runner.

### 🔧 Changed

- Replaced index-based per-window snapshot restoration with identity-based
  matching. The snapshot now retains each captured `Window` object and restores
  through that reference, so reordered windows restore correctly, windows
  opened after capture are left unchanged, and a closed or recreated window is
  reported rather than having its captured state applied to whichever window
  now occupies the same collection index. Diagnostic captions are stored
  separately and never participate in matching.
- Replaced whole-value title-bar style restoration with an owned-bit merge.
  `TITLEBAR_OWNED_STYLE_MASK` (`&HCF0000`) defines the exact bits this
  component claims - `WS_CAPTION`, `WS_SYSMENU`, `WS_THICKFRAME`,
  `WS_MINIMIZEBOX` and `WS_MAXIMIZEBOX` - and every write merges only those
  into the live style, preserving unrelated changes made by Excel or another
  component after capture.
- Decomposed the production implementation into four cohesive modules while
  keeping `M_EXCEL_UI` as the public facade:
  - `M_EXCEL_UI` - public API, visibility validation, apply orchestration;
  - `M_EXCEL_UI_RUNTIME` - shared fail-soft host operations, result buffers,
    diagnostics, quiet-update scope;
  - `M_EXCEL_UI_SNAPSHOT` - snapshot state, retained window identities, capture
    and restoration;
  - `M_EXCEL_UI_TITLEBAR` - WinAPI declarations, owned style bits, frame
    refresh.

  The dependency graph is acyclic. `M_EXCEL_UI_RUNTIME` and
  `M_EXCEL_UI_TITLEBAR` have no project-module dependency. All internal modules
  use `Option Explicit` and `Option Private Module`.
- Reformatted every `.bas` module to the project house style. Verified
  behaviour-neutral: 3,648 logical statements across the seven modules,
  statement-for-statement identical to their predecessors.
- Stopped version-controlling `demo/EXCEL_UI_DEMO.xlsm`. Tested macro-enabled
  demo workbooks are now distributed as GitHub Release assets only; the demo
  source modules remain in the repository.
- Updated `README.md` for the modular architecture, targeting scopes, snapshot
  identity model, structured diagnostics, installation and release checklist.
- Updated `CONTRIBUTING.md` and the pull-request template for the four-module
  package.
- Moved the diagnostic window-label builder into `M_EXCEL_UI_RUNTIME` as
  `UI_RuntimeBuildWindowLabel`, shared by the apply and snapshot paths, and
  removed the private copy from `M_EXCEL_UI_SNAPSHOT`. The fallback label used
  when Excel exposes neither a caption nor a parent workbook name is now
  `Excel window`.
- Updated all source, demo and regression module metadata to version `1.1.0`.

### 🐛 Fixed

- Fixed `UI_ShowExcelUI` silently failing to restore the title bar when no
  owned-bit baseline had been captured and the frame was already hidden - the
  state reached after a VBA project reset, which is precisely when the
  documented emergency recovery path is needed. The operation reported success
  through both diagnostic paths while the title bar stayed hidden, and no later
  call could recover it. A show with no captured baseline now restores the full
  owned frame. Introduced during this release cycle by the owned-bit merge; not
  present in `1.0.1`.
- Fixed one failed application-level property read discarding the entire
  snapshot. `Application.DisplayStatusBar`, `DisplayScrollBars` and
  `DisplayFormulaBar` were read directly under an active error handler, so an
  ordinary host refusal cleared the Ribbon state, the frame state and every
  captured window identity. Because `UI_CaptureExcelUIState` returns nothing,
  the loss was silent until restore time. All three reads now route through the
  fail-soft helper, record a `Known` flag, and continue the pass.
- Fixed restoration writing default `False` values over good host state after a
  partial capture. Status Bar, Scroll Bars and Formula Bar now carry `Known`
  flags, and restoration writes each only when its captured value is
  meaningful.
- Fixed every `Err`-derived diagnostic reporting `0: ` with an empty
  description. `UI_RuntimeBuildErrorText`, `UI_TitleBarBuildRuntimeErrorText`
  and `TST_BuildRuntimeErrorText` read the `Err` object after executing
  `On Error Resume Next`, and any form of `On Error` resets `Err`. The guard
  intended to stop the formatter raising inside an error handler blanked the
  values it existed to report. All three now capture `Err.Number`,
  `Err.Description`, `Err.Source` and `Erl` before protecting themselves. This
  affected the `Unexpected` stage on both the Immediate Window path and the
  `FailureList` returned by every `_WithResult` API.
- Fixed `TST_SetWindowPos` in the regression harness declaring no `Alias`, so
  VBA searched `user32.dll` for an export of that literal name and raised error
  453. The defect was latent because `TST_TryRefreshWindowFrame` had no caller.
- Fixed one unusable Excel window aborting the rest of a multi-window pass.
  `UI_ApplyWindowLevelState` had no error handler, and the caller's handler
  ends in `Resume Safe_Exit`, so an error raised while processing one window
  abandoned every window still to be visited. The trigger was in the failure
  path rather than the writes: composing a diagnostic read
  `TargetWindow.Caption`, which can itself raise on the window that is already
  failing. The procedure now handles errors locally, records one entry naming
  the window, and returns so the enumeration continues; the label is built once
  on entry, so no window property is read while composing a failure message.

### ✅ Validation

Validated manually in desktop Microsoft Excel for Windows:

```text
Debug -> Compile VBAProject        PASS
Test_EXCEL_UI_RunCore              PASS
Test_EXCEL_UI_RunTitleBarOnly      PASS
Test_EXCEL_UI_RunSnapshotIdentity  PASS
Test_EXCEL_UI_RunAll               PASS
```

Manual checks completed: `UI_HideExcelUI` / `UI_ShowExcelUI` recovery, and
capture / hide / reset validation.

### 🔗 Compatibility

```text
Existing calls affected: none
Backward compatible:     Yes
Release type:            minor
```

- No public procedure was removed or renamed.
- No existing parameter changed name, position, type or default.
- `TargetScope` is declared after `FailureCount` and `FailureList` in
  `UI_SetExcelUI_WithResult`, so existing positional callers are unaffected.
- No enum member or value changed. `UIVisibility` is unchanged.
- The `Stage | Detail` diagnostic format is unchanged. One new stage value,
  `Window [label]`, can now appear in a failure list.
- `UI_ShowExcelUI` still means "show all managed elements", not "restore the
  captured baseline".
- Snapshot storage remains in memory only and does not survive a VBA project
  reset or an Excel restart.
- Installation now requires all four `src/` modules. Importing only
  `M_EXCEL_UI.bas` is not a valid installation; see `INSTALLATION.md`.

### ⚠️ Known limitations

- Ribbon and title-bar control remain best effort and depend on Excel version,
  window state, Windows desktop composition and other loaded add-ins.
- The title-bar show-recovery regression case reproduces the observable
  precondition rather than a real VBA project reset, because VBA offers no
  supported way to clear another module's private state from code.
- The per-element application-level capture case cannot force a host read
  failure; it guards the independence contract rather than the failing read
  itself.
- Hidden Excel UI is not a security boundary.

## [1.0.1] - 2026-07-25

> 🩹 **Patch** · documentation and repository governance

### ➕ Added

- Added `CONTRIBUTING.md` with repository-specific contribution, testing,
  compatibility, WinAPI, and release guidance.
- Added `CODE_OF_CONDUCT.md`.
- Added `SECURITY.md` with supported-version and private-reporting guidance.
- Added a repository-specific `.gitignore`.
- Added `.gitattributes` to preserve deterministic text handling for exported
  VBA modules and binary handling for Excel workbooks.
- Added GitHub issue templates for bug reports and feature requests.
- Added the GitHub issue-template chooser configuration.
- Added a pull-request template tailored to Excel UI, snapshot, WinAPI,
  diagnostics, recovery, and compatibility changes.

### 🔧 Changed

- Redesigned `README.md` as the primary project, API, architecture, integration,
  testing, recovery, and release reference.
- Updated the core, demo, and regression-test module metadata to version
  `1.0.1`.
- Updated module documentation dates to `2026-07-25`.
- Reduced repetitive comments while preserving section banners, procedure
  headers, and declaration-level inline comments.
- Corrected stale or imprecise documentation concerning:
  - `UI_ShowExcelUI` versus explicit snapshot restoration;
  - fire-and-forget versus structured-result behavior;
  - Ribbon and title-bar state handling;
  - index-based per-window snapshot restoration;
  - title-bar style restoration limitations;
  - demo-module dependencies and button assignments.
- Synchronized `demo/EXCEL_UI_DEMO.xlsm` with the exported versioned VBA
  modules.

### ✅ Validation

The release candidate was validated manually in desktop Microsoft Excel:

- `Debug -> Compile VBAProject`
- `Test_EXCEL_UI_RunCore`
- `Test_EXCEL_UI_RunTitleBarOnly`
- `Test_EXCEL_UI_RunAll`

All three regression runners completed successfully.

### 🔗 Compatibility

- No public procedure signature changed.
- No public enum member or value changed.
- No migration is required for existing callers.
- No executable VBA behavior was intentionally changed.
- GitHub Actions workflows are intentionally not included in this release.

[Unreleased]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.3.0...HEAD
[1.3.0]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.2.0...v1.3.0
[1.2.0]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.1.3...v1.2.0
[1.1.3]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.1.2...v1.1.3
[1.1.2]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.1.1...v1.1.2
[1.1.1]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.1.0...v1.1.1
[1.1.0]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.0.1...v1.1.0
[1.0.1]: https://github.com/danielep71/VBA-EXCEL_UI/releases/tag/v1.0.1
