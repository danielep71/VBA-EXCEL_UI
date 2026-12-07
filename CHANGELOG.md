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
- Link the owning issue or pull request when it contains useful engineering
  detail.
- Keep entries concise; do not duplicate implementation notes already preserved
  in source, issues, or technical documentation.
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
| Pre-release | State maturity and compatibility boundaries explicitly |

A repository may remain below `1.0.0` while its supported surface is still
forming. Pre-release status does not excuse undocumented breaking changes.

<details>
<summary><strong>Entry categories</strong></summary>

<br>

| Category | Use for |
|---|---|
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

Use only the categories needed by a release.

</details>

---

<a id="unreleased"></a>

## [Unreleased]


> 🩹 **Planned patch** · v1.1.3 correctness and hardening · not yet certified

> [!NOTE]
> This section describes the work merged into `release/v1.1.3`. All of it
> reaches `main` when v1.1.3 is certified and released. Tooling and
> documentation merged before #155 were also copied to `main`; later work, such
> as `tools/verify.py`, `tools/release.py`, the Scorecard and Release workflows,
> `docs/GOVERNANCE.md` and `docs/VBA_HOUSE_STYLE.md`, is on the release branch
> only.

### 🧭 Release intent

Development toward **v1.1.3 — correctness & hardening**.

The release is intended to correct wrong-target and native-frame identity
failures, strengthen snapshot ownership, and make cleanup, mandatory-case,
public-API, exact-source, documentation and exact-head evidence genuine release
gates.

Work completed so far includes the repository and contract gates and these
corrections:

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
  checked on Excel 16.0 build 20430, 64-bit, on 2026-11-17.

Title-bar capture and persistent frame state now pair each native hWnd with the
Excel Window that owns it. Show now uses baseline state and readback, but the
complete caption-mask correction (#6) is in place and certified. The bounded
control (#66), the untouched-frame evidence (#45), the same-hWnd generation
proof (#32) and the complete caption mask (#6) are complete.

`M_EXCEL_UI_RUNTIME`, `M_EXCEL_UI_SNAPSHOT`, `M_EXCEL_UI_TITLEBAR`, the
regression tests and the demo modules have therefore changed; `M_EXCEL_UI`
changed in its comments only, `M_DEMO_CLEANUP_TESTS` is new, and the
regression module is split into a harness and four suite modules (#90). The supported
public facade remains unchanged.

The API contract gate was implemented first and deliberately. It records the
shipped v1.1.2 declarations while the production tree is still byte-identical to
the tag, so the recorded contract is the one that was released rather than one
reconstructed from partly edited source. Every later correctness change is
measured against that baseline.

#### At a glance

| Area | Current state |
|---|---|
| Production VBA | Runtime quiet-scope ownership, Ribbon fail-closed restore and title-bar WinAPI error capture implemented; title-bar Window/hWnd identity, registry generation and show verification implemented; #45, #32 and #6 closed |
| Public API | Unchanged from v1.1.2, and now recorded declaration by declaration |
| Supported API contract | Unchanged from the `[baseline v1.1.2]` facade |
| Runtime correctness fixes | #26, #27, #45, #32 and #6 complete; #23 certified and open until the README and Wiki describe it; #38 certified and open until the Wiki describes it |
| Regression and certification fixes | #43, #135, #50, #35, #42, #31 and #28 complete; exact-source evidence (#46) and the exact-head release gate (#49) open |
| Regression VBA | Caller-owned snapshot refusal, ownership-failure, Ribbon wrong-window refusal, WinAPI error-capture and certification unit-isolation coverage added; split into a harness and four suite modules (#90); certified |
| Demo VBA | Template and sheet-reset cleanup corrected with its own Excel harness (#71); buttons without a macro corrected (#129); fast-mode state (#70), ActiveX check boxes (#73) and template validation (#74) corrected and checked on Excel with harness scenarios S15-S44 (2026-11-14); title-bar error capture (#144) and printer-free demo build (#187) checked on Excel with scenarios S45-S48 (2026-11-17) |
| Repository hygiene | Strengthened on `release/v1.1.3` |
| Governance and contributor documentation | Rebuilt on `release/v1.1.3` |
| Static validation | `python3 tools/verify.py --ci` runs every static check, including the 40 checks of `tools/check_repo.py`; the release branch passes |
| Wiki | Last recorded track is v1.1.2; the badge workflow runs from the default branch, with final evidence still pending under #53 |
| Excel runtime certification | Candidate heads certified on Excel 16.0, 64-bit: build 20430 (2026-11-06, 2026-11-14 and 2026-11-17) and build 20527 (2026-11-27 and 2026-12-07); the final v1.1.3 head is not yet certified |
| Release status | Not releasable while P1/P2 blockers remain open |

### ➕ Added

- **Certified on Excel 16.0 build 20527, 64-bit (2026-12-07).** Release certification now reads back the state each
  managed element achieves after a write
  ([#28](https://github.com/danielep71/VBA-EXCEL_UI/issues/28),
  `ICR-UI-112-P3-06`). The object-model and Ribbon setters stay best effort: a
  write that raises nothing, and a setter that returns `True`, do not show that
  Excel kept the state. A new mandatory unit, `AchievedStateVerification`, in
  the new module `test/M_EXCEL_UI_TEST_ACHIEVED.bas`, runs under
  `Test_EXCEL_UI_RunReleaseCertification` and makes each observation as
  **write, settle, read, compare**. It reads the state, writes one element
  through `UI_SetExcelUI_WithResult` under one scope, settles, reads the state
  back from the object model or the native frame without using the production
  getters, and records one outcome: `verified-no-op`, `verified-write`,
  `write-failed`, `readback-failed`, `state-mismatch`, `restore-failed` or
  `not-verifiable`, with the reason. Status Bar, Scroll Bars and Formula Bar are
  observed under `Application`. Headings, Workbook Tabs and Gridlines are
  observed under every `UIWindowTargetScope`, reading every open window, so a
  window in the scope must read back at the request and every other window
  unchanged. The title bar is read back from the frame that
  `UI_TryGetActiveFramePair` named before the write, refused when the active
  frame is no longer that frame, and visible only with both `WS_BORDER` and
  `WS_DLGFRAME`. The Ribbon is read back only while the window that owned it is
  still active, and a Ribbon that cannot be addressed or read from the start is
  `not-verifiable`, never a silent pass, while one that was readable and then
  is not is `readback-failed` or `restore-failed`: the live verdict and the
  evidence validator accept exactly the same outcomes per element, and a test
  generates every outcome combination to keep them so. Each element is hidden twice and shown
  twice, so the path that changes the state and the path that finds it already
  correct are both verified, and its entry state is then restored through the
  harness writers and read back too. Every wait goes through one bounded poll of
  at most 20 reads, 0.05 s apart. A failed outcome fails its case, the unit and
  the verdict although the setter returned `True`. Two cases prove the
  verification with fault seams that need no failing host: a setter asked for
  nothing, a value no member names, a failed readback, a skipped restoring write
  a captionless title-bar entry frame (a failure, since only the Ribbon may be
  not verifiable) and an unreadable Ribbon each give their own outcome and
  text, and a mismatch
  fails the unit, the verdict and both documents. `certification.json` gains
  `achieved`, `achievedDetail`, `achievedChecked`, `achievedState` (the
  `element`, `scope`, `operation`, `requested`, `observed`, `outcome` and
  `reason` of every observation), `achievedMismatches` and
  `achievedUnverifiable`, and `certification.txt` gains an `OBSERVATIONS`
  summary, a `MISMATCH` line per failed observation and an `UNVERIFIABLE` line
  per surface that could not be verified. The manifest becomes version 2: it
  lists the sixth unit and its eight cases (62 cases in six units, so the
  verdict line reads `units=6`) and an `achieved_state` section naming the
  elements and scopes a document must hold. The gate fails when the VBA no
  longer names one of them, and `tools/check_excel_evidence.py` fails a bundle
  that lacks an observation, a verified write, a verified no-op or a verified
  restoration for any of them, that holds a failed one, or whose summary fields
  do not follow from its observations. The two harness writers it restores
  through are now `Public`. Strict readback is a release-certification feature,
  not a new guarantee of the fire-and-forget API: no production module changed,
  and the `[supported]` facade and every public signature are unchanged. The
  run on Excel 16.0 build 20527, 64-bit (2026-12-07, `5f74b1b`) gave `units=6`,
  62 expected, started and passed cases under manifest version 2, and 70
  observations read back over 14 elements and scopes.
- Added one VBA house style, the formatter that writes it and the checks that
  hold it ([#210](https://github.com/danielep71/VBA-EXCEL_UI/issues/210)).
  `docs/VBA_HOUSE_STYLE.md` defines the style (layout, banners, the nine header
  fields, declarations, body sections, statements and names), where the gate
  used to be its only definition. `tools/reformat.py --style house` writes it
  with `tools/vba_house.py`: centred procedure titles and `MODULE:` headers, the
  fields in order with `CALLED FROM` after `NOTES`, the dated `UPDATED` lines
  moved unchanged into a `HISTORY` section and `UPDATED` reduced to its latest
  date, `RETURNS` of a `Sub` read `Nothing`, `EXIT PROCEDURE` and `ERROR
  HANDLER` sections, `INITIALIZE` opened at the handler statement, declarations
  aligned on multiples of 4, statements at 8 spaces plus 4 per block, and the
  names `PROC_NAME`, `ErrorHandler`, `SafeExit`, `CleanExit` and `CleanFail`.
  Before it writes, it compares the ordered executable tokens and statement
  boundaries and accepts no difference other than those renames, and it refuses
  a module where a rename would be ambiguous or would meet a name in another
  letter case. `reformat.py --equivalent BASE_DIR NEW_DIR` proves that two trees
  differ only as the style allows. The *house-style rules* check
  (`tools/vba_house_rules.py`) fails on what rewriting cannot settle: missing or
  misordered header fields, section order, `Const PROC_NAME` (`<Module>.<Procedure>`,
  or the bare name under its deliberate-value comment), a `Select Case` without
  `Case Else`, `InStr` and `StrComp` without a compare mode, a statement
  separator and `Next` without its counter, with failing and passing fixtures
  for each rule. One constant, `HOUSE_STYLE_ACTIVE` in `tools/house_style.py`,
  chooses the layout the tree is held to; the fixtures of the formatter and of
  each rule run with it in either state, the title-bar, WinAPI-capture,
  demo-cleanup and analyzer fixtures take their label names from it, and the
  fixtures that plant a defect in a module find its lines by their words
  (`tools/layout_edit.py`) instead of by their indentation. The Changed section
  records the reformatting of the modules.
- **Certified on Excel 16.0 build 20527, 64-bit (2026-11-27).** Release certification now verifies the exact mandatory
  case inventory, not only the outcomes of the units it dispatched
  ([#42](https://github.com/danielep71/VBA-EXCEL_UI/issues/42),
  `ICR-UI-112-P2-06`). A new versioned manifest,
  **tools/certification-manifest.json**, lists the five units and their 54
  mandatory cases in the order a run executes them; a case identifier is the
  name of the procedure that runs it. Every mandatory case runs through
  `TST_CertRunCase`, which records its start and exactly one terminal status
  under its identifier and re-raises a failed case unchanged. At the end of the
  run certification stores the expected cases in its record and compares them
  exactly with the cases that ran: a missing, duplicate, unexpected,
  result-less or start-less case is an inventory finding and gives
  `FAIL | INCOMPLETE` even when every assertion passed. The unit counters and the
  case inventory are separate parts of the verdict, and the RESULT line now reads
  `units=5` because the self-test and the ownership checks are units.
  `certification.json` gains `manifestVersion`, `inventory`, `inventoryDetail`,
  `expectedCases`, the ordered `caseResults` and `inventoryFindings`, and
  `certification.txt` gains `CASES`, `EXPECTED`, `CASE` and `INVENTORY` lines.
  `Test_EXCEL_UI_RunCertificationSelfTest` and
  `Test_EXCEL_UI_RunOwnershipCleanupChecks` call certification themselves, so
  they run once, first, as isolated units: while no certification is active,
  with their outcome held outside the record and recorded once the record is
  open. Both stay runnable alone, and the public interactive runners
  (`Test_EXCEL_UI_RunAll`, `Test_EXCEL_UI_RunCore`,
  `Test_EXCEL_UI_RunTitleBarOnly`) remain usable, record no inventory and are
  documented as not release certification. The cleanup baseline is captured
  before the isolated units run, so a change one of them leaves (for example its
  own workbook left active when another was active on entry) is a cleanup
  finding named `isolated.<code>`, and the entry window is made active again
  before the live units start. Three new run faults and three new cases of the
  ownership checks prove that a forced failed unit, a forced gap in the
  inventory and a change left by an isolated unit each make the outer
  certification call raise with the failed unit or the finding in its error
  text. A new case in the RegressionPack unit
  injects each kind of difference into a local record. The manifest names the
  five cases of #42; #32 replaced `TST_Case_TitleBarSameStyleHandleReuse`, so it
  lists `TST_Case_TitleBarSameHwndGenerationReuse` in its place and says so. The
  static gate gains the `certification manifest` check and its self-test
  (`tools/certification_manifest.py`): it fails when the manifest, the VBA
  registry, the dispatch or the call sites disagree, and its fixtures delete a
  registration, duplicate a dispatch and add an unmanifested mandatory case, and
  expect the gate to fail. `tools/check_excel_evidence.py` now rejects a bundle
  that passes the unit counters without the case inventory; the policy key
  `case_manifest` switches this on, and a policy without it still reads the
  earlier contract. No production module changed and the `[supported]` facade is
  unchanged. The run on Excel 16.0 build 20527, 64-bit (2026-11-27, `371cede`) gave
  `units=5`, 54 expected, started and passed cases and `inventory=OK`, and the
  validator's case inventory check passed.
- Added the **VBA syntax** check to `tools/check_repo.py`, in `tools/vba_syntax.py`
  with its fixtures in `tools/vba_syntax_fixtures.py`
  ([#203](https://github.com/danielep71/VBA-EXCEL_UI/issues/203)). The gate
  used to read no statement syntax, so a statement Excel cannot compile
  reached me only when Excel compiled the project on a Windows host. The check
  reads every module of every configuration of `tools/vba-projects.json`, in
  VBA7 x64, VBA7 x86 and legacy x86 separately, and fails on an unbalanced
  parenthesis in a logical statement (continuations joined, strings and
  comments masked), an `If`, `Select Case`, `With`, `For`, `Do` or `While`
  block that does not pair up, a statement of more than 24 line continuations,
  a procedure whose active code reaches 64 KB (comments, blank lines and
  inactive conditional branches are not counted, so the measure is a
  conservative proxy of the compiled size, not the compiled size itself),
  under VBA7 x64 a `LongPtr` expression assigned to a `Long` variable, and a bare variable passed `ByRef` to a
  parameter of another declared type. A finding names the file, the first
  physical line, the compilations, the procedure, the rule and the statement.
  Each rule stays silent where the text does not settle the question, and
  each has a failing and a passing fixture; the two compile errors of
  2026-11-18 (`FindingSummary)` closing an argument list nothing opened, and
  `FixtureOwned = EntryStyle And TST_TITLEBAR_OWNED_MASK`) are fixtures. The
  check passes on the current modules without suppressions. No VBA module
  changed. It does not replace `Debug -> Compile VBAProject` on Excel.
- **Certified on Excel 16.0 build 20527, 64-bit (2026-11-27).** Release certification now judges cleanup against a
  baseline of the Excel host that it owns, not against four conditions
  ([#35](https://github.com/danielep71/VBA-EXCEL_UI/issues/35),
  `ICR-UI-112-P2-05`; the quiet-update handoff of
  [#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26)). Before the
  first unit it retains every open `Window` as an object and records
  `Workbooks.Count`, `Application.Windows.Count`, `DisplayStatusBar`,
  `DisplayScrollBars`, `DisplayFormulaBar` and `ScreenUpdating`, each window's
  Headings, Workbook Tabs and Gridlines, its title bar and owned frame bits read
  from the handle that window reports, its frame refresh debt and component
  ownership through `UI_InternalTryReadFrameState`, the active window, and the
  Ribbon of that window. The baseline is a local variable, read without
  `UI_CaptureExcelUIState`, and shares no state with the snapshot subsystem.
  On exit every difference is one finding with a code and both values, in a
  fixed order: a leaked window, a window replaced while the count is unchanged,
  an altered property, a title-bar or owned-bit mismatch, a different active
  window and a different Ribbon. Windows are compared by handle, never with
  `Is`. The entry active window is then activated again, and a failure to do so
  is a finding. Findings are entries of the #50 record, so one that cannot be
  stored makes the run `FAIL | INCOMPLETE`, a comparison that raises is a
  finding, and any finding makes the verdict `cleanup=FAILED`. The error the
  failed run raises carries the verdict and every finding.
  `certification.json` gains `cleanupFindings`, `cleanupUnverified` and
  `cleanupChecked`, and `certification.txt` gains `CLEANUP` and `UNVERIFIED`
  lines; `tools/check_excel_evidence.py` rejects `cleanup=OK` with a finding or
  with no comparison, and reads a document without these fields as before.
  `cleanup=OK` does not cover the Ribbon of any other window, the registry
  entries of windows opened and closed during the run, or a value that could
  not be read on entry; each is listed as unverified, never treated as clean.
  `TST_RestoreState` now returns structured findings, and a restoration step
  that fails or does not read back as written fails its pack. Six new cases in
  the RegressionPack unit inject faults into local baselines and records, or
  restore the host themselves: an untouched host, a leaked window and a window
  replaced at an unchanged count, an altered application and window property, a
  title-bar and registry mismatch, a failing cleanup helper, and the residue of
  a failed quiet-update readback (write succeeds, readback fails,
  `QuietModeChanged` stays `False`, End restores nothing, and the comparison
  reports `ScreenUpdating` changing from `True` to `False` before the case sets
  it back). `Test_EXCEL_UI_RunOwnershipCleanupChecks` gains a case that forces a
  cleanup failure and checks that
  `Test_EXCEL_UI_RunReleaseCertification` raises with its verdict and finding
  intact. No production module changed and the `[supported]` facade is
  unchanged. The run on Excel 16.0 build 20527, 64-bit (2026-11-27, `d79586b`) gave
  `cleanup=OK` with 15 comparisons and the two unverified surfaces listed.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-17).** Added
  **tools/Check-EXCEL_UI.ps1** and its launcher **tools/Check-EXCEL_UI.cmd**
  ([#197](https://github.com/danielep71/VBA-EXCEL_UI/issues/197)). One command
  runs certification through `tools/Certify-EXCEL_UI.ps1`, unchanged, then
  each default `Test_EXCEL_UI_Run*` runner, `Demo_Test_RunCleanupChecks`, two
  timed `Demo_CreateDemoSheet` runs, a record of the Windows default printer,
  and the demo's title-bar check box hiding and showing the title bar. It
  writes one bundle with a log per runner and check, a `summary.txt` with one
  line per step and a final `RESULT: PASS` or `RESULT: FAIL` line, and a
  `session.json`, and exits non-zero when a step fails. It opens and closes
  Excel with the certification script's own functions, never changes the
  Trust Center, the registry or a Trusted Location and closes only the Excel
  instances it started; unless it is given `-Unattended`
  ([#206](https://github.com/danielep71/VBA-EXCEL_UI/issues/206)) it needs one
  **Enable Content** click per workbook, and **docs/EXCEL_CHECKS.md**
  describes the trusted-location alternative. To feed it, `TST_Log` and the
  demo cleanup harness mirror each printed line to an opt-in UTF-8 log sink,
  and the new `TST_RunRunnerWithLog` and `Demo_Test_RunLogged` run a runner or
  demo macro and return its `RESULT:` verdict instead of raising. A failed log
  write is reported in that verdict and never fails the runner. With no sink
  set, the Immediate window shows what it showed before. The supported API is
  unchanged.
- **Checked on Excel 16.0 build 20527, 64-bit (2026-11-27).** Added an `-Unattended` switch to
  **tools/Check-EXCEL_UI.ps1** and **tools/Certify-EXCEL_UI.ps1**
  ([#206](https://github.com/danielep71/VBA-EXCEL_UI/issues/206)), so a run
  needs no key press and no click from the start to the final `RESULT:` line.
  The Check script passes the switch to the certification script. With it, each
  Excel instance a script starts opens its workbook under
  `msoAutomationSecurityLow`, so the macros of the workbook the tool built from
  the checked-out commit run without **Enable Content**; no other instance is
  touched, and the Trust Center, the registry and the Trusted Locations are
  never written. No step prompts: the macros wait polls for at most 60 seconds,
  and a compile command that is still enabled after 30 seconds fails the step
  with a message that says why, instead of asking for a `Y` or `N`. Both
  launchers skip their final `pause` when `-Unattended` is among their
  arguments, and `tools/Check-EXCEL_UI.cmd` passes it itself, so a double-click
  runs without input; `tools/Certify-EXCEL_UI.cmd` and both scripts stay
  attended unless the switch is given. `host.json` and `session.json` record
  `automation_security` as `msoAutomationSecurityLow (-Unattended)` (attended
  runs keep `msoAutomationSecurityByUI`), and `tools/check_excel_evidence.py`
  accepts those two values and no other. The static checks and the offline
  tests pass; the first real run on Excel is still to be recorded.
  **docs/EXCEL_CHECKS.md**, **docs/EXCEL_CERTIFICATION.md** and
  **CONTRIBUTING.md** describe what the switch does and does not change. The
  supported API is unchanged.
- Added **tools/release.py** and the **Release** workflow
  (`.github/workflows/release.yml`). On a pushed `v*` tag, the workflow checks
  that the tag is annotated and equals `VERSION`, that `CHANGELOG.md` has a
  dated section for it, that the tagged commit is reachable from `main`, and
  that **Repository and module checks** concluded success on that exact
  commit. It then builds `git archive` source archives and `SHA256SUMS`,
  publishes the GitHub Release with the changelog section as its notes,
  marked as a pre-release when the version has a pre-release suffix, and
  checks the published notes and asset hashes. A workbook attached by hand is
  verified the same way once it is declared with
  `verify-published --asset NAME=SHA256`. A manual run verifies an
  existing tag and publishes nothing. Only the publish job holds
  `contents: write`; every action is pinned to a full SHA. Excel certification
  and the evidence record stay manual, and **RELEASING.md** now says which
  steps are automated. The workflow has not run yet: GitHub dispatches only
  workflows on the default branch, so it can be tested only once it reaches
  `main` with this release (#162).
- Added the **branch coverage** check to `tools/check_repo.py`, with its own
  self-test fixtures (#159). Every ecosystem in `.github/dependabot.yml` needs
  one entry for the default branch and, while a release is open, one entry for
  the release that follows `VERSION`, with the same directory, schedule, groups
  and labels; an entry for any other branch, including a release that has
  already shipped, fails the gate. `.github/workflows/codeql.yml` must run on
  pushes to `main` and on pull requests to `main` and `release/**`, with no
  negative (`!`) pattern in those branch lists. The check reads the YAML with
  a narrow standard-library reader and reports any shape it does not
  understand instead of guessing.
- Added the **OpenSSF Scorecard** workflow (`.github/workflows/scorecard.yml`).
  It is set to score the supply-chain posture of `main` weekly and on pushes to
  `main`, and to publish the results to code scanning. Its one job holds
  `security-events: write` and `id-token: write`; every action is pinned to a
  full SHA. It has not run yet: it starts once it reaches `main` with this
  release (#156).
- Held the documentation to the repository (#160):
  - the static gate gained a **documented commands** check, with a self-test.
    It reads the tracked Markdown, except this changelog, for invocations of
    `tools/*.py`, `tools/*.ps1` and `tools/*.cmd` in fenced and inline code,
    and fails when the tool is not tracked, a Python tool does not accept an
    `--option`, or a PowerShell script does not declare a `-Parameter`;
  - the module tables of `INSTALLATION.md` are generated from
    `tools/vba-projects.json` by the new `tools/render_docs.py`, between
    `<!-- generated:modules:<configuration> -->` markers. The manifest gained
    a description for each module, and each configuration now lists its
    modules in import order, so the workbook tools import the production
    modules in the documented dependency-first order. `tools/verify.py` runs
    `python3 tools/render_docs.py --check` as `render-docs`;
  - the gate's **module inventory** check reads the production set from the
    manifest instead of a list of its own, and checks that the
    `INSTALLATION.md` import order is the manifest's.
- Added the demo cleanup harness `Demo_Test_RunCleanupChecks` in the new
  **M_DEMO_CLEANUP_TESTS** module of the demo workbook, with a cleanup probe
  and one-shot fault seams in **M_DEMO_BUILDER**
  ([#71](https://github.com/danielep71/VBA-EXCEL_UI/issues/71)). Its fourteen
  scenarios cover reset success with protection readback, ordinary errors,
  wrong and missing passwords, reprotection and selection-restoration
  failures, and template errors. **Checked on Excel 16.0 build 20430, 64-bit
  (2026-11-06):** all 14 scenarios and 89 checks passed. The supported API is
  unchanged.
- Added `UI_TryGetActiveFramePair` and `UI_InternalInjectFramePairFault` to
  **M_EXCEL_UI_TITLEBAR**, and the four-branch
  `TST_Case_ActiveFramePairRefusesMismatch` case registered in both
  the regression pack and the title-bar pack. The refusal branch is reached
  only through the seam, because an SDI activation transition observed mid-call
  cannot be provoked on demand; without it the fail-closed path would ship
  never having executed. Two `[project-public]` manifest lines; `[supported]`
  is unchanged and identical to `[baseline v1.1.2]`.
- Added a standardized installation and maintainer release documentation set,
  covering deployment, certification, provenance, recovery and
  post-publication controls, in **INSTALLATION.md** and the new
  **RELEASING.md**.
- Standardized the governance documents brought forward from `main`:
  **CODE_OF_CONDUCT.md**, **SECURITY.md**, **INSTALLATION.md**,
  **.gitignore**, **.editorconfig** and the pull-request review contract. The
  release branch's enforced-policy sections were re-applied on top rather than
  replaced: the pinned-Action procedure, the private-review boundary, the
  Markdown-as-text rule, the wiki and `VERSION` relationship, the three-SHA
  distinction, the required-validation commands, the `[supported]` versus
  `[project-public]` compatibility split, and the concrete workflow inventory
  in the security policy.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-17).** Added
  `UI_InternalSimulateFrameGenerationReuse` and `UI_InternalTryReadFrameState`
  to **M_EXCEL_UI_TITLEBAR**, two same-project regression seams for the
  frame-state registry
  ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)). The first
  gives the slot that holds a numeric hWnd to another window generation: it
  keeps the stored hWnd and every state field and replaces only the retained
  Excel Window, with a closed window's wrapper or another live window. The
  second reports a slot's fields without proving, discarding or creating it.
  They replace `UI_InternalSimulateFrameHandleReuse`, which changed the stored
  hWnd as well as the owner, so a plain numeric mismatch could explain the
  rejection it was meant to prove. The `[project-public]` manifest section
  loses that line and gains two; the supported API is unchanged.
- Added `UI_InternalInjectQuietUpdateFault` to **M_EXCEL_UI_RUNTIME**, a
  one-shot regression seam arming a failed entry read, an ineffective write or a
  failed readback for the next quiet-scope entry. The branches it reaches are
  host refusals that cannot be provoked on demand, and an ownership rule that
  cannot be tested is the defect it replaced. It follows the existing
  `UI_InternalInjectFailureListGrowthFailure` convention: public for
  same-project access only, kept off the external facade by
  `Option Private Module`, and never called by production code. Fault kinds are
  private `Long` constants mirrored in both modules, so the seam adds one
  procedure and no type.

  This is a `[project-public]` manifest change and **not** a supported API
  change. `[supported]` remains byte-identical at twelve members and identical
  to `[baseline v1.1.2]`; `[project-public]` gains exactly one line and loses
  none.
- Added a six-branch quiet-scope regression case covering the ordinary path, an
  already-suppressed caller, a failed entry read, an ineffective write, a failed
  readback and the seam being one-shot. Each branch asserts the ownership flag,
  the reported entry value where it is meaningful, and the host value left after
  the matching exit. Every branch restores `ScreenUpdating` itself rather than
  trusting the scope under test, which would pass for the wrong reason on
  exactly the branches that matter.
- Added **tools/vba_api.py**, a canonical model of every public VBA declaration
  in `src/`. It parses each `Public` member into one normalized line carrying
  visibility, kind, name, ordered parameters with their names, `ByVal`/`ByRef`
  passing mode, types, `Optional` status, defaults and return type, and it
  resolves enum member values rather than copying them. Continuation lines are
  joined and comments are discarded, so a procedure header quoting an example
  call cannot enter the contract.
- Added a second section to **tools/public_api_manifest.txt**. `[supported]` is
  the caller-facing facade in `M_EXCEL_UI`, covered by Semantic Versioning;
  `[project-public]` is the helpers and regression seams that are `Public` only
  so an `Option Private Module` project can see them across its own modules,
  tracked for compile integrity with no external compatibility claimed. Gate
  findings name the section, so a report says which promise was broken.
- Added conditional-declaration folding. A member declared in several
  compilation arms is recorded once, and arms nest: a `Win64` split inside a
  `VBA7` branch declares one member three times. Every arm must be either the
  widest declaration or that same declaration with the pointer types narrowed;
  identical arms satisfy that too. Anything else is a real disagreement between
  two compilations and is reported rather than normalized away, which is the
  32-bit half of the contract nothing previously checked.
- Added a fourth manifest field recording the compilation arms a conditional
  member is declared in, as `<effective predicate>#<arm index>` joined by `>`
  for nesting. Which arms exist is part of the contract: deleting the `#Else`
  arm of a VBA7 pair removes the member from every 32-bit build, and replacing
  that `#Else` with `#ElseIf Mac Then` narrows it to one platform, both while
  leaving the declaration byte-identical.
- Recorded the effective predicate of each arm rather than its own condition.
  An arm is reached only when every earlier arm of its block was not taken, so
  the `#ElseIf VBA7` arm of an `#If Win64` block records
  `Not (Win64) And VBA7`, and the trailing `#Else` records
  `Not (Win64) And Not (VBA7)`. Changing that leading condition to `Mac` moves
  which hosts reach the later arms; recording `VBA7` and `Else` named a
  position in the block rather than a condition on the host, and left that
  move invisible.
- Added an arm-exclusivity rule. Two declarations are alternatives when they
  sit in different arms of the same directive, or in two blocks whose
  predicates are a condition and its negation, so `#If VBA7` beside
  `#If Not VBA7` is one member. `#If VBA7` beside `#If Win64` is not: both hold
  on a 64-bit VBA7 host, so the member is declared twice and the compiler
  rejects it, and folding the two into one contract hid a build break behind a
  tidy manifest. The negation test is syntactic, and anything it cannot show
  complementary is reported rather than assumed.
- Added a `[baseline vX.Y.Z]` section to **tools/public_api_manifest.txt**
  holding the supported facade as it stood at the last release, frozen between
  releases and rebased only at one with `tools/vba_api.py --rebase-baseline`.
  Keeping the baseline in the file rather than deriving it from Git history is
  deliberate: continuous integration checks out a single commit and has no
  history to compare against.
- Added the **supported API declaration** check, requiring a Semantic Versioning
  statement whenever the supported facade differs from that baseline.
  `CHANGELOG.md` must carry a `Supported API contract` row, and when the facade
  has moved the row must name patch, minor or major. Regenerating the manifest
  no longer clears the gate on its own, so the manifest records the change and
  the changelog declares what it means.
- Added **tools/vba_api.py --selftest** and registered it as the **public API
  self-test** check. Its fixtures cover parameter reorder, parameter rename,
  `ByVal` to `ByRef`, parameter type change, dropped `Optional`, changed
  default, changed return type, changed enum value, added and removed enum
  members, a standalone member addition, and removed and renamed members,
  alongside formatting-only changes — continuation reflow, indentation, trailing
  comments and added header examples — that must normalize identically. Property
  fixtures cover an accessor kind changing from `Get` to `Let` and to `Set`, a
  changed property return type and an added companion accessor. Conditional
  fixtures cover a matched and a divergent VBA7 pair, nested VBA7 and `Win64`
  arms, identical `Win64` arms that must not read as a divergence, an `#ElseIf`
  chain, and two duplicate-declaration forms, separate overlapping `#If VBA7`
  and `#If Win64` blocks, complementary `#If X` and `#If Not X` blocks that must
  fold, an `#Else` arm overlapping a separately negated block, a declaration
  nested inside its own branch, a three-arm block that must fold, and six
  arm-structure pairs whose declarations are identical and whose recorded
  contracts must differ.
- Added isolated fixtures for a member declared only in an `#ElseIf` arm and
  only in a final `#Else`, each compared across two leading conditions with no
  public declaration in the arms before it. The three-arm fixture cannot prove
  those arms record their preceding conditions: a member in its leading arm
  changes the manifest on its own and satisfies the comparison, so the case is
  now named for what it tests. Reverting the arm predicate to the arm's own
  label leaves the three-arm case passing and fails both isolated cases, which
  is the evidence that the suite detects this regression rather than reporting
  coverage it does not have. A model that silently normalized a `ByRef` flip away would
  keep the gate green through exactly the change it exists to catch, and no VBA
  test can see that.
- Added a root **VERSION** file as the single release number this repository
  states. Module headers and the wiki track badges both derive from it, so it
  moves once per release rather than in several places independently. It starts
  at `1.1.2`, which is what the live wiki tracks; issue #36 moves it with the
  module headers.
- Added **tools/wiki_badges.py**, which asserts that every wiki content page
  carries a `wiki_tracks-vX.Y.Z` badge, that every badge agrees, and that they
  agree with `VERSION`. Reserved navigation pages are exempt by an explicit
  list rather than a leading-underscore pattern, which would silently exempt
  any future page someone named that way.
- Added **.github/workflows/wiki-badges.yml**, which clones the wiki read-only
  and runs that check. The wiki is a separate Git-backed repository with no
  Actions surface of its own, so it cannot check itself. The clone is
  unauthenticated: the wiki is public, and supplying no token means the job
  cannot write to it. The workflow runs on a schedule as well as on push,
  because a wiki edit does not touch this repository and therefore starts
  nothing — without the timer, drift introduced in the wiki editor stays
  invisible until the next commit lands here, which is the window the pre-1.1.2
  drift lived in.
- Added fixtures for the `VERSION` rules, run as the **release state self-test**
  check: a plain release number, a pre-release suffix, a missing or doubled
  trailing newline, a leading `v`, a two-part version, an empty file and prose.
  Badge fixtures now also cover the same badge twice on one page, a badge
  missing its `v` prefix, a badge with a truncated colour, a malformed badge
  beside a valid one, and the inventory naming every page including navigation.
  Two other checks derive from that file, so a rule that quietly accepted
  anything would weaken them without ever reporting a thing.
- Added duplicate and malformed badge detection. A page carrying the same badge
  twice passed, because the rule compared distinct values rather than counting
  them; the second badge is the one nobody reviewed, and the next release moves
  one of them and leaves the page contradicting itself. A token naming
  `wiki_tracks` without matching the badge pattern is now reported as malformed
  rather than as absent, since it reads as a badge to anyone skimming the page.
- Added evidence output to every badge run: the expected track, the wiki commit
  inspected, and an ordered inventory naming each page and the badge it carried.
  A passing run that records nothing cannot be tied to anything later, and a
  wiki of fourteen agreeing pages was indistinguishable from a wiki of one.
- Added a `pull_request` trigger to the wiki workflow, so a `VERSION` bump is
  checked against the wiki before it reaches a branch. During a release that is
  the moment the two legitimately disagree, and seeing it in the pull request is
  the difference between a planned wiki update and a surprise.
- Added the badge rules to the static gate as the **wiki badge self-test**
  check. It runs the fixtures, not the wiki: `tools/check_repo.py` never touches
  the network, so a machine without wiki access still gets a meaningful gate,
  and the policy cannot rot between the rare occasions the workflow reports
  something.
- Added a fence-aware escaped-Markdown check, the **markdown escapes** check,
  landed together with the archive repair so the documents are corrected under
  the rule that prevents it recurring. It ignores fenced blocks and inline code
  spans, where a backslash is data rather than markup — a Windows path or a
  regular expression — because a check that is wrong about correct documents
  gets disabled. An editor that escapes a fence escapes the prose around it too,
  so the rule detects the editor rather than every symptom.
- Added twenty-eight fixtures for the escape rules. They cover every escape
  class observed in the two withdrawn archives — `\_`, `\*`, `\-`, `\.`, `\[`
  and `\&` — the fence boundary in both directions, including a four-backtick
  block that three backticks must not close and a tilde block that backticks
  must not close, and content that legitimately contains backslashes: a Windows
  path, a regular expression, a VBA listing, a URL and a table row. Fence
  handling is the part that can silently invert — a rule treating the whole file
  as fenced would report nothing and look healthy.
- Added sixteen fixtures for the private-document denylist, run as the **private
  review denylist self-test** check. They cover the withdrawn archives, the
  private v1.1.2 review, a future review admitted only by the family pattern,
  lowercase and mixed-case variants, a review at the repository root and in an
  unexpected directory, and documents marked private or confidential — alongside
  five that must be allowed, including a checklist whose name contains "review"
  and a module note whose name contains "private". A denylist with no fixtures
  is a list of strings nobody has seen reject anything, and a pattern that
  denies everything looks identical to one that works.
- Added an explicit private-document denylist as the **private review denylist**
  check. The v1.1.2 independent review is private, and the public archives are
  named for the release they reviewed, so the pattern admitting them is the
  pattern that would admit the private one. The denylist is checked against both
  the Git index and the working tree: the index catches the file after a commit,
  the working tree before one, which is the only moment the mistake is cheap.
- Added a push trigger on `v*` tags to **.github/workflows/static-checks.yml**.
  A tag is the artefact people install from, and until now nothing ran against
  one: `v1.1.1` and `v1.1.2` were published from commits carrying no automated
  evidence of their own. The existing job needed no other change, because
  `actions/checkout` resolves a tag to its exact commit and every check reads
  repository text only.
- Added a workflow pin policy to **tools/check_repo.py**. Every `uses:`
  reference in a tracked workflow must name a full 40-character commit SHA and
  carry a trailing comment naming the exact release that SHA is, as
  `# v4.4.0`. A series such as `# v4` is rejected: it names the mutable
  pointer the pin exists to escape. Whitespace before the colon and quoted
  references are read rather than skipped, since YAML permits both and either
  would otherwise hide an unpinned reference. Repository-local actions are
  exempt; nothing else is.
- Added a structural check that the gate workflow is triggered by `on.push.tags`
  containing `v*`. Searching the file for a `tags:` block matched one under
  `pull_request`, or under any other key, and reported a workflow as
  tag-triggered when no tag push would ever start it.
- Added fourteen fixtures for the pin policy: a compliant workflow, a
  repository-local action, a moving version tag, a branch reference, a
  truncated SHA, a full SHA with no version comment, one with a non-version
  comment, one commented `# v4` and one commented `# v4.4`, a quoted
  reference, a reference written `uses :` with a space before the colon, a
  missing tag trigger, a tag trigger under `pull_request`, and a `tags:` key
  outside the `on` block entirely. The policy is one regular expression away
  from accepting everything, and the only symptom would be a green gate.
- Added an explicit account of the three SHAs a release involves — pull-request
  head, merge commit and tag — to **CONTRIBUTING.md**, with what evidence on
  each does and does not prove and which issue owns binding them together.
  Evidence gathered on one was previously presented as evidence for another.
- Added a root **.editorconfig** aligned with the established
  **.gitattributes** policy. It defines four-space VBA and Python indentation,
  two-space structured-data indentation, LF for cross-platform repository text,
  CRLF for Windows-native and exported VBA formats, final-newline rules, and
  format-specific whitespace handling.
- Added Windows workbook tools (#128):
  - `tools/Sync-EXCEL_UI-VBA.ps1` with drag-and-drop launchers, which import
    the modules of one configuration of the new `tools/vba-projects.json`
    (production, development or demo) into a workbook;
  - `tools/Export-EXCEL_UI-VBA.ps1` and `tools/compare_vba_export.py`, which
    check that a workbook holds exactly the VBA of a commit;
  - `tools/Certify-EXCEL_UI.ps1`, which builds, compiles and certifies a
    development workbook and writes an evidence folder bound to the commit,
    and `tools/check_excel_evidence.py`, which validates it;
  - `tools/check_vba_calls.py`, an advisory check of calls across modules that
    runs in CI without blocking.

  The static gate gained a **VBA project manifest** check: every module of
  `src/`, `test/` and `demo/` must be listed in the right configurations. None
  of these tools changes VBA, and none replaces compiling and certifying in
  Excel.
- Kept VBA source encoding deliberately unspecified in **.editorconfig**.
  Visual Basic Editor exports can use the Windows system code page, so forcing
  UTF-8 at editor level would make the editor policy conflict with the actual
  export path.

### 🔧 Changed

- **Not yet certified.** Moved the twelve VBA modules to the house style
  ([#210](https://github.com/danielep71/VBA-EXCEL_UI/issues/210)).
  `HOUSE_STYLE_ACTIVE` in `tools/house_style.py` is `True`, the modules were
  rewritten with `python3 tools/reformat.py --style house --write` (idempotent,
  and compared by ordered executable tokens before writing), and the gate, its
  fixtures and its tests use the new layout and label names. Besides layout,
  comments and the renames (`PROC` to `PROC_NAME`, `ErrorHandler`, `SafeExit`,
  `CleanExit`, `CleanFail`), three kinds of edit changed the text. Every
  procedure now has the header fields the style asks for, written from what the
  procedure does. `Const PROC_NAME As String` is the first declaration of each
  procedure that has a `DECLARE` section, added where a procedure declared no
  constant and moved in front of the variables where it came after them; where
  the literal stays the bare procedure name rather than `<Module>.<Procedure>`,
  because the literal is what the procedure logs or raises as its source, a
  comment above it says the value is deliberate, and the *house-style rules*
  check accepts a bare name only under exactly that comment. Each `Select
  Case` that had no `Case Else` gained an empty one with a comment and no
  statement, so what it does is unchanged. `python3 tools/reformat.py
  --equivalent BASE_DIR NEW_DIR` proves two trees differ only in comments,
  layout, those renames, `Const PROC_NAME` and an empty `Case Else`; between
  `release/v1.1.3` before this change and after it, it reports no other
  difference. The Excel run of `Test_EXCEL_UI_RunReleaseCertification` is still
  to do.

- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-17).** Split the
  regression module `test/M_EXCEL_UI_REGRESSION_TESTS.bas` into a harness and
  one module per suite
  ([#90](https://github.com/danielep71/VBA-EXCEL_UI/issues/90)):
  `M_EXCEL_UI_TEST_HARNESS` (configuration, assertions, state capture and
  cleanup, certification records and evidence files),
  `M_EXCEL_UI_TEST_RUNTIME`, `M_EXCEL_UI_TEST_SNAPSHOT`,
  `M_EXCEL_UI_TEST_TITLEBAR` and `M_EXCEL_UI_TEST_CERTIFICATION`, which holds
  the release certification and the combined pack. Every procedure moved byte
  for byte; the only edit is `Private` to `Public` where another module now
  calls it, inside `Option Private Module`. Every `Test_EXCEL_UI_Run*` runner
  keeps its name and runs the same cases in the same order, and certification
  keeps its three units. The development configuration lists the five modules
  in import order, the evidence policy names the certification module, and the
  title-bar control regression now checks every test module. Remove
  `M_EXCEL_UI_REGRESSION_TESTS` from a development workbook before importing
  the new modules: both declare the same runners. In `src/`, only the `CALLED
  FROM` comments changed, to name these modules.

- The gate's **review finding crosswalk** check now also rejects an ambiguous
  table: a disposition that does not start with *Open*, *Reopened*, *Closed*
  or *Not planned*, a *Review* column that disagrees with the identifier's
  version, a renumbered v1.1.1 row whose issue or state differs from the
  v1.1.2 row it points at, and a renumbering that points at another
  renumbered row. Five new gate tests cover these rules (#48).
- **Repository and module checks** now runs on a pull request to any base, so a
  pull request stacked on another task branch is checked before it is
  retargeted. Its push trigger is unchanged: `main`, `release/**` and `v*`
  tags. **Sync issue labels** now starts a push run only on `main` and
  `release/**`, so a push to a task branch no longer repeats its pull-request
  run. The gate's **branch coverage** check now fails when the required
  check's workflow filters pull requests, when its push trigger omits `main`,
  `release/**` or `v*` tags, or when any workflow's push branch filter omits
  `main`, the branch whose push run `tools/release.py verify` reads (#188).
- Narrowed the supported Office bitness to 64-bit. I certify releases only on
  64-bit Office and have no 32-bit host, so 32-bit Office is not certified. The
  32-bit WinAPI declarations stay in the source and the static gate still checks
  every compilation branch (#51).
- While a release branch is open, every change now targets it and reaches
  `main` with the certified release; non-VBA changes are no longer copied to
  `main` by separate pull requests. Only CI, security and dependency fixes that
  cannot wait go to `main` directly, after which `main` is merged into the
  release branch. The release merge must leave `main` identical to the release
  branch (#155).
- Replaced the Markdown issue templates with issue forms (bug, enhancement,
  documentation, private security contact) that require the exact commit, the
  Excel build and bitness, expected and observed behaviour, and the recovery
  result, and that set a default priority, the assignee, a target end date and
  a dependency section (#86). The issue labels are now a versioned catalogue
  (`.github/labels.json`, 27 labels) that **Sync issue labels** applies from
  the default branch and **Detect issue-label drift** checks daily; it replaces
  the colour-only `sync-label-colors.yml`. **Issue triage** reports open issues
  without exactly one priority, an assignee, an open milestone, a target end
  date before the milestone's due date, or a dependency section. The rules are
  in [docs/ISSUE_LABELS.md](docs/ISSUE_LABELS.md).

- Corrected demo template/reset cleanup (#71) so saved errors do not re-enter
  their own handlers. Reset re-protects only after an owned successful
  unprotect, reuses captured protection options, and reports cleanup failures.
  Source fixtures guard these paths, and the `Demo_Test_RunCleanupChecks`
  harness exercised fault injection and protection readback on Excel 16.0
  build 20430, 64-bit (2026-11-06). Reset is still destructive, not
  transactional.

- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-14).** The
  title-bar refusal cases now prove that a refused
  call writes nothing to the active frame
  ([#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45)). Each records
  the frame's complete `GWL_STYLE` before the refused call and fails unless it
  is identical afterwards: both restores without a snapshot, the closed-window
  title-bar and Ribbon restores, and the other-active-window restores, where
  the active frame is now hidden first so that a redirected write would show.
  Two cases run in the `TitleBarSdiIdentity` certification unit:
  `TST_Case_TitleBarPairRefusalLeavesFrameUntouched` drives the frame-pair
  seam through `UI_SetExcelUI_WithResult`, `UI_SetExcelUI`, capture and two
  restores, and `TST_Case_TitleBarClosedFrameReopenedIsRefused` closes the
  captured window, opens another and hides its frame before restore.
  [docs/EXCEL_CERTIFICATION.md](docs/EXCEL_CERTIFICATION.md) maps each
  scenario to its cases and unit. No seam reaches the restore-time
  Window/hWnd mismatch; it is exercised only when Windows reuses a closed
  frame's handle. No Excel run has executed these cases.

- Added stage diagnostics to the captionless-baseline regression (#66) and
  disabled its local handler before the saved-error re-raise, preventing that
  cleanup path from re-entering itself. A source regression guards the change.
  The bounded control of 2026-11-14 confirmed the fix: with the v1.1.2
  condition restored, the case fails instead of hanging (see the #66 entry).

- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-14).** With the
  v1.1.2 fallback condition restored, `Test_EXCEL_UI_RunTitleBarOnly` failed at
  `CaptionlessBaseline.ShowReportsSuccess` after putting the frame back, and
  Excel stayed usable. The title-bar cases now restore the frame they hide
  through the harness on every exit and fail when they cannot
  ([#66](https://github.com/danielep71/VBA-EXCEL_UI/issues/66)).
  `TST_RestoreTitleBarStyle` returns whether it wrote the entry style,
  refreshed the frame and read the owned bits back, with the failing step in
  its message, and never raises. Every caller checks it, and a failed
  restoration is reported as the case's failure, after any failure it
  follows. The round-trip, no-baseline, captionless-baseline, frame-refresh,
  stale-entry, same-style, SDI redirect, WinAPI error-capture and refusal
  cases capture the entry style before they change anything; none restores
  through `UI_SetExcelUI`. Each disables its handler before cleanup or before
  re-raising. Both packs and the SDI identity runner put the entry frame back
  the same way. `TST_WaitUI`, the harness's only wait, is a fixed delay capped
  at five seconds. The captionless case now fails at `.Precondition` when
  Windows does not keep the captionless frame, and the static gate rejects a
  discarded restoration result. `tools/make_titlebar_mutant.py` writes the
  #6 negative control into `/.mutation-scratch/`, and
  [CONTRIBUTING.md](CONTRIBUTING.md) describes how to run it in a dedicated
  Excel instance, the expected `CaptionlessBaseline.ShowReportsSuccess`
  failure and the recovery if Excel stops responding. That run has not been
  performed.

- **Certified on Excel 16.0 build 20527, 64-bit (2026-11-27).** Added the complete-caption regressions for
  [#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6), registered in the
  title-bar pack and in the certification regression pack:
  `TST_Case_TitleBarVisibilityRequiresCompleteCaption` (all readers, against
  written expectations for no bits, `WS_BORDER` only, `WS_DLGFRAME` only, the
  complete mask and the full owned set),
  `TST_Case_TitleBarShowRejectsPartialCaptionBaseline` and
  `TST_Case_TitleBarShowPublicPaths`. The two show cases run an all-zero
  cold-start baseline, a non-zero captionless baseline, `WS_BORDER` only,
  `WS_DLGFRAME` only, an already-visible no-op and a foreign captioned frame
  through both `UI_ShowExcelUI` and `UI_SetExcelUI_WithResult`, and require
  the complete caption, the expected owned bits and every unrelated bit
  unchanged. Each run restores the entry style through the harness on every
  exit and fails when it cannot. `tools/make_titlebar_mutant.py` gained
  `--variant fallback|reader|readbacks|anybit`, which put the any-bit test back
  for the matching decisions; the default `v112` control is unchanged.
  CONTRIBUTING.md records the assertion each control must fail at. None of
  these controls has been run on Excel, and `tests/test_make_titlebar_mutant.py`
  checks them against a model of the show decision instead.

- Strengthened static VBA analysis (#31): project reference and assignment
  resolution, procedure-local labels, exact procedure-end kinds, conditional
  declarations, known WinAPI contracts and bounded Err-preservation checks now
  run in CI with independent defect fixtures. Dynamic dispatch is reported as
  unresolved inventory. Certification-manifest validation still depends on
  #42; these tooling checks do not establish Excel runtime results.

- Hardened the formatter (#52) with a shared lexical scanner, ASCII validation,
  preserved conditional/continued regions, executable-token comparison and
  atomic file replacement. Extended fixtures cover lexical boundaries and
  write failures. Current VBA modules remain byte-identical; this is tooling
  verification, not new Excel runtime evidence.

- Moved the active-frame identity rule into one place. `M_EXCEL_UI_SNAPSHOT`
  resolved, paired and liveness-checked the frame itself because the existing
  helper returned a handle and the snapshot also needs the `Window`. Both now
  call `UI_TryGetActiveFramePair`, and `UI_TryGetActiveTitleBarHwnd` delegates
  to it with its signature unchanged, so no caller moved and no manifest line
  changed. The snapshot's private resolver became unreachable and is deleted
  rather than left as dead surface.
- Removed both independent review archives from `docs/`. From this release the
  repository does not carry independent review documents: they are internal
  working material, they drive the issue set, and the issue set is the public
  record. The denylist added for the v1.1.2 review now covers the whole family
  rather than named files, because naming individual documents would readmit
  the next review by the simple fact of it having a new name.

  This withdraws them; it does not unpublish them. Both remain reachable at the
  `v1.1.1` and `v1.1.2` tags and in this branch's history, and rewriting that
  would invalidate published tag SHAs — including the exact tree hashes the
  reviews cite as what they reviewed. The changelog entries describing what
  those releases did are left as written, because they are accurate.

  One consequence is worth stating plainly. The `ICR-UI-*` and `ICR-UI-111-*`
  identifiers cited in the production modules, the regression module and this
  changelog no longer resolve to anything public. Publishing the disposition
  table those identifiers resolve against is now a requirement of #48 rather
  than a tidy-up.
- Pinned both Actions in **.github/workflows/static-checks.yml** to immutable
  commit SHAs: `actions/checkout` to `11d5960a…` and `actions/setup-python` to
  `a26af69b…`, each with the release it resolves to written beside it. A
  version tag is a mutable pointer, and `actions/checkout@v4` moved to a
  different commit as recently as this pin. The
  `sync-label-colors.yml` workflow already followed the convention; it is now a
  rule rather than a habit, which is what makes #53's workflow
  (`wiki-badges.yml`) subject to it. Those were the first pins; the reviewed
  Dependabot updates from #98 have since moved every workflow to `3d3c42e5…`
  (checkout v7.0.1) and `6d4fd22b…` (setup-python v7.1.0).
- Changed the wiki workflow checkout to `persist-credentials: false`. The pinned
  Action leaves the job's token in `.git/config` by default, and this job clones
  a second repository; a credential it has no use for is a credential that can
  only be misused.
- Changed the arm-structure member guard to match the declaration's leading
  identifier exactly, once. Substring matching let `UI_Frame` match a record for
  `UI_FrameState`, so a fixture could satisfy its comparison through a member
  nobody meant to test, and a member declared twice would have passed unnoticed.
- Changed each arm-structure fixture in **tools/vba_api.py** to name the member
  under test and compare only its records. Comparing whole manifests let an
  unrelated declaration in another arm carry the difference, which is how the
  three-arm case passed against an implementation that ignored preceding arms
  entirely. A case whose named member is absent from either fixture now fails
  too, since comparing two empty sets proves nothing either.
- Changed **tools/public_api_manifest.txt** to record the complete normalized
  declaration of each public member rather than module, kind and name. The
  member count is unchanged at thirty-eight, so nothing was added or dropped in
  the conversion; what changed is how much of each declaration is now under the
  gate.
- Changed the public API check in **tools/check_repo.py** to diff those
  declarations section by section, and to name `tools/vba_api.py --write` as the
  way an intentional change is recorded.
- Rebuilt **.gitignore** as a source-first repository policy rather than a
  short extension list. It now covers generated Office binaries, release
  staging, certification output, local test results, editor and assistant
  state, caches, logs, secrets, signing keys, lock/recovery files and operating
  system debris while explicitly protecting authoritative source,
  documentation, tooling, workflows and images from broad ignore rules.
- Expanded the forbidden tracked-artifact inventory in
  **tools/check_repo.py** to match the complete Office-binary and lock-file
  policy expressed by **.gitignore**.
- Changed the repository hygiene gate to inspect the Git index through
  **git ls-files** instead of walking every file in the working directory.
  Ignored local release workbooks and certification output are permitted;
  force-added or otherwise tracked forbidden artifacts fail the gate.
- Added a consistency check that fails when a tracked authoritative file is
  hidden by the current **.gitignore**, and made **.gitattributes** and
  **.gitignore** required repository files.
- Rebuilt the pull-request template around issue acceptance criteria, exact
  PR-head evidence, public-contract impact, the four-module package, Excel
  runtime certification, rollback and recovery, subsystem-specific review,
  documentation closure and release-artifact provenance.
- Rebuilt the bug-report template around exact source identity, a minimal
  reproduction, active-window and snapshot transitions, structured result
  evidence, native-frame recovery, host environment and safe attachment rules.
- Rebuilt the feature-request template around a user problem, testable
  acceptance criteria, targeting and ownership, compatibility, failure policy,
  recovery, verification, alternatives and explicit non-goals.
- Moved the Excel evidence contract into
  `.github/excel-evidence-policy.json`
  ([#158](https://github.com/danielep71/VBA-EXCEL_UI/issues/158)).
  `tools/Certify-EXCEL_UI.ps1` takes the bundle file names, the steps, the
  certification runner, the configuration and the schema from it, and
  `tools/check_excel_evidence.py` reads every rule from it (or from
  `--policy`) and validates the policy before it reads a bundle. A new test
  fails when the script, the validator or
  [docs/EXCEL_CERTIFICATION.md](docs/EXCEL_CERTIFICATION.md) disagrees with
  the policy. The bundle format is unchanged, and the validator's output for
  the same bundle is identical. No Excel run has used the changed script yet.
- Replaced the separate static-check commands with one entry point,
  **tools/verify.py**
  ([#154](https://github.com/danielep71/VBA-EXCEL_UI/issues/154)). It runs the
  gate, the formatter check, the generated-documentation check
  (`render-docs`), the label script self-tests, the issue-form check,
  the unit tests, Ruff and `mypy --strict` in one declared order, prints one
  result line per check and a final `RESULT` line, and appends a Markdown table
  to a job summary with `--summary`. A missing Node.js, Ruff or mypy is
  reported as skipped, or fails the run with `--ci`. Both jobs of
  **.github/workflows/static-checks.yml** now run it, the minimum-Python job
  without Ruff and mypy, and **AGENTS.md**, **CONTRIBUTING.md** and the
  pull-request template name the one command.

### 🐛 Fixed

- **Checked on Excel 16.0 build 20527, 64-bit (2026-12-07).** The demo builder no longer deletes a sheet it
  created with confirmation prompts possibly on, and no longer leaves
  `DisplayAlerts` changed without saying so
  ([#223](https://github.com/danielep71/VBA-EXCEL_UI/issues/223)).
  `DEMO_Sheet_DeleteOwned`, which removes that sheet on a failure path,
  ignored a failed `DisplayAlerts = False` and wrote the setting back only
  when the earlier read had succeeded. It now reports a failed read or write,
  skips the `Delete` when the alerts may still be on, writes back whenever the
  write was attempted, and reports a setting it cannot write back because the
  earlier value is unknown. Each failure now names its step (`DisplayAlerts
  read`, `DisplayAlerts write`, `Delete`, `DisplayAlerts write-back`) in the
  "Cleanup failure" line of the original error. No test seam reaches these
  branches; the existing cleanup scenarios cover the path where every step
  succeeds. The run on `197cb87` passed certification, the eight runners,
  both workbook compiles and `Demo_Test_RunCleanupChecks`.
- **Not yet checked on Excel.** The page-break scenarios of the demo cleanup
  harness report a printer driver that cannot lay out a sheet as a skip, not as
  an unexpected error
  ([#199](https://github.com/danielep71/VBA-EXCEL_UI/issues/199)). Scenarios
  S45-S48 of `Demo_Test_RunCleanupChecks` arrange their sheets with
  `Range.PageBreak` and `Worksheet.DisplayPageBreaks`, which make Excel lay the
  sheet out through the default printer driver, and a driver that cannot do it
  makes Excel raise error 1004. That error, raised by those arrange statements
  only, now ends the scenario with `SKIP <name>: the default printer driver
  could not lay out the sheet (<error>)`. An error from `DEMO_Sheet_Reset`,
  `DEMO_Sheet_BuildTemplate` or any other statement is still a failure. The
  summary line counts `scenarios <n>, failed <f>, skipped <s>` and names the
  skipped scenarios, and it reads `DEMO CLEANUP CHECKS: INCOMPLETE` when only
  skips kept it from `PASS`. A skip is not a pass: the run raises an error after
  cleanup, `Demo_Test_RunLogged` returns `RESULT: INCOMPLETE | skipped <s> of
  <n> scenarios: <names>`, and `tools/Check-EXCEL_UI.ps1` records the step as
  `SKIP`, ends `summary.txt` with `RESULT: INCOMPLETE` and exits with code 3,
  not 0. The new scenario S49 injects a 1004 error and an error of another
  number where S45 arranges, and checks the first is one skip and the second one
  failure, so the skip path runs on a host whose printer lays sheets out; it
  leaves the run's totals as they were. The source fixtures of the gate and the
  tests of the script pin the arrange guard, the skip and failure paths, the
  summary line and the verdicts, with 15 negative fixtures. Demo and tooling
  only; no production module changed. The harness has not run on Excel since
  this change.
- Fixed the public API gate so it no longer normalizes the inside of a string
  literal ([#47](https://github.com/danielep71/VBA-EXCEL_UI/issues/47)).
  `tools/vba_api.py` collapsed every run of white space in a declaration to one
  space, literals included, so an `Optional` default or a `Public Const` that
  changed from `"a b"` to `"a  b"` produced the same manifest line and passed
  both the manifest diff and the `[baseline]` comparison. White space is now
  collapsed only outside literals and bracketed identifiers, using the scanner
  in `tools/vba_lex.py` that the formatter and the analyzers already share, so
  doubled-quote escapes, apostrophes, `Rem`, brackets and a trailing `_` inside a
  literal reach the manifest byte for byte. The same rule now holds where the
  gate rewrites declarations to compare them: a pointer name such as `LongPtr`
  inside a literal is no longer narrowed to `Long` when the arms of a conditional
  declaration are folded, and the case and spacing of a literal inside a
  conditional-compilation predicate are no longer folded away before two
  predicates are tested for being complements. The manifest regenerates
  unchanged from `main` and from `release/v1.1.3`, since no declaration holds
  such a literal. The API self-test grows from 40 to 67 rules: eight pairs that
  differ only inside a literal, nine literals that must be recorded exactly, five
  formatting changes outside a literal that must still normalize identically,
  and five conditional-compilation cases. Gate tests cover a project-public
  constant and a `[supported]` constant whose literal changes only in its
  spaces. Tooling only; no VBA module changed.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-14).** Clarified and
  tested how diagnostics degrade when the
  first `FailureList` entry cannot be allocated
  ([#38](https://github.com/danielep71/VBA-EXCEL_UI/issues/38),
  `ICR-UI-112-P3-04`). This is a documented degradation, not a guarantee of
  diagnostic text when Excel runs out of memory. When list capture is
  requested, `FailureCount = 0` with an `Empty` list means no failure,
  `FailureCount > 0` with an `Empty` list means the first entry could not be
  allocated, and a count above the number of entries means the list is
  degraded or truncated. The public `WithResult` APIs already returned `Empty`
  in that case, because they clear their buffers on entry. The accumulator now
  also resets a buffer holding a non-array value to `Empty`, where it
  previously left that value in place. The count still advances, the call
  still reports failure, and a later growth failure still writes the
  truncation marker into an existing entry. The `[supported]` facade is
  unchanged. A new project-public seam,
  `UI_InternalInjectFailureListFirstAllocationFailure`, fails only the next
  attempt to start a list. `TST_Case_FirstFailureAllocationKeepsContract`, in
  the RegressionPack certification unit, asserts the exact result, count, list
  shape and entry text through `UI_SetExcelUI_WithResult` and through the
  accumulator, including stale and non-array buffers, a call without a list,
  and a clean call that reuses the buffers.
  `TST_Case_FailureAccumulatorDegradesSafely` now asserts the exact truncation
  marker and an `Empty` list. The README example no longer loops up to
  `FailureCount`, which raised on an `Empty` or shortened list.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-06).** Ribbon
  snapshot restore now fails closed instead of
  applying the captured value to whichever window is active
  ([#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23), `ICR-UI-112-P1-01`). Capture records the Excel `Window` the
  Ribbon was read from and its `Window.hWnd`, and keeps the value only when
  the active window still reports that handle after the read. Restore writes
  the Ribbon only while the retained `Window` is open, still reports that
  handle, and the active window reports it too. Windows are compared by
  handle because Excel returns a new wrapper from every read of
  `Application.ActiveWindow`, so `Is` rejects even the same window (measured
  on Excel 16.0 build 20430). Otherwise it reports an ordered
  `Ribbon | …` failure, writes nothing, and activates no window. The
  same-window capture and restore path is unchanged, and no public procedure,
  parameter, enum value or default changes. 32-bit Office was not run, and
  its certification is not planned (#51).
- Fixed release certification hiding why a structured-result assertion failed,
  and reporting one failed case as every later unit failing
  ([#135](https://github.com/danielep71/VBA-EXCEL_UI/issues/135)).
  **Certified on Excel 16.0 build 20430, 64-bit (2026-11-06).** An assertion on a `_WithResult` call raised
  `expected=True actual=False` without the failure count and failure list the
  call returned, so the report and the JSON evidence did not name the element
  that failed or the reason. The message now carries
  `FailureCount=<n> | FailureList=[<entry> || <entry>]`, bounded in length.

  A case that failed after capturing a snapshot also left that snapshot
  behind, and the next units refused to run over it: one defect read as three
  failed units and a cleanup failure. Certification now releases a snapshot a
  unit left behind before the next unit runs and says so in that unit's
  detail. The leak still fails cleanup, naming the unit. A snapshot that existed
  before certification started is still refused, never cleared. A new
  regression case forces a capture failure through the active-frame pair seam
  and checks both the failure list in the unit detail and that the next unit
  runs.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-17).** Release
  certification no longer reports a verdict from a record it could not
  complete ([#50](https://github.com/danielep71/VBA-EXCEL_UI/issues/50),
  `ICR-UI-112-P3-03`). Recording a unit or a skip raised the count before
  growing the parallel arrays, with every error suppressed, so a failed growth
  could leave a count that described an entry the arrays did not hold, and the
  evidence loops then read past their end. Units and skips now share one
  recording path in `M_EXCEL_UI_TEST_HARNESS`: it grows every buffer, writes
  every field and only then publishes the count. An entry that cannot be
  stored sets a fatal flag, without allocating, that makes the run `FAIL |
  INCOMPLETE`. The verdict and both documents are composed after the record's
  buffers are checked against its counts, and a mismatch fails closed the same
  way. `certification.json` gains `recording` (`OK` or `FAILED`) and
  `recordingDetail`, and `certification.txt` a `RECORDING` line;
  `tools/check_excel_evidence.py` rejects a bundle whose recording failed or
  whose report disagrees, and reads a document without the field as recording
  `OK`. Resetting the record before a run clears the flag and verifies that
  every buffer is released. A new regression case in the RegressionPack unit
  injects one-shot allocation failures into a local record (the first
  allocation, a later growth and the growth of one chosen buffer, for a unit
  and for a skip) and corrupted counts, and asserts `FAIL | INCOMPLETE`, no
  out-of-range read, no `"passed":true` document and a clean pass after a
  reset. The `[supported]` facade is unchanged.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-06).** A demo button
  created without a macro no longer
  points `OnAction` at `DEMO_DEMOButton_NotAssigned`, which no module declares
  ([#129](https://github.com/danielep71/VBA-EXCEL_UI/issues/129)). Such a button
  now has no macro, so clicking it does nothing instead of showing Excel's
  "Cannot run the macro" error. No current demo button takes that path. The
  advisory call checker (`tools/check_vba_calls.py`) found the defect and now
  reports no defect on the repository.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-14).** The demo
  builder's fast mode no longer leaks
  Application state after a partial entry or a failed restoration
  ([#70](https://github.com/danielep71/VBA-EXCEL_UI/issues/70)).
  `DEMO_FastMode_Begin` reads `ScreenUpdating`, `EnableEvents`,
  `DisplayAlerts`, `Calculation` and the cursor before its first write and
  marks each setting as owned before writing it; a failed write rolls back
  every marked setting and raises the original error. `DEMO_FastMode_End`
  attempts every restoration even after one fails and names each failure,
  where it used to stop at the first. `Demo_CreateDemoSheet` now appends a
  failed restoration to its original error, or raises it, instead of
  discarding it, and returns the cursor to its entry value instead of forcing
  `xlDefault`. Fast mode does not own `DisplayFormulaBar`: the template sets it
  as part of the demo view and leaves it set. Scenarios S15-S30 of
  `Demo_Test_RunCleanupChecks` fail each entry and restoration write in turn
  through new one-shot seams and read the settings back; the source fixtures
  of the gate check the capture, ownership and restoration order.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-14).** The demo
  check-box helpers no longer refuse an
  ActiveX check box before reaching it
  ([#73](https://github.com/danielep71/VBA-EXCEL_UI/issues/73)). An ActiveX
  control is also a worksheet shape with the same name, and the old helpers
  refused every shape that was not a Forms control. They now dispatch on the
  shape type: a Forms check box is read through `ControlFormat`, an ActiveX
  check box through its `OLEObject`, and any other shape, a Forms or ActiveX
  control that is not a check box, or a missing name is refused with a
  diagnostic. A mixed check box (`xlMixed`, or an ActiveX `Value` of `Null`)
  is refused on read, so the demo leaves its UI element unchanged and logs
  why. The helpers moved from `M_EXCEL_UI_DEMO` to `M_DEMO_BUILDER` as
  `DEMO_CB_TryGetState` and `DEMO_CB_TrySetState`, where the harness can call
  them; scenarios S31-S34 write and read both kinds of check box, both states,
  and every refusal. `Demo_CreateDemoSheet` still builds Forms check boxes,
  and nothing here describes the controls of a published demo workbook.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-14).** The demo
  template no longer resets an existing
  worksheet before checking its layout inputs
  ([#74](https://github.com/danielep71/VBA-EXCEL_UI/issues/74)). An empty
  `ContentColumns`, for example, used to be refused only after the sheet's
  shapes, tables and cells had been deleted. `DEMO_Sheet_BuildTemplate` now
  checks the sheet name against Excel's naming rules, the content and
  left-margin columns, and the body, freeze and hidden rows before it creates
  or resets anything, reading the worksheet grid from the workbook, and
  refuses a name that a chart sheet already holds. Column specifications are
  now parsed as column letters, so a value such as `C1`, which Excel used to
  read as a cell, is refused. `DEMO_Sheet_GetOrCreate` checks the name before
  adding a sheet and deletes the new sheet when the rename fails, and the
  template deletes a worksheet it created when it fails later. Rebuilding an
  existing worksheet remains destructive once the inputs are valid. Scenarios
  S35-S44 of `Demo_Test_RunCleanupChecks` cover invalid content columns and
  hidden rows on a populated sheet, an invalid name, a failed rename, a chart
  sheet holding the name and a valid rebuild; S13 now injects its template
  error and checks that the created sheet is removed.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-17).** The demo's
  title-bar read now captures `Err.LastDllError` in the statement right after
  its `GetWindowLong[Ptr]` call, in every compilation branch, instead of
  calling `GetLastError` after the conditional block
  ([#144](https://github.com/danielep71/VBA-EXCEL_UI/issues/144)). The
  `GetLastError` declarations are removed from `demo/`, and a failure now
  reads `GetWindowLong/GetWindowLongPtr failed reading the window style;
  Err.LastDllError=<n>; hWnd=<h>`. The gate's `WinAPI error capture` check now
  covers `demo/` as well as `src/` and `test/`, and its fixtures prove that a
  capture defect in a module of each folder is reported.
- **Checked on Excel 16.0 build 20430, 64-bit (2026-11-17).** Building the
  demo sheet no longer makes Excel query the printer driver for page breaks
  the template never adds
  ([#187](https://github.com/danielep71/VBA-EXCEL_UI/issues/187)).
  `DEMO_Sheet_BuildTemplate` now resets the sheet with
  `RemovePageBreaks:=False`, so a rebuild keeps manual page breaks that were
  already on the sheet. `DEMO_Sheet_Reset` with the default
  `RemovePageBreaks:=True` still removes them through `ResetAllPageBreaks`.
  Both write `DisplayPageBreaks` only when it reads `True`, through the new
  `DEMO_Sheet_HidePageBreaks`. Scenarios S45-S48 of
  `Demo_Test_RunCleanupChecks` check that a reset removes a manual row and
  column break and leaves the indicators hidden, writing `DisplayPageBreaks`
  at most once (`ResetAllPageBreaks` itself shows the indicators on Excel 16.0
  build 20430, 64-bit), and that a rebuild neither calls `ResetAllPageBreaks`
  nor writes `DisplayPageBreaks` and keeps the break; the source fixtures of
  the gate check the same contract. With an HP Smart Tank 7000 series as the
  default printer, `Demo_CreateDemoSheet` took 0.4 s and 0.5 s with no printer
  query; S45-S48 need a default printer whose driver can lay out pages
  ([#199](https://github.com/danielep71/VBA-EXCEL_UI/issues/199)).
- Fixed the active title-bar frame being trusted without the host agreeing it
  is active. Resolving `Window.hWnd` from the `Window` that
  `Application.ActiveWindow` just returned makes the pair internally
  consistent, but not current: during an SDI activation transition the resolved
  `Window` can already be the previously active frame. A fire-and-forget
  title-bar write would then modify the wrong window, and the snapshot capture
  would take that frame and later restore it reporting success.

  The pair is now sampled against `Application.hWnd` and refused when the two
  disagree. This narrows the race rather than closing it — both values can move
  during a transition, so no sampling order makes the pair provably current —
  and the header says so. What it buys is that a disagreement becomes visible
  instead of being acted on. No retry is attempted, for the same reason the
  quiet scope attempts no rollback: a retry is a second unverified observation.
  Reported by the Codex reviewer on
  [#63](https://github.com/danielep71/VBA-EXCEL_UI/pull/63).
- **Title-bar Window/hWnd identity is now paired and retained**
  ([#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45),
  [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)). Active capture
  reads `Window.hWnd` from the same retained Window object. Registry slots keep
  that object as their generation token and discard the slot when the retained
  object no longer owns the stored handle. **2026-10-28 status correction:**
  this is implemented identity checking, not completed same-hWnd generation
  proof. The control of that date changed the stored numeric handle; the
  same-hWnd regression that replaces it is described below. #45's public-path
  no-write evidence was certified on 2026-11-14.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-17).** The
  recycled-handle regression keeps the numeric hWnd unchanged
  ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32),
  `ICR-UI-112-P2-02`). `TST_Case_TitleBarSameHwndGenerationReuse` replaces
  `TST_Case_TitleBarSameStyleHandleReuse` in the title-bar pack and in the
  certification regression pack. On a temporary window it runs four passes:
  equal-zero owned bits with a hidden frame, a visible baseline and a refresh
  debt, and equal-nonzero owned bits with a refresh debt, each given once to a
  closed window's wrapper and once to another live window. The slot keeps the
  window's own hWnd and the window carries exactly the owned bits the slot
  last wrote, so neither the numeric scan nor the owned-bit check can reject
  it. One production lookup must then report no debt and leave no slot, and
  the next show must treat the window as new. The case fails when a baseline
  (`OwnedStyleBits`, `HasBaseline`), `ComponentHidden` or `RefreshPending`
  crosses to the window. With the retained-Window check removed, the source
  predicts a failure at `TST_Case_TitleBarSameHwndGenerationReuse.Crossed` in
  the first pass; that control has not been run on Excel.
- **Certified on Excel 16.0 build 20527, 64-bit (2026-11-27).** A title bar is now visible only when the complete
  `WS_CAPTION` mask is set ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)).
  `WS_CAPTION` is `WS_BORDER` | `WS_DLGFRAME`, and the merged correction tested
  `(style And WS_CAPTION) <> 0`, so a style or baseline carrying only one of
  the two bits counted as a caption. The visibility reader, the show fallback
  condition and both show readbacks (the no-op branch and the post-write
  branch) now test `(style And WS_CAPTION) = WS_CAPTION`. A show uses the
  stored baseline only when one was captured and it carries the complete
  mask; a missing, all-zero, captionless, `WS_BORDER`-only or
  `WS_DLGFRAME`-only baseline falls back to the full owned frame merged into
  the live style, so unrelated bits are kept. A show whose readback lacks the
  complete mask returns `False` with a `TitleBar` diagnostic, including on the
  no-op branch. The demo's `Demo_TryGetTitleBarVisibility` and the test
  harness's two visibility readers use the same rule, and the harness decides
  it from `WS_BORDER` and `WS_DLGFRAME` separately, so the expectation is not a
  copy of the production expression. The merged `HasBaseline` correction and
  the bounded negative control under #66 (passed on 2026-11-14) are unchanged.
  Supported public API unchanged. Needs
  `Test_EXCEL_UI_RunReleaseCertification` on Excel before the issue closes.

- Fixed four public destructive runners clearing a snapshot they had just
  refused because it belonged to the caller. Their precondition checks now run
  before the error handler is armed, and cleanup clears only a snapshot the
  runner actually created. A pack-dispatched regression case exercises all four
  refusal numbers, sources and descriptions and verifies four independent
  capture-mutate-restore lifecycles. Mutation runs against the v1.1.2 runner
  shapes fail on the caller-owned snapshot survival assertion
  ([#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43)).
- Fixed the quiet-update scope recording an attempted change as an achieved
  one. `UI_RuntimeBeginQuietUpdate` set its ownership flag immediately after
  writing `Application.ScreenUpdating = False`, under `On Error Resume Next`, so
  a write the host refused or silently ignored left no trace and the scope
  claimed a transition it had never made. `UI_RuntimeEndQuietUpdate` then wrote
  a value back on the strength of that flag — over a caller's own setting. The
  procedure header had promised the opposite behavior since v1.1.0; the
  statements never enforced it.

  Ownership now follows a readback. The scope reads `ScreenUpdating` on entry,
  writes only when it was enabled, reads it again, and claims ownership only
  when that second read reports suppression. A failed entry read, an ineffective
  write or a failed readback all leave the flag `False`, and the matching exit
  therefore writes nothing. No rollback is attempted after a failed readback:
  that would be a second unverified write, and detecting the resulting host
  mismatch at the end of a run belongs to certification
  ([#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26)).

  Both `ByRef` outputs are now set before anything fallible runs.
  `OldScreenUpdating` was previously left untouched when the entry read failed,
  so it carried whatever the caller happened to pass in — which the code then
  read as "already suppressed".
- Repaired both independent review archives in `docs/`, which carried 669
  backslash escapes between them from having been edited in a WYSIWYG editor.
  Headings read `1\. Executive assessment`, module names read `M\_EXCEL\_UI`, and
  a horizontal rule read `\---`; the documents had rendered as literal
  backslashes since v1.1.0. Every backslash in both files preceded an escapable
  Markdown character and none was meaningful, so the repair removes escapes and
  changes nothing else: line, heading, fence and table-row counts are identical
  before and after, and each repaired file equals the original with backslashes
  deleted.
- Fixed the escaped-Markdown check collapsing every fence to three characters.
  A four-backtick block was closed by the first three-backtick line inside it,
  and everything after that was read as prose. A closing fence must now use the
  same character and be at least as long as the one that opened it.
- Fixed the private-document denylist being case-sensitive. `fnmatch` compares
  case-sensitively on Linux, which is where the gate runs, so a file named
  `independent_code_review_v1.1.2.md` passed every pattern while being exactly
  the document they exist to exclude — and would have been caught only on a
  maintainer's Windows machine, the one place the check is optional. Paths and
  patterns are now case-folded.
- Fixed the escape diagnostics reporting only a count and a character set. A
  finding read `3 escaped Markdown character(s) (-_)`, which says how many and
  which kinds but not what to look for. It now lists the exact sequences.
- Fixed a duplicated `import fnmatch` and a `SyntaxWarning` under Python 3.12
  from unescaped examples in the checker's own docstring.
- Fixed the static gate exiting successfully when one of its own checks raised.
  The traceback went to standard error, `sys.exit(main())` never ran, and the
  process returned zero, so a continuous-integration step reading only the
  status code would have reported a crashed gate as a pass. A check that raises
  is now recorded as a finding naming the check and the exception.
- Fixed the release-state check reading `VERSION` unconditionally. When the file
  was absent — which `required-files` had already reported one check earlier —
  the read raised and killed the run before any finding was printed, so the gate
  said less about a missing file than it would have said about a malformed one.
- Fixed `required-files` accepting a directory in place of a file. Creating
  `VERSION/` rather than `VERSION` satisfied the existence test and then failed
  everywhere downstream with a less obvious message.
- Fixed the public API gate detecting only the appearance or disappearance of a
  member. Recording module, kind and name left every compatibility-breaking
  change to an existing member invisible: a reordered parameter, a `ByVal`
  turned `ByRef`, a changed type or default, a widened return type or a
  renumbered enum member could break every caller while the check stayed green.
  Reordering the arguments of `UI_SetExcelUI`, or renumbering `UI_Hide`, now
  fails the gate and names the declaration on both sides
  ([#47](https://github.com/danielep71/VBA-EXCEL_UI/issues/47)).
- Fixed the repository checker treating any forbidden-looking file present in
  the working directory as if it were tracked. That made a correctly ignored
  local demo workbook or release artifact fail the gate even though the
  repository policy explicitly permits local staging. The gate now evaluates
  the index-backed file set and fails the state that actually matters: a
  forbidden artifact entering version control.
- Fixed the opposite policy gap by detecting tracked files that the current
  ignore rules would hide from an ordinary working-tree review.
- **Certified on Excel 16.0 build 20430, 64-bit (2026-11-06).** Title-bar
  WinAPI failures now report the error their own call left, captured before
  anything else could replace it ([#27](https://github.com/danielep71/VBA-EXCEL_UI/issues/27),
  `ICR-UI-112-P3-05`). **M_EXCEL_UI_TITLEBAR** and the regression helpers
  clear the thread last-error immediately before each `GetWindowLong[Ptr]`,
  `SetWindowLong[Ptr]` and `SetWindowPos` call and copy the result and
  `Err.LastDllError` to locals in the next statement. The `GetLastError`
  declarations are removed. A zero style with no captured error is a valid
  value; with one, the call fails with text naming the exported API, the
  operation, the error and the hWnd, for example
  `GetWindowLongPtrA failed; operation=read GWL_STYLE; LastDllError=1400; hWnd=<h>`,
  where it used to read `GetWindowLong/GetWindowLongPtr failed; GetLastError=<n>`.

  The new `UI_InternalInjectWindowStyleFault` seam adds one
  `[project-public]` manifest line; `[supported]` is unchanged and no public
  procedure, parameter, enum value or default changes. It drives the
  eight-branch `TST_Case_TitleBarApiErrorCapture` case through a valid zero,
  an injected DLL error and an error left by an earlier call, on the read and
  the write; both title-bar runs register it. The static gate's new
  `WinAPI error capture` check rejects, in each compilation, a capture that
  follows another statement or an `On Error`, an ambiguous-zero call without
  an adjacent `SetLastError 0`, and a `GetLastError` declaration.
- Fixed the Markdown scanner behind the **markdown links**, **markdown
  escapes**, **documented commands** and release-state checks reading fenced
  code blocks inside list items as if they were at the top level
  ([#150](https://github.com/danielep71/VBA-EXCEL_UI/issues/150)). A fence
  after a list marker (`` - ```text ``) was missed, and its closing fence then
  opened a block that hid every heading after it, so a working link to a later
  heading was reported as broken. A fence indented four spaces under an ordered
  item was read as prose, so a path such as `C:\_scratch\file` in it was
  reported as escaped Markdown. The scanner now tracks bullet and ordered list
  items and reads a fence up to three columns past its item's content column;
  outside every list, four spaces still make indented code that opens no
  fence. Items end where CommonMark 0.31.2 ends them: an empty item at the
  blank line after it, an item before a marker of another list type,
  delimiter or bullet whatever its number, and a comment block with its item;
  a setext underline (`===` or `---`) ends a paragraph unless the paragraph
  holds only link reference definitions. Where the specification's reference
  parser and GitHub's renderer disagree, the scanner follows GitHub. The unit
  tests check the item boundaries of every list example in the specification
  (253 to 325) except four lists inside block quotes, and every link reference
  definition example (192 to 218); block quotes, HTML blocks other than
  comments and headings inside list items stay out of scope, and tests pin
  that behaviour.

### 📖 Documentation

- The README, INSTALLATION, CONTRIBUTING, the title-bar module header and the
  procedure headers of the visibility reader and the show worker describe the
  complete-mask rule for a title bar, `(style And WS_CAPTION) = WS_CAPTION`,
  instead of only the zero-baseline case
  ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)).
- Brought the review finding crosswalk, the erratum to v1.1.2 and the
  release-blocker tables up to date with the issues as of 2026-11-15 (#48).
  Every disposition now starts with its issue's state, and the table names the
  current issue and the current v1.1.2 identifier in explicit columns. The
  rows record that #45 is closed, that #6's bounded negative control passed
  under #66, that #38 is certified and open only for its Wiki criterion, and
  that #37 and #47 are implemented and open for release-time evidence. The
  demo corrections #70, #73 and #74 are recorded as checked on Excel, and the
  #38 runtime correction as certified. The README carries an erratum to its
  v1.1.2 release notes: the recycled-handle and self-test corrections were
  incomplete, and #43 corrected the self-test at
  `32baef384ee306082483ea5dcaf40abfe3224118`. The README and INSTALLATION
  state that a visible title-bar baseline requires `WS_CAPTION`, not merely a
  non-zero owned-bit value.
- Refreshed the crosswalk and the release-blocker tables with the issue states
  of 2026-12-07 (#48): #35, #42, #31, #28 and #47 are closed, the achieved-state
  unit of #28 is recorded as certified, and the at-a-glance table no longer
  lists title-bar defects as open.
- `docs/GOVERNANCE.md` states when a merge of `main` into the release branch
  needs no new automated review: only when its diff against the release branch
  is empty; the required check still runs, and any other merge-back or rebased
  pull request is reviewed as usual (#189).
- Corrected the Markdown documents for accuracy against the repository, its
  tooling and the issue states: the release guides (#175), this changelog's
  Unreleased section (#176), the README, INSTALLATION, the repository
  structure and the code of conduct (#177), and the contributor, governance and
  security documents (#178).
- Gave reference material its own documents (#157). `docs/VBA_HOUSE_STYLE.md`
  holds the rules for the source that `CONTRIBUTING.md` used to carry: line
  endings, exported-source rules, formatter verification, the bounded VBA
  analyzer, WinAPI error capture, public contracts and compatibility, the demo
  cleanup contract, Excel state ownership and the project engineering contract.
  `docs/GOVERNANCE.md` holds the base-branch policy, the rulesets, pull-request
  and review-thread rules, the versioned repository settings, pinned Actions
  and Dependabot, and points to `docs/ISSUE_LABELS.md` for labels.
  `docs/REPOSITORY_STRUCTURE.md` holds the file tree from `README.md` and the
  directory table from `CONTRIBUTING.md`. `CONTRIBUTING.md` keeps the
  contributor workflow and links to all three; the rules are moved, not
  changed.
- Removed `docs/VBA-EXCEL_UI_v1.1.3_IMPLEMENTATION_SEQUENCE.md` (#157). It
  copied issue bodies and had already drifted from them; the order of the work
  lives in each issue's Planning and Dependencies sections.
- Added a weekly, non-blocking check of every external link in the tracked
  Markdown files (#85). Broken links fail the scheduled run and are listed in
  its summary; links inside the repository remain part of the required gate.
- Shortened the pull-request template from 348 to 199 lines (#89). Every
  verification table, including the Excel-execution table and its
  `INCOMPLETE` state, is unchanged; the classification and surface lists, the
  documentation, regression, security and risk lists, and the four
  project-specific review profiles moved to the new pull request reference in
  `CONTRIBUTING.md`.
- Wrote my decisions and responsibilities in first person in
  `CODE_OF_CONDUCT.md`, `CONTRIBUTING.md`, `RELEASING.md` and `INSTALLATION.md`,
  and replaced the `.gitattributes` renormalization recipe, whose `--dry-run`
  listed every tracked file, with one that stages, inspects and can undo the
  change (#88).
- Corrected the pull-request template, which told reviewers the manifest gate
  proved only that exported names matched the file. It now proves parameter
  order and names, passing mode, types, `Optional` status, defaults, return
  types and enum values. Understating a gate invites a signature change to pass
  unexamined. The template still says what the gate does not prove: a procedure
  whose declaration is untouched can change what it does, and behavior belongs
  in the reviewer's own statement.
- Documented what a track badge claims and when the wiki and the repository
  legitimately disagree. `wiki_tracks-v1.1.3` means a page was written against
  the v1.1.3 contract, not that the tag exists — the wiki is reviewed before the
  tag is cut, so a badge that could only be written afterwards would make the
  gate impossible to satisfy at the moment it matters. The resulting release
  window is now written down in order: bump `VERSION`, watch the gate go red,
  re-badge the wiki, and do all of it before the release freeze, because
  `VERSION` is tracked and wiki edits are not.
- Documented that Markdown is edited as text and never in a WYSIWYG editor, with
  what the residue looks like and why the check ignores fenced blocks. Documented
  the private v1.1.2 review boundary: cite `ICR-UI-112-*` finding identifiers,
  never quote or attach the document.
- Separated three promises in **README.md**, **CONTRIBUTING.md** and the
  pull-request template that were previously blurred together. External
  compatibility applies to the `[supported]` facade. A `[project-public]` change
  only has to be deliberate. Replacing all four `src/` modules together is a
  deployment rule that holds even when the external API is untouched, because
  internal boundaries can move in a patch release without any caller-visible
  change.
- Replaced **CODE_OF_CONDUCT.md** with a project-specific collaboration policy
  covering respectful, evidence-led technical review; reproducible claims;
  security and privacy; attribution and licensing; maintainer enforcement; and
  appeal and correction paths.
- Rebuilt **INSTALLATION.md** as the authoritative four-module, source-first
  deployment and upgrade guide. It now separates source compatibility from
  runtime certification and covers supported hosts, macro security, compile and
  smoke tests, public APIs, target scopes, snapshot ownership, emergency
  recovery, upgrades, troubleshooting, removal and release verification.
- Added an explicit current-release boundary section to **INSTALLATION.md** so
  v1.1.2 Ribbon, title-bar, snapshot and certification limitations are not
  masked by generic success wording.
- Replaced **SECURITY.md** with a complete project-specific security policy
  covering private disclosure, supported versions, same-process VBA trust,
  fixed Ribbon commands, owned-bit native-frame mutation, snapshot identity and
  ownership, diagnostic sensitivity, macro-enabled artifacts, supply-chain
  limits, repository automation, secrets, future Windows/Excel runners and
  coordinated disclosure.
- Corrected security and installation language so hidden Excel UI is never
  represented as authorization, confidentiality, segregation of duties or
  another security boundary.
- Updated contributor templates to distinguish hosted static analysis from
  Excel execution and to prohibit evidence from an earlier or merely similar
  source state being presented as certification of the final PR head.
- Kept confidential, credential-bearing, client and other private material out
  of issue, pull-request, certification and release-artifact guidance.
- Realigned the issue templates with current policy, so intake reflects the
  snapshot-precondition and ownership rules the destructive runners now
  enforce rather than the behavior they had at v1.1.2.
- Corrected commentary in **tools/check_repo.py**, **tools/reformat.py** and
  **tools/wiki_badges.py** that overstated what each tool proves. The gate is
  now described as deciding from the checkout and the Git index rather than
  from repository text alone; the formatter no longer claims every
  transformation is line-local, since Option hoisting is module-wide, nor that
  its fixtures prove behavior-neutrality across every VBA construct — #52 owns
  that; and the badge checker no longer counts pages it cannot know. One
  fixture label was corrected from describing an unclosed fence to describing a
  closed one, which is what it actually tests. No executable statement changed:
  comparing the abstract syntax trees with docstrings and string values
  normalized shows all three unchanged.
- Corrected commentary in both workflows. The static-checks header no longer
  says nothing has *ever* carried a status check, which stopped being true when
  that workflow landed, and no longer dates the `actions/checkout@v4` pointer
  move relative to the current pin. The label-colour workflow now states its
  own scope: it updates the colour of existing labels only, creates and deletes
  nothing, and its `issues: write` permission is confined to that one job.
- Corrected current documentation that still described reopened or completed
  work incorrectly: the README no longer calls v1.1.2 title-bar identity or
  first-allocation diagnostics complete; INSTALLATION and SECURITY distinguish
  tagged v1.1.2 defects from #43/#26 corrections already on the release branch;
  the security workflow inventory now includes the Wiki gate and immutable
  Action pins; and the Ribbon SDI note routes fail-closed restore to #23 and
  activation behavior to #44.

### 🔐 Security

- Closed a supply-chain gap in continuous integration. Both Actions in the
  static-checks workflow referenced moving version tags, so a compromise of an
  upstream Action account would have reached this repository on the next run
  with no change to any file here. They are now pinned to immutable commits and
  the pin policy is enforced by the gate rather than by memory.
- Extended ignored secret-material coverage to include common private-key and
  certificate formats while stating explicitly that ignore rules are not a
  substitute for credential rotation after exposure.
- Documented the production Ribbon command surface as fixed internally
  generated Excel 4 macro text rather than caller-controlled executable input.
- Documented the native title-bar trust boundary: only the component-owned
  frame bits may be merged, handle liveness is not object identity, and
  Window/hWnd pairing and handle reuse require explicit review.
- Added least-privilege and isolation requirements for any future self-hosted
  Windows/Excel runner. Static testing, runtime execution, signing and release
  publication remain separate trust stages.
- Hardened continuous integration further (#76, #77, #78). The static-checks
  checkout no longer leaves its token in the working copy, jobs have time
  limits, superseded pull-request runs are cancelled, and the required job pins
  an exact Python release on a fixed runner image, with a non-required job on
  the minimum supported Python 3.11. Dependabot proposes updates to the pinned
  Actions, CodeQL scans the Python tooling and the workflows, and actionlint
  lints every workflow after proving it rejects an invalid one.
- Versioned the repository rulesets in `.github/rulesets/` and added a daily,
  read-only **Ruleset drift** check that fails when a live ruleset is weakened,
  disabled, deleted or not versioned (#87). `CONTRIBUTING.md` no longer
  describes a direct-push route that the `main` ruleset forbids.
- Versioned the other repository settings in `.github/repository-settings.json`
  — merge methods and repository features, secret scanning and push
  protection, Dependabot alerts and security updates, private vulnerability
  reporting, and the GitHub Actions policy — and added
  `tools/check_settings.py` to the **Ruleset drift** workflow (#161). It fails
  when a live setting differs, and reports the settings that only an
  administrator can read as not verifiable instead of passing them.

### ✅ Validation

The `release/v1.1.3` branch passes `python3 tools/verify.py --ci`, the single
command that runs every static check in one declared order. The run below is
from 2026-11-11:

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

Its first step is the static gate, which runs these 37 checks in this order.
An earlier version of this list predated the newer checks and named three
(procedure structure, `PtrSafe` declarations, duplicate procedures) that the
VBA analyzer has since replaced (#31). The inventory and fixture-count lines
are omitted:

~~~text
python3 tools/check_repo.py

  ok    repository policy
  ok    repository policy self-test
  ok    module inventory
  ok    VBA project manifest
  ok    required files
  ok    module names
  ok    option policy
  ok    encoding and line endings
  ok    banner rule widths
  ok    house labels
  ok    VBA analyzer
  ok    VBA analyzer self-test
  ok    title-bar control regression
  ok    WinAPI error capture
  ok    demo cleanup regression
  ok    public API manifest
  ok    public API self-test
  ok    supported API declaration
  ok    workflow pin policy
  ok    workflow policy self-test
  ok    branch coverage
  ok    branch coverage self-test
  ok    wiki badge self-test
  ok    release state
  ok    review finding crosswalk
  ok    release state self-test
  ok    repository hygiene
  ok    markdown links
  ok    markdown escapes
  ok    markdown escape self-test
  ok    documented commands
  ok    documented commands self-test
  ok    label catalogue
  ok    private review denylist
  ok    private review denylist self-test
  ok    house-style formatter
  ok    formatter self-test

RESULT: PASS
~~~

Each policy that could silently accept everything carries its own fixtures, and
all three pass alongside the gate:

~~~text
python3 tools/reformat.py --selftest
ok   self-test: 9 historical rules and extended lexical/write fixtures hold

python3 tools/vba_api.py --selftest
ok   self-test: 67 API-contract rules hold

python3 tools/wiki_badges.py --selftest
ok   self-test: 14 wiki-badge rules hold
~~~

The API contract gate was additionally exercised by mutation rather than by
inspection. Applied one at a time to the real facade and reverted after each,
a `ByVal` turned `ByRef`, a dropped `Optional`, a changed enum value, a changed
default, a renamed parameter and a changed return type each produced a
`[supported]` finding; flipping the passing mode in only the `#Else` arm of
`UI_TryGetActiveTitleBarHwnd` was reported as a divergence between the two
compilations rather than folded away.

The declaration gate was exercised the same way. Renumbering a `UIVisibility`
member and regenerating the manifest still fails while the changelog claims the
facade is unchanged, and passes once the row names a release type. That is the
loop the check exists to close: regenerating the manifest to clear a finding
records the change but does not yet declare it.

The individual facade differences are reported as notes rather than findings.
Raising them through the failure path made the gate reject the very change it
had just been correctly told about, which trains a reader to regenerate the
manifest again instead of reading the report.

Deleting the `#Else` arm of `UI_TryGetActiveTitleBarHwnd`, replacing that arm
with `#ElseIf Mac Then`, and adding a second `#If Win64` declaration beside the
existing `#If VBA7` one are all reported. None was before. The recorded
manifest is unchanged by the effective-predicate work, because every
conditional member in the tree sits in a two-arm block where the two forms
agree.

The fixtures were checked against the implementation they replaced rather than
only against the current one. With the arm predicate reverted to the arm's own
label, the two isolated cases fail and everything else passes:

~~~text
effective_predicate reverted to local labels -> 2 failure(s)
  - changing a preceding predicate changes an isolated #ElseIf arm
  - changing preceding predicates changes an isolated final #Else arm
correct implementation                       -> 0 failure(s)
~~~

This is **static validation**, not release certification:

- hosted static checks are not an exact-source certification of a release head;
- hosted static checks do not execute Excel or VBA;
- the Excel certifications recorded below cover candidate heads, not the final
  v1.1.3 head;
- no claim is made for Win32 or Office 32-bit runtime execution, and none is
  planned (#51);
- final evidence must be regenerated against the exact reviewed release head.

#### Excel runtime evidence

Static checks do not execute the Excel behavior under test.

On 2026-11-06, `Test_EXCEL_UI_RunReleaseCertification` passed on four
candidate heads on Excel 16.0 build 20430 x64, Windows 11 10.0.26200, each
with `RESULT: PASS | COMPLETE | units=3 failed=0 skipped=0 cleanup=OK`, and
`tools/check_excel_evidence.py` accepted each evidence folder (9/9):

| Head | What it certified |
|---|---|
| `e43837d` | The Ribbon owner identified by its frame handle (#23), run through `tools\Certify-EXCEL_UI.cmd` (#128) |
| `fdaf91b` | Certification unit isolation (#135) and buttons without a macro (#129), in evidence folder `EXCEL_UI-certification-fdaf91b6d2db-20261106-143828` |
| `ea50bfc` | The merged Ribbon fail-closed restore (#23), in evidence folder `EXCEL_UI-certification-ea50bfc13efc-20261106-150346` |
| `02965d7` | WinAPI error capture (#27), in evidence folder `EXCEL_UI-certification-02965d76e353-20261106-154555` |

On the same host, `Demo_Test_RunCleanupChecks` of the `02965d7` demo
configuration reported
`DEMO CLEANUP CHECKS: PASS | scenarios 14, failed 0 | checks 89, failed 0`
(#71). The VBA export of `fdaf91b` matched its commit:
`RESULT=PASS; modules=5; differences=0; binding=VERIFIED` (#128).

Earlier recorded Excel 16.0 x64 runs cover five correction areas: #43
caller-snapshot preservation, #26 quiet-scope ownership, #45 object/native
frame pairing, #32 frame-registry generation identity, and #6 captionless show
recovery. Positive runs do not establish that every defect has a valid negative
control or is ready to close.

`Test_EXCEL_UI_RunAll` passed with the caller-snapshot and quiet-scope cases;
`Test_EXCEL_UI_RunOwnershipCleanupChecks` passed standalone at the #43 closure
head `32baef3`. The quiet-scope implementation was tested at `c143554`, with
its documentation correction at `02de0ab`. The later title-bar and full packs
passed at `adc9271`, before PR #63 merged at `3d8fcdcf`. These are historical
candidate results, not a new Excel run against the current documentation head.
The owned-cleanup runner remains standalone because its inner certification
call must exercise the snapshot refusal rather than corrupt active accounting.

Ten throwaway variants were produced; none was committed. Their outcomes differ:

| Correction | Variants | Recorded outcome and proof limit |
|---|---:|---|
| #43 caller-owned refusal | 4 | Reverting each destructive runner separately failed its own `.Survived` assertion after the exact refusal passed, with no earlier failure. |
| #43 owned cleanup | 1 | Skipping owned cleanup failed `.SelfTestSuccess.SnapshotReleased` after normal self-test completion. |
| #26 quiet ownership | 2 | The old procedure failed the entry-read branch; removing only readback verification failed the ineffective-write branch while entry-read coverage still passed. No dedicated End-side mutation was run. |
| #45 active-frame pairing | 1 | Removing the active native-frame comparison failed `TST_Case_ActiveFramePairRefusesMismatch.Disagreed.Refused` (`expected=False actual=True`). Untouched-frame evidence on every public refusal was certified on 2026-11-14 (#45). |
| #32 generation proof | 1 | Removing retained-Window proof failed `TST_Case_TitleBarSameStyleHandleReuse`. The seam also changes the numeric hWnd, so this is not a valid same-hWnd, changed-generation negative control; equal-handle proof remains open. |
| #6 captionless recovery | 1 | Restoring the v1.1.2 condition hung `TST_Case_TitleBarShowRejectsCaptionlessBaseline` before cleanup in both packs. Excel required termination. This was an attempted mutant, not negative-control evidence. The bounded rerun of 2026-11-14 (#66) failed at `CaptionlessBaseline.ShowReportsSuccess`, restored the frame and left Excel usable. |

Thus eight variants produced useful detecting failures, one generation control
has insufficient isolation, and one attempt hung before #66 bounded it. #6 now has
a completed negative control, and its complete composite `WS_CAPTION` mask
correction was certified on Excel on 2026-11-27 (the mutant variants added
with it were not run on Excel); #6, #45 and #32 are closed. The #32 row records
the earlier distinct-handle seam. The same-hWnd regression that replaced it
passed on Excel on 2026-11-17; its mutant was checked against a model of the
registry logic, not run on Excel.

This is runtime evidence for candidate heads, not final release certification.
No frozen v1.1.3 head is certified by these results, and 32-bit Office is not
certified (#51). Disposable source belongs in `/.mutation-scratch/`; reviewed
results must be preserved separately.

### 🔗 Compatibility

| Question | Current Unreleased answer |
|---|---|
| Existing VBA calls affected | None so far |
| Public API changed | No |
| Production modules changed | Yes — runtime, snapshot and title-bar modules; `M_EXCEL_UI` in comments only |
| Demo modules changed | Yes — `M_DEMO_BUILDER` (#70, #71, #73, #74, #129); `M_EXCEL_UI_DEMO` (#70, #73); `M_DEMO_CLEANUP_TESTS` is new (#71) and extended (#70, #73, #74) |
| Runtime behavior changed | Quiet-update ownership; Ribbon restore fails closed when the captured window is closed or not active (#23); title-bar WinAPI failure text names the API, the operation, `LastDllError` and the hWnd (#27); title-bar identity/recovery paths; remaining title-bar corrections and proof are tracked explicitly |
| Workbook migration required for this batch | Replace all four production modules together; no caller-code edit |
| Developer tooling behavior changed | Yes — repository hygiene evaluates the Git index, and the public API gate now protects full declarations |
| Intended release type | Patch |

The remaining v1.1.3 runtime corrections can change defective behavior while
remaining backward-compatible. Their final compatibility assessment belongs to
the commits that implement and certify them, not to this documentation batch.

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

Dispositions are as of 2026-12-07 and are updated with the issues.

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
| `ICR-UI-111-P1-01` | v1.1.1 | [#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23) | `ICR-UI-112-P1-01` | Open (v1.1.3); fail-closed restore certified on Excel 16.0 build 20430 x64 (2026-11-06); open until the README and Wiki describe it (#53, #36) |
| `ICR-UI-111-P2-01` | v1.1.1 | [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32) | `ICR-UI-112-P2-02` | Closed (v1.1.3); retained-Window generation identity merged (PR #63) and the same-numeric-hWnd regression certified on 2026-11-17 (PR #198); the v1.1.2 closure was incomplete, see the erratum below |
| `ICR-UI-111-P2-02` | v1.1.1 | [#33](https://github.com/danielep71/VBA-EXCEL_UI/issues/33) | — | Closed; corrected in v1.1.2 |
| `ICR-UI-111-P2-03` | v1.1.1 | [#34](https://github.com/danielep71/VBA-EXCEL_UI/issues/34) | — | Closed; corrected in v1.1.2 |
| `ICR-UI-111-P2-04` | v1.1.1 | [#35](https://github.com/danielep71/VBA-EXCEL_UI/issues/35) | `ICR-UI-112-P2-05` | Closed (v1.1.3); full cleanup proof certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| `ICR-UI-111-P3-03` | v1.1.1 | [#36](https://github.com/danielep71/VBA-EXCEL_UI/issues/36) | `ICR-UI-112-P3-01` | Open (v1.1.3) |
| `ICR-UI-111-P3-07` | v1.1.1 | [#38](https://github.com/danielep71/VBA-EXCEL_UI/issues/38) | `ICR-UI-112-P3-04` | Open (v1.1.3); corrected and certified on Excel 16.0 build 20430 x64 (2026-11-14); open until the Wiki states the degradation contract (#53) |
| `ICR-UI-111-P3-08` | v1.1.1 | [#37](https://github.com/danielep71/VBA-EXCEL_UI/issues/37) | `ICR-UI-112-P3-07` | Open (v1.1.3); implemented; open until the v1.1.3 tag run and its release-evidence link exist; the CI supply-chain finding, not `ICR-UI-112-P3-08` |
| `ICR-UI-112-P1-01` | v1.1.2 | [#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23) | — | Open (v1.1.3); fail-closed restore certified on Excel 16.0 build 20430 x64 (2026-11-06); open until the README and Wiki describe it (#53, #36) |
| `ICR-UI-112-P2-01` | v1.1.2 | [#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45) | — | Closed; certified on Excel 16.0 build 20430 x64 (2026-11-14) |
| `ICR-UI-112-P2-02` | v1.1.2 | [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32) | — | Closed (v1.1.3); retained-Window generation identity merged (PR #63) and the same-numeric-hWnd regression certified on 2026-11-17 (PR #198) |
| `ICR-UI-112-P2-03` | v1.1.2 | [#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6) | — | Closed (v1.1.3); bounded negative control passed (#66, 2026-11-14); the complete `WS_CAPTION` mask correction certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| `ICR-UI-112-P2-04` | v1.1.2 | [#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43) | — | Closed; corrected on `release/v1.1.3` at `32baef384ee306082483ea5dcaf40abfe3224118` |
| `ICR-UI-112-P2-05` | v1.1.2 | [#35](https://github.com/danielep71/VBA-EXCEL_UI/issues/35) | — | Closed (v1.1.3); full cleanup proof certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| `ICR-UI-112-P2-06` | v1.1.2 | [#42](https://github.com/danielep71/VBA-EXCEL_UI/issues/42) | — | Closed (v1.1.3); mandatory case inventory certified on Excel 16.0 build 20527 x64 (2026-11-27) |
| `ICR-UI-112-P2-07` | v1.1.2 | [#46](https://github.com/danielep71/VBA-EXCEL_UI/issues/46) | — | Open (v1.1.3) |
| `ICR-UI-112-P2-08` | v1.1.2 | [#47](https://github.com/danielep71/VBA-EXCEL_UI/issues/47) | — | Closed (v1.1.3); the v1.1.2 and v1.1.3 supported facades are identical at `398c1ec`; the comparison is repeated against the tagged head under #49 |
| `ICR-UI-112-P2-11` | v1.1.2 | [#48](https://github.com/danielep71/VBA-EXCEL_UI/issues/48) | — | Open (v1.1.3); this crosswalk and the erratum below are part of it |
| `ICR-UI-112-P2-12` | v1.1.2 | [#49](https://github.com/danielep71/VBA-EXCEL_UI/issues/49) | — | Open (v1.1.3) |
| `ICR-UI-112-P3-01` | v1.1.2 | [#36](https://github.com/danielep71/VBA-EXCEL_UI/issues/36) | — | Open (v1.1.3) |
| `ICR-UI-112-P3-02` | v1.1.2 | [#31](https://github.com/danielep71/VBA-EXCEL_UI/issues/31) | — | Closed (v1.1.3); unresolved-call analysis and manifest resolution in the gate; tooling only, no Excel run needed |
| `ICR-UI-112-P3-03` | v1.1.2 | [#50](https://github.com/danielep71/VBA-EXCEL_UI/issues/50) | — | Closed (v1.1.3); certification fails closed when a record cannot be stored, certified on 2026-11-17 (PR #198) |
| `ICR-UI-112-P3-04` | v1.1.2 | [#38](https://github.com/danielep71/VBA-EXCEL_UI/issues/38) | — | Open (v1.1.3); corrected and certified on Excel 16.0 build 20430 x64 (2026-11-14); open until the Wiki states the degradation contract (#53) |
| `ICR-UI-112-P3-05` | v1.1.2 | [#27](https://github.com/danielep71/VBA-EXCEL_UI/issues/27) | — | Closed; corrected on `release/v1.1.3`; certified on Excel 16.0 build 20430 x64 (2026-11-06) |
| `ICR-UI-112-P3-06` | v1.1.2 | [#28](https://github.com/danielep71/VBA-EXCEL_UI/issues/28) | — | Closed (v1.1.3); achieved-state verification certified on Excel 16.0 build 20527 x64 (2026-12-07) |
| `ICR-UI-112-P3-07` | v1.1.2 | [#37](https://github.com/danielep71/VBA-EXCEL_UI/issues/37) | — | Open (v1.1.3); implemented; open until the v1.1.3 tag run and its release-evidence link exist |
| `ICR-UI-112-P3-08` | v1.1.2 | [#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51) | — | Not planned: support narrowed to 64-bit Office, the only certified bitness; the x86 and second-build finding, not `ICR-UI-111-P3-08` |
| `ICR-UI-112-P3-09` | v1.1.2 | [#52](https://github.com/danielep71/VBA-EXCEL_UI/issues/52) | — | Closed; corrected on `release/v1.1.3`; tooling only, no Excel run needed |
| `ICR-UI-112-P3-10` | v1.1.2 | [#29](https://github.com/danielep71/VBA-EXCEL_UI/issues/29) | — | Closed; corrected on `release/v1.1.3`; tooling only, no Excel run needed |
| `ICR-UI-112-P3-11` | v1.1.2 | [#53](https://github.com/danielep71/VBA-EXCEL_UI/issues/53) | — | Open (v1.1.3) |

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
| [#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23) | Ribbon wrong-target restoration fails closed | Certified on Excel 16.0 build 20430 x64 (2026-11-06); open until the README and Wiki describe it (#53, #36) |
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
| [#46](https://github.com/danielep71/VBA-EXCEL_UI/issues/46) | Exact-source certification evidence | Open |
| [#37](https://github.com/danielep71/VBA-EXCEL_UI/issues/37) | Tag CI and immutable Action pins | Implemented; open until the v1.1.3 tag run and ruleset evidence exist |
| [#47](https://github.com/danielep71/VBA-EXCEL_UI/issues/47) | Full public API contract gate | Closed; supported facade unchanged from v1.1.2 at `398c1ec`; repeated on the tagged head under #49 |
| [#48](https://github.com/danielep71/VBA-EXCEL_UI/issues/48) | Accurate v1.1.2/v1.1.3 closure documentation | Open |
| [#49](https://github.com/danielep71/VBA-EXCEL_UI/issues/49) | Exact-head review and certification gate | Open |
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

[Unreleased]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.1.2...HEAD
[1.1.2]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.1.1...v1.1.2
[1.1.1]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.1.0...v1.1.1
[1.1.0]: https://github.com/danielep71/VBA-EXCEL_UI/compare/v1.0.1...v1.1.0
[1.0.1]: https://github.com/danielep71/VBA-EXCEL_UI/releases/tag/v1.0.1
