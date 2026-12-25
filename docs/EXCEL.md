# 🧪 Excel tooling

The scripts in `tools/` build workbooks from this checkout, check a workbook's
VBA against a commit, certify a commit and run every Excel check:

| Task | Command | Section |
| --- | --- | --- |
| Import modules into a workbook | `tools\Sync-EXCEL_UI-VBA.cmd` | [Workbook synchronization](#workbook-sync) |
| Check a workbook's VBA against a commit | `python3 tools/compare_vba_export.py` | [Source round trip](#round-trip) |
| Certify a commit | `tools\Certify-EXCEL_UI.cmd` | [Certification](#certification) |
| Validate a certification bundle | `python3 tools/check_excel_evidence.py` | [Validate a bundle](#validate) |
| Run every Excel check | `tools\Check-EXCEL_UI.cmd` | [Excel checks](#checks) |
| Build the demo workbook | `tools\Build-EXCEL_UI-Demo.cmd` | [RELEASING.md](../RELEASING.md#demo-workbook) |
| Build the Excel add-in | `tools\Build-EXCEL_UI-AddIn.cmd` | [RELEASING.md](../RELEASING.md#excel-add-in) |

The PowerShell scripts need Windows desktop Excel (64-bit for certification),
an unlocked VBA project and **Trust access to the VBA project object model** in
**File → Options → Trust Center → Trust Center Settings → Macro Settings**; they
stop when it is off and never turn it on. Start them, as the launchers do, with
`powershell.exe -NoProfile -ExecutionPolicy Bypass -File`, which affects only
that process. The Python tools need Python 3.11 or later and Git, not Excel.

<a id="workbook-sync"></a>

## Workbook synchronization

[`Sync-EXCEL_UI-VBA.ps1`](../tools/Sync-EXCEL_UI-VBA.ps1) imports the modules
of one configuration of [`vba-projects.json`](../tools/vba-projects.json), or
of a folder, into an `.xlsm` workbook. It changes VBA code only. Close the
workbook in every Excel window, then drag it onto
`tools\Sync-EXCEL_UI-VBA.cmd`, or run:

```bat
tools\Sync-EXCEL_UI-VBA.cmd "C:\work\EXCEL_UI.xlsm"
```

The launcher asks for the configuration, shows the result and waits for a key.
Started without a workbook, it replaces `test-results\EXCEL_UI_Development.xlsm`
with a new workbook holding `src/` and `test/` (`-Mode Development`,
`-NewWorkbook`). Open it, run **Debug → Compile VBAProject**, and run the
regression suite or the certification from there.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-EXCEL_UI-VBA.ps1 -WorkbookPath "C:\work\EXCEL_UI.xlsm" -Mode Production
```

| Parameter | Meaning |
| --- | --- |
| `-WorkbookPath` | The `.xlsm` workbook. Required. |
| `-Mode` | `Production` (the four `src/` modules), `Development` (`src/` and `test/`), `Demo` (`src/` and `demo/`) or `AddIn` (`src/` and `addin/`). Asked when omitted: answer `1`, `P` or `production`, `2`, `D` or `development`, `3` or `demo`, `4`, `A` or `addin`. |
| `-NewWorkbook` | Create a blank `.xlsm` at `-WorkbookPath` first, replacing a file of that name. |
| `-SourceDir` | Import the modules found in this folder instead. Not with `-Mode` or `-NewWorkbook`. |
| `-Force` | With `-SourceDir`, import without asking. |
| `-NoBackup` | Do not make the safety backup. |
| `-RepoRoot` | The checkout to read; by default the one that holds the script. |

- Every module of the configuration is replaced, in the listed order. Other
  modules stay (repository modules among them get a warning), and an old
  `M_EXCEL_UI_REGRESSION_TESTS` stops the test modules from compiling: remove
  it in the VBE, or use `-NewWorkbook` for exactly one configuration.
- Every `.bas` file in `src/`, `test/`, `demo/` and `addin/` must be in a configuration,
  or the script stops and `python3 tools/check_repo.py` fails. After changing
  the manifest, run `python3 tools/render_docs.py --write`. Only standard
  modules are imported.

**From a folder.** To try modules from outside the repository, such as files
downloaded for a review, drag the workbook onto
`tools\Sync-EXCEL_UI-VBA-Downloads.cmd`. It asks for the folder (Enter for
`%USERPROFILE%\Downloads`) and runs:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-EXCEL_UI-VBA.ps1 -WorkbookPath "C:\work\EXCEL_UI.xlsm" -SourceDir "$env:USERPROFILE\Downloads"
```

A file counts by its single valid `Attribute VB_Name`, not its file name. It is
taken when that names a repository module with the same extension, or a new
`.bas` module matching `^M_` from `project_name_patterns`; of duplicates, such
as `M_EXCEL_UI (1).bas`, the newest wins. The script lists chosen and ignored
files and asks for `Y`.

**Safety.** Everything is checked before Excel starts. The script uses a hidden
Excel instance of its own with events, macros, alerts and link updates off,
imports from a CRLF copy of the modules, and refuses to save when a sheet name
or code name changed or a module name is taken by a sheet, class or form. It
first copies an existing workbook to
`<name>.pre-vba-sync.<yyyyMMdd-HHmmss>.xlsm`, deleted after a successful save
and kept on failure. On an error it closes without saving.

| Exit code | Meaning |
| --- | --- |
| 0 | Synchronized and saved. |
| 1 | Error; the message names the cause and nothing was saved. |
| 2 | Cancelled, or nothing to import; the workbook was not changed. |

The launchers wait for a key and return the same code.

<a id="round-trip"></a>

## Source round trip

To show that a workbook holds exactly the source of one commit, build it from
a clean checkout of that commit, use it, save and close it, then export it to a
new or empty folder (opened read-only) and compare:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-EXCEL_UI-VBA.ps1 -WorkbookPath ".\test-results\EXCEL_UI_Development.xlsm" -Mode Development -NewWorkbook
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Export-EXCEL_UI-VBA.ps1 -WorkbookPath ".\test-results\EXCEL_UI_Development.xlsm" -OutDir ".\test-results\export"
```

```sh
python3 tools/compare_vba_export.py --export test-results/export --mode development --commit FULL_SHA --workbook test-results/EXCEL_UI_Development.xlsm
```

The export writes `export-manifest.json` with the SHA-256 of the workbook and
of every file. `--commit` defaults to `HEAD`. The comparison prints counts, the
binding, a `FAIL` line per difference and `RESULT=PASS` or `RESULT=FAIL`; it
exits with 0 on a pass, 1 on a difference or failed binding, 2 on bad input.

- **Source parity.** Exactly the configuration's modules, with the same
  attributes and code. Line endings, trailing blank lines and the letter case
  of code outside strings and comments (which the VBE re-cases) are ignored.
  Document modules must hold nothing but `Option Explicit`.
- **Binding** (`--workbook`). `VERIFIED`: the manifest records this workbook by
  its bytes and every file unchanged (a renamed copy gets a `NOTE`). `FAIL`:
  they disagree, or the workbook is not macro-enabled. `UNVERIFIED`: no
  manifest or no `--workbook`. A manifest is a record, not a signature.
- **Macros** (`--macros`, with `--workbook`). Every `OnAction` must name a
  public parameterless `Sub` of the configuration, qualified only by `[0]!` or
  the workbook's own name. `Auto_Open`, `Auto_Close`, `Auto_Activate`,
  `Auto_Deactivate` or no binding at all fails. The last line adds
  `macros=<count>`. `tools\Build-EXCEL_UI-Demo.cmd` runs this on the demo.

<a id="certification"></a>

## Certification

`tools\Certify-EXCEL_UI.cmd` builds a development workbook from the checked-out
commit, compiles it, runs `Test_EXCEL_UI_RunReleaseCertification` and writes an
evidence bundle that [`check_excel_evidence.py`](#validate) then validates. It
automates the compile and certification steps of [RELEASING.md](../RELEASING.md),
not its manual checks, and runs nothing else (the
[Ribbon probe](RIBBON_SDI_BEHAVIOR.md) asserts nothing). You need Git, a clean
checkout and, to validate at the end, Python. Save your work in Excel first.

```powershell
git switch --detach <full-sha>
git status
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Certify-EXCEL_UI.ps1
```

| Parameter | Effect |
| --- | --- |
| `-BundleDir <folder>` | Outside the checkout, new or empty. Default `EXCEL_UI-certification-<sha12>-<yyyyMMdd-HHmmss>` next to the checkout. |
| `-AllowDirty` | Run with a changed working tree. The bundle records it and the validator rejects it. |
| `-Python <exe>` | The Python 3.11+ executable. Default: `py -3`, `python`, `python3`. |
| `-RepoRoot <folder>` | The repository. Default: the parent of `tools`. |
| `-Unattended` | Never prompt ([Running unattended](#unattended)). |

<a id="unattended"></a>

### Running unattended

`tools\Certify-EXCEL_UI.cmd` and `tools\Check-EXCEL_UI.cmd` pass `-Unattended`
themselves, so a run needs no key press or click and its window closes at the
end; the `.ps1` scripts ask unless you pass it.

- Each Excel instance the script starts gets `Application.AutomationSecurity`
  `msoAutomationSecurityLow` before it opens the built workbook. Nothing else
  changes: not the Trust Center, the registry, a Trusted Location or another
  instance.
- `host.json` records `automation_security` as `msoAutomationSecurityLow
  (-Unattended)`, or `msoAutomationSecurityByUI` when attended; the validator
  accepts only those two.
- The macros must answer within 60 seconds (polled every 2) and **Debug →
  Compile VBAProject** must grey out within 30 seconds, or the step fails. A
  modal Excel message can still hold a call until someone closes it.

**Attended**, click **Enable Content** once per workbook and press Enter (`Q`
stops, `F` reports a compile error); if the compile command stays enabled,
compile in the VBE and answer `Y` or `N`. A trusted location used only for
bundles, passed as `-BundleDir`, avoids the click; never trust your checkout.

### Certification steps

1. **Preflight.** Reads the SHA of `HEAD` and its root tree, gives the run a
   GUID, refuses a changed tree, creates the bundle, reads Windows and the
   Trust Center, and writes `source-digests.json`.
2. **Build.** Runs `tools\Sync-EXCEL_UI-VBA.ps1 -Mode Development -NewWorkbook`
   for the `development` configuration of `tools/vba-projects.json`.
3. **Open.** Opens `EXCEL_UI-development.xlsm` in an Excel instance of its own
   and writes `host.json`.
4. **Enable macros.** Waits until a read-only function of the workbook answers.
5. **Compile.** Runs **Debug → Compile VBAProject** and records the components.
6. **Certify.** Passes the run GUID with `TST_CertSetRunId` and runs the
   runner. Do not use Excel meanwhile; on a run-time error message choose
   **End**.
7. **Collect.** Copies the `EXCEL_UI_certification_<yyyymmdd_hhnnss>.json` and
   `.txt` written during the run, exactly one of each, from `%TEMP%`, `%TMP%`
   or the user's `TEMP` and `TMP`.
8. **Close.** Closes without saving and quits; a leftover process is ended only
   when its id, name and start time match.
9. **Export.** Exports the workbook's VBA to `export/`.

It then writes `session.json` and runs the validator. Exit code `0`: every step
passed, the verdict is `PASS` and `COMPLETE`, and the bundle validated (or
Python was not found); `1`: anything failed; `2`: you cancelled. Keep a failed
bundle as it is.

<a id="evidence"></a>

### Certification bundle

| File | Content |
| --- | --- |
| `session.json` | Run GUID, commit and tree SHA, dirty flag, times, steps, VBA components, evidence digests, result and exit code. |
| `host.json` | Windows and Excel version, build and bitness, Click-to-Run version, Trust Center settings, `automation_security`. |
| `source-digests.json` | SHA-256 of each `development` module at the commit (CRLF) and of the file imported. |
| `certification.json` | The workbook's document: run id, `timestamp` and `timestampLocal`, Excel, units, skips, cleanup, case inventory, achieved state, recording and verdict. |
| `certification.txt` | The text report and its `RESULT:` line. |
| `session.log` | The script's output, with local paths; review it before you publish it. |
| `EXCEL_UI-development.xlsm`, `export/` | The workbook that ran; its VBA and `export-manifest.json`. |

## The evidence policy

`.github/excel-evidence-policy.json` is the contract that the script and the
validator read. The script stops when it is missing or incomplete; the
validator exits with `2` on a policy with a wrong type, an empty list or a
duplicate.

| Key | Content |
| --- | --- |
| `description`, `schema_version` | What the file is for; the policy format, `1`. |
| `evidence_schema` | The `schema` of the bundle documents; `2` adds `run_id`, `tree`, `runId` and `timestamp`. |
| `component` | The `component` that `certification.json` names. |
| `manifest`, `configuration` | `tools/vba-projects.json` and its `development` configuration. |
| `certification_module`, `certification_runner` | The module that holds the runner, and the macro the certify step runs. |
| `case_manifest` | Optional: `tools/certification-manifest.json`, which then requires the case inventory. |
| `workbook_export` | Optional: `export`, which then requires the export and an `export` step. |
| `required_files`, `evidence_files` | The bundle file of each role; the files the workbook writes and the collect step copies. |
| `steps` | The steps, in order. |
| `host_fields`, `bitness` | The `windows` and `excel` fields of `host.json` that must be non-empty; the accepted bitness values. |
| `excel_matches_certification` | Each Excel field of `host.json` and the `certification.json` key it must equal. |

Change the policy, the script, its help and this page together:
`tests/test_excel_evidence_policy.py` fails when they disagree.

<a id="validate"></a>

## Validate a bundle

```bash
python3 tools/check_excel_evidence.py <bundle> --commit <full-sha>
python3 tools/check_excel_evidence.py --inventory --commit <full-sha>
```

The second command prints the source digests a bundle needs. `--commit`
defaults to `HEAD`; `--policy <file>` replaces the checkout's policy, such as
for a bundle older than the case manifest. The validator prints one line per
check and `RESULT: PASS` or `RESULT: FAIL`, and exits with `0`, `1`, or `2`
when it cannot run (no Git, unknown commit, no bundle, unusable policy). Its
source header lists every check. In short:

- every file is present with its recorded digest, and `session.json` names the
  commit, a clean tree, the run GUID and the root tree, and passed steps;
- the imported modules, the workbook's modules and the export equal the
  commit's `development` source;
- `certification.json` reports `PASS`, `COMPLETE`, no failed or skipped unit,
  cleanup `OK` with no finding, recording `OK`, the full case inventory in
  order, and an achieved state that every observation supports;
- `certification.txt` agrees with `certification.json` line by line;
- `host.json` agrees with the Excel of `certification.json`, which was written
  during the session with its `runId`, and has an accepted `automation_security`.

The validator cannot prove that Excel wrote the files; read
`certification.txt` too. One run certifies one host and bitness; I certify
releases on 64-bit Office only, although `x86` validates.

**What to record** in the pull request or the release evidence record: the
commit SHA and the validator's `RESULT: PASS`, the `RESULT:` line of
`certification.txt`, Excel and Windows versions from `host.json`, the run date
and where the bundle is kept. I accept a bundle for a release only when
`tools/release.py evidence` binds it to the tag: the certified commit must be
the tagged one or an ancestor whose later changes are only `.md` files or
paths under `docs/`.

<a id="case-inventory"></a>

## The case inventory

[`tools/certification-manifest.json`](../tools/certification-manifest.json)
lists the units in run order with their mandatory cases (named by the
procedure that runs them), the `required_cases`, the `focused_cases`, the
`interactive_runners` and the `achieved_state` observations.

| Unit | Execution | Cases |
| --- | --- | --- |
| `CertificationSelfTest` | isolated | `Test_EXCEL_UI_RunCertificationSelfTest` |
| `OwnershipCleanupChecks` | isolated | `Test_EXCEL_UI_RunOwnershipCleanupChecks` |
| `RegressionPack` | live | the cases of `TST_RunRegressionPack` |
| `SnapshotIdentity` | live | `Test_EXCEL_UI_RunSnapshotIdentity` |
| `TitleBarSdiIdentity` | live | the cases of `Test_EXCEL_UI_RunTitleBarSdiIdentity` |
| `AchievedStateVerification` | live | the cases of `Test_EXCEL_UI_RunAchievedStateVerification` |

- `TST_CertManifestCase` registers the same list, `TST_CertDispatchCase`
  dispatches it, and every case runs through one `TST_CertRunCase` call. The
  gate's *certification manifest* check fails when they disagree or a
  `TST_Case_` procedure or public `Test_EXCEL_UI_` runner is unclassified.
- The isolated units run once, first, with no certification active, and are
  recorded afterwards. The cleanup baseline is taken before them, what they
  leave is a finding named `isolated.<code>`, and the entry window is made
  active again before the live units start.
- `manifestVersion`, the manifest's `manifest_version` and
  `TEST_CERT_MANIFEST_VERSION` must be equal; change all three together.

At the end of a run the expected cases are compared exactly with the cases that
ran. Each difference is an inventory finding `<code>:<case>`: `missing` (never
started), `noStart` (a status without a start), `duplicate` (started twice, or
more statuses than starts), `noResult` (fewer statuses than starts) or
`unexpected` (not in the manifest). A finding, or a comparison that did not run,
makes the verdict `FAIL | INCOMPLETE` whatever the unit counters say.
`certification.json` carries `manifestVersion`, `inventory`, `inventoryDetail`,
`expectedCases`, the ordered `caseResults` and `inventoryFindings`;
`certification.txt` carries the `CASES`, `EXPECTED`, `CASE` and `INVENTORY`
lines.

A unit that passed in a validated bundle is execution evidence, for that commit
and host, of every case it dispatches, including the title-bar refusal cases,
which compare the active frame's `GWL_STYLE` before and after a refused call.

<a id="achieved-state"></a>

## Achieved-state verification

The mandatory `AchievedStateVerification` unit checks that Excel kept each state
the setters asked for; it adds no guarantee to the fire-and-forget API. Each
observation is one `UI_SetExcelUI_WithResult` write of one element under one
scope: read, write, settle, read back from the object model or the native frame
(never through the production getters), and compare with what the scope owes:
the request where the scope reaches, the prior state everywhere else.

| Outcome | Meaning |
| --- | --- |
| `verified-no-op` | Already in the requested state; the readback confirmed it. |
| `verified-write` | Changed to the requested state; the readback confirmed it. |
| `write-failed` | The setter reported a failure. |
| `readback-failed` | The state could not be read after the write. |
| `state-mismatch` | The setter returned `True`, but the state read back differs. |
| `restore-failed` | The entry state was not put back, or could not be read back. |
| `not-verifiable` | The surface could not be addressed or read; the reason is recorded. |

The five failure outcomes fail the case, the unit and the verdict.
`not-verifiable` fails nothing, is listed in both documents, and is allowed only
as below; `TST_AchIsAllowed`, the validator and `tests/test_achieved_contract.py`
hold the live verdict and the validator to the same rule.

| Element (scope) | Read back | `not-verifiable` |
| --- | --- | --- |
| Status Bar, Scroll Bars, Formula Bar (`Application`) | `DisplayStatusBar`, `DisplayScrollBars`, `DisplayFormulaBar` | never |
| Headings, Workbook Tabs, Gridlines (`AllWindows`, `ActiveWindow`, `ActiveWorkbookWindows`) | the property of every open window: those in scope at the request, every other window, of any workbook, unchanged | only as an `entry` observation naming windows unreadable on entry, which are left out |
| Title bar (`ActiveFrame`) | the `GWL_STYLE` of the frame `UI_TryGetActiveFramePair` named before the write, refused when the active frame is no longer that frame; visible only with `WS_BORDER` and `WS_DLGFRAME` both set | never: an entry frame without a complete caption is `readback-failed` |
| Ribbon (`ActiveWindow`) | the Ribbon, only while the window that owned it before the write is still active | only when unverifiable for every observation, as one `entry` observation; readable and then not is `readback-failed` or `restore-failed` |

A scenario makes four observations of one element under one scope, hide, hide,
show, show, so that the changing and the already-correct paths are both
verified. It then restores the entry state through the harness writers, not the
API under test, and records that restoration, read back, as its own observation.
Every wait is one bounded poll: at most 20 reads, 0.05 s apart, ending at the
first read equal to the request; reaching the bound is not a pass, because the
readback decides. Two cases force each outcome through fault seams and assert
its text, the bound, and that the verdict and both documents carry it.

`certification.json` holds `achieved` (`OK`, or `FAILED` when an observation
failed), `achievedDetail`, `achievedChecked`, `achievedMismatches`,
`achievedUnverifiable` and `achievedState`, one item per observation with
`element`, `scope`, `operation`, `requested`, `observed`, `outcome` and
`reason`. `certification.txt` has an `OBSERVATIONS` line with the counts, a
`MISMATCH` line per failed observation and an `UNVERIFIABLE` line per surface
that could not be verified.

<a id="cleanup"></a>

## What cleanup=OK covers

Certification reads its own baseline before the first unit, into a local
variable and without `UI_CaptureExcelUIState`. It retains every `Window` open on
entry and compares windows by the handle each reports, never with `Is`.
`cleanup=OK` means that every row below that could be read on entry matched on
exit:

| Compared with its entry value | Finding when |
| --- | --- |
| The EXCEL_UI snapshot slot | a snapshot is left behind, by a unit or at the end |
| `Workbooks.Count`, `Application.Windows.Count` | either differs |
| Each entry window | it no longer responds, reports another handle, or is missing from `Application.Windows` |
| `Application.Windows` | it holds a window not open on entry, even with equal counts |
| `DisplayStatusBar`, `DisplayScrollBars`, `DisplayFormulaBar`, `ScreenUpdating` | a value differs, such as `ScreenUpdating` left `False` |
| `DisplayHeadings`, `DisplayWorkbookTabs`, `DisplayGridlines` of each entry window | a value differs |
| The title bar of each entry window, from the frame handle it reports | the caption mask (`WS_CAPTION` complete) or an owned frame bit differs |
| Frame refresh debt and component ownership of each entry frame, through the read-only registry seam | either differs |
| The active window | another window is active; the entry window is activated again, and a failure to do so is reported |
| The Ribbon of the entry active window | it differs, compared only while that window is active |

Each difference is one finding with a stable code and both values, in the order
of the table, in `cleanupFindings` and the `CLEANUP` lines, and it makes the
verdict `cleanup=FAILED`. A comparison that raises is a finding too; a finding
the record cannot store makes the run `FAIL | INCOMPLETE`. The error the runner
raises for a failed run carries the verdict and every finding. `cleanupChecked`
counts the completed comparisons; the validator rejects `cleanup=OK` with none.

These are listed as unverified (`cleanupUnverified`, `UNVERIFIED` lines), never
treated as clean: the Ribbon of every other window, and of the entry window when
it is not active on exit; frame-registry entries of windows opened and closed
during the run; any value unreadable on entry (a chart sheet's window property,
a zero handle); and state the component does not manage, such as `Calculation`,
`EnableEvents`, `DisplayAlerts`, the status bar text or the selection.

<a id="checks"></a>

## Excel checks

`tools\Check-EXCEL_UI.cmd` runs, in one bundle: the certification script
unchanged, each regression runner with its own log, the demo checks, two timed
demo builds, the default printer, the demo's title-bar check box, and the
add-in build with the actions of its Ribbon tab. The
requirements are those of [certification](#certification). Do not use Excel
during the run.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Check-EXCEL_UI.ps1 -Runners Test_EXCEL_UI_RunCore,Test_EXCEL_UI_RunTitleBarOnly -IncludeRibbonProbe
```

| Parameter | Effect |
| --- | --- |
| `-BundleDir <folder>` | Outside the checkout, new or empty. Default `EXCEL_UI-checks-<sha12>-<yyyyMMdd-HHmmss>` next to the checkout. |
| `-Runners <names>` | These runners, comma-separated, instead of the defaults. |
| `-IncludeRibbonProbe` | Also run `Test_EXCEL_UI_RunRibbonSdiProbe` (`INFO`). |
| `-SlowBuildSeconds <seconds>` | A slower demo build is a `WARN`. Default `10`; not with `-Smoke`. |
| `-Smoke` | Build, compile and run `Test_EXCEL_UI_RunCore` (or `-Runners`) only. |
| `-Python <exe>`, `-Unattended` | Passed to the certification script; `-Python` also to the add-in build. |
| `-RepoRoot <folder>` | The repository. Default: the parent of `tools`. |

The default runners are `Test_EXCEL_UI_RunAll`, `Test_EXCEL_UI_RunCore`,
`Test_EXCEL_UI_RunTitleBarOnly`, `Test_EXCEL_UI_RunSnapshotIdentity`,
`Test_EXCEL_UI_RunTitleBarSdiIdentity`, `Test_EXCEL_UI_RunAchievedStateVerification`,
`Test_EXCEL_UI_RunCertificationSelfTest` and `Test_EXCEL_UI_RunOwnershipCleanupChecks`.

**Smoke run.** `.\tools\Check-EXCEL_UI.cmd -Smoke` takes about a minute
instead of about six and a half; use it after each VBA edit and the full run
before review. `session.json` records `"mode": "smoke"` and `not_run`,
`summary.txt` has a `Mode:` line and ends with `| SMOKE`, and the bundle has no
`certification` folder, so it is never release evidence.

### Check steps

A step whose dependency failed is a `FAIL` that names it; the others still run.

| Step | What it does |
| --- | --- |
| `preflight` | Refuses a changed tree, unknown runners, and a bundle folder inside the checkout or not empty. |
| `certification` | Runs the certification script into `certification/`; passes on exit code `0`. |
| `open-development` | Opens that workbook in an Excel instance of its own. |
| one step per runner | Waits up to 10 seconds for `Application.ActiveWindow.Hwnd` to equal `Application.Hwnd`, then runs the runner through `TST_RunRunnerWithLog` into `runner-<name>.log`. |
| `close-development`, `close-demo`, `close-addin` | Close the workbook or the add-in without saving and quit Excel. |
| `demo-build`, `demo-open`, `demo-compile` | Build, open and compile `EXCEL_UI-demo's.xlsm`; the apostrophe tests the quoting of the workbook name. |
| `demo-create-sheet-1`, `demo-create-sheet-2` | Time `Demo_CreateDemoSheet`. |
| `demo-selector-checks` | Runs `Demo_Test_RunSelectorChecks` on the demo actions and puts every window back. |
| `default-printer` | Records the default printer (`INFO`). |
| `demo-titlebar` | Runs the macro of the **REFRESH STATE** button from its `OnAction`, then hides and shows the title bar with `chkTitleBar`; passes when `UI_TryGetTitleBarVisible` reads `HIDDEN`, then `VISIBLE`. |
| `addin-build` | Runs `tools\Build-EXCEL_UI-AddIn.ps1` into `addin-build/`; passes when it builds and checks one `.xlam`. |
| `addin-actions` | Opens that add-in with a blank workbook and runs, through `Application.Run`, what the tab's buttons run: `AddIn_SetElement` hides and then shows each element and `AddIn_ReadElement` reads it back, then `AddIn_RunAction` captures, restores after a change, clears and shows all, and `AddIn_IsControlEnabled` reports **Restore** enabled after the capture and disabled after the clear. It then closes the blank workbook: the **Gridlines** toggle, which has no window to read, must be disabled, and the **Status bar** toggle enabled. Each call is a line of `addin-actions.log`. Ctrl+Shift+U is not checked: `Application.OnKey` cannot be read back. |

### Check bundle and summary

The bundle holds `summary.txt`, `session.json` (mode, commit, times, host,
`automation_security`, every step and the result), `session.log`, the
`certification/` bundle, a `runner-<name>.log` per runner, a log per demo step,
`EXCEL_UI-demo's.xlsm`, the `addin-build/` folder with the add-in and
`addin-actions.log`, and, for a smoke run, `development-build.log` and
`EXCEL_UI-development.xlsm`. Only `certification/` is release evidence. The
files can hold local paths and a printer server name; review them before you
publish them. Each line of `summary.txt` gives a status, the step, the detail
and the log; paste it into the pull request:

```text
Commit: <full-sha>
Host: Excel 16.0 build 20430, x64; Microsoft Windows 11 Pro 10.0.26100 build 26100.4349
PASS certification: exit 0; RESULT: PASS | COMPLETE | units=6 failed=0 skipped=0 cleanup=OK [certification/session.log]
PASS Test_EXCEL_UI_RunCore: RESULT: PASS [runner-Test_EXCEL_UI_RunCore.log]
PASS demo-create-sheet-1: Demo_CreateDemoSheet took 2.4 s (threshold 10.0 s) [demo-create-sheet-1.log]
INFO default-printer: Microsoft Print to PDF; work offline False; status Idle; network False
RESULT: PASS
```

The statuses are `PASS`, `FAIL`, `WARN` (a demo build slower than
`-SlowBuildSeconds`), `INFO` (a record, not a check), and `CANCELLED` or
`NOT_RUN` when you cancelled.

| Exit code | Last line | Meaning |
| --- | --- | --- |
| `0` | `RESULT: PASS` | Every step passed, warned or was `INFO`. |
| `1` | `RESULT: FAIL` | A step failed, or the run stopped on an error. |
| `2` | `RESULT: FAIL` | You cancelled, here or in certification. |

**The log sink.** `TST_Log` and `DEMO_CT_Print` also append each line, UTF-8
with CR LF, to the sink file. `TST_RunRunnerWithLog` and `Demo_Test_RunLogged`
set it, run one macro, catch its error and return one verdict: `RESULT: PASS`
or `RESULT: FAIL | Error <n> | Source: <source> | <description>`. A failed
write adds `| LOG WRITE FAILED: <reason>` and fails the step; pass a `-BundleDir` whose path uses only the Windows code
page. Lines from `M_EXCEL_UI_DEMO` and `UI_RuntimeLogFailure` stay in the
Immediate window. Compare build times on the same host only. The script is not
a watchdog: a macro that blocks Excel blocks it too.
