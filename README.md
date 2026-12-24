<div align="center">

# 🪟 VBA Excel UI

## A structured Windows Excel UI controller for application-style workbooks

**Tri-state visibility control · Targeted window scopes · Best-effort execution · Structured diagnostics · Identity-safe snapshot restore · Owned-bit title-bar management · Modular architecture**

<br>

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-64--bit-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](#-requirements)
[![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](#-requirements)
[![API](https://img.shields.io/badge/API-Backward_compatible-1f3a5f?style=for-the-badge)](#-public-api)
[![Modules](https://img.shields.io/badge/Production_modules-4-1f3a5f?style=for-the-badge)](INSTALLATION.md)
[![Release](https://img.shields.io/github/v/release/danielep71/VBA-EXCEL_UI?style=for-the-badge&label=Release&color=2ea44f)](https://github.com/danielep71/VBA-EXCEL_UI/releases/latest)
[![Excel certification](https://img.shields.io/badge/Excel_certification-6%2F6_units_PASS-2ea44f?style=for-the-badge)](#-regression-testing)
[![Regression](https://img.shields.io/badge/Regression-69_cases_%C2%B7_70_observations-2ea44f?style=for-the-badge)](#what-the-case-inventory-covers)
[![License](https://img.shields.io/badge/License-MIT-2ea44f?style=for-the-badge)](LICENSE)
[![OpenSSF Best Practices](https://img.shields.io/cii/level/18296?style=for-the-badge&label=OpenSSF%20Best%20Practices)](https://www.bestpractices.dev/projects/18296)

<br>

[![Last commit](https://img.shields.io/github/last-commit/danielep71/VBA-EXCEL_UI/main?style=flat-square&label=last%20commit&color=217346)](https://github.com/danielep71/VBA-EXCEL_UI/commits/main)
[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-EXCEL_UI%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=flat-square&label=clones)](https://github.com/danielep71/VBA-EXCEL_UI)
[![Visitors](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-EXCEL_UI%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=flat-square&label=visitors%20(14d))](https://github.com/danielep71/VBA-EXCEL_UI)
[![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-EXCEL_UI%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=flat-square&label=visits)](https://github.com/danielep71/VBA-EXCEL_UI)
[![Downloads](https://img.shields.io/github/downloads/danielep71/VBA-EXCEL_UI/total?style=flat-square&label=downloads&color=217346)](https://github.com/danielep71/VBA-EXCEL_UI/releases/latest)
[![P1 issues](https://img.shields.io/github/issues/danielep71/VBA-EXCEL_UI/P1?style=flat-square&label=P1&color=B60205)](https://github.com/danielep71/VBA-EXCEL_UI/issues?q=is%3Aissue%20is%3Aopen%20label%3AP1)
[![P2 issues](https://img.shields.io/github/issues/danielep71/VBA-EXCEL_UI/P2?style=flat-square&label=P2&color=D93F0B)](https://github.com/danielep71/VBA-EXCEL_UI/issues?q=is%3Aissue%20is%3Aopen%20label%3AP2)
[![P3 issues](https://img.shields.io/github/issues/danielep71/VBA-EXCEL_UI/P3?style=flat-square&label=P3&color=FBCA04)](https://github.com/danielep71/VBA-EXCEL_UI/issues?q=is%3Aissue%20is%3Aopen%20label%3AP3)
[![Stars](https://img.shields.io/github/stars/danielep71/VBA-EXCEL_UI?style=flat-square&color=bf8700)](https://github.com/danielep71/VBA-EXCEL_UI)

<br>

**No installer · No COM add-in · No third-party DLL · No non-standard VBA reference**

[Installation](INSTALLATION.md) · [Quick start](#quick-start) · [Public API](#public-api) · [Target scopes](#target-scopes) · [Architecture](#architecture) · [Regression tests](#regression-testing) · [Download demo release assets](https://github.com/danielep71/VBA-EXCEL_UI/releases)

---

<p align="center">
  <img width="100%"
       alt="VBA Excel UI — structured Excel interface controller"
       src="https://github.com/user-attachments/assets/702a3603-3744-4012-8a4c-fcf44d39bba8">
</p>

---

</div>

> [!IMPORTANT]
> This component ships as a **four-module production package**. Importing only
> `M_EXCEL_UI.bas` is not a valid installation. See [INSTALLATION.md](INSTALLATION.md).

> [!NOTE]
> The macro-enabled demo workbook is **not versioned in the repository**.
> Tested `.xlsm` demo builds are distributed only as GitHub Release assets.

## ✨ What this project is

**VBA Excel UI** is a focused VBA component for controlling the visible Excel shell on Windows.

It provides one stable project-facing API for:

- showing, hiding, or leaving unchanged individual Excel UI elements;
- applying application-level and window-level settings consistently;
- targeting all Excel windows, only the active window, or all windows of the active workbook;
- controlling the Excel title bar through bitness-safe WinAPI calls;
- capturing and restoring an in-memory UI baseline;
- restoring each captured Excel window by retained object identity rather than collection index;
- returning ordered structured diagnostics;
- maintaining a deterministic show-all emergency recovery path.

The public API is concentrated in `M_EXCEL_UI`. Runtime services, snapshot
state and title-bar handling live in three private project modules.

<a id="managed-ui-surface"></a>

## 🎚️ Managed UI surface

| UI element | Scope | Mechanism | Targetable |
|---|---|---|:---:|
| Ribbon | **Active window** | Ribbon command with best-effort state reads | No |
| Status Bar | Excel application | `Application.DisplayStatusBar` | No |
| Scroll Bars | Excel application | `Application.DisplayScrollBars` | No |
| Formula Bar | Excel application | `Application.DisplayFormulaBar` | No |
| Headings | Excel window | `Window.DisplayHeadings` | Yes |
| Workbook Tabs | Excel window | `Window.DisplayWorkbookTabs` | Yes |
| Gridlines | Excel window | `Window.DisplayGridlines` | Yes |
| Title Bar | **Active window** | Owned-bit WinAPI update on the captured window handle | No |

`TargetScope` applies only to Headings, Workbook Tabs and Gridlines. Status Bar,
Scroll Bars and Formula Bar affect the whole Excel process.

Excel also changes each window's Workbook Tabs when the Scroll Bars change. The
API writes back the Workbook Tabs each window had, so a call that changes only
the Scroll Bars leaves the sheet tabs as they were
([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)).

The Ribbon and the title bar are **not** application-level, although their
APIs take no window argument. Under the Single Document Interface each workbook
window has its own Ribbon and its own frame, so both act on whichever window is
active when the call is made. Restore writes the title bar to the captured
window ([Title-bar ownership](#title-bar-ownership)) and, by default, the Ribbon
only while the captured window is active
([Ribbon restore policies](#ribbon-restore-policies)).

---

<p align="center">
  <img width="100%"
       alt="VBA Excel UI demo worksheet"
       src="https://github.com/user-attachments/assets/574869d3-f17b-4daa-a17e-aa4c79e15bf7">
</p>

---

<a id="quick-start"></a>

## ⚡ Quick start

> [!IMPORTANT]
> **Source compatibility is not package compatibility.** The public `UI_...`
> API follows Semantic Versioning, so a minor or patch upgrade needs no call
> site edited. Upgrading nonetheless means replacing **all four** `src/`
> modules together: a project holding modules of different versions does not
> compile.

### 1. Import the complete production package

Import all four files from `src/`, in this dependency-first order, then run
**VBA Editor → Debug → Compile VBAProject**:

```text
src/M_EXCEL_UI_RUNTIME.bas
src/M_EXCEL_UI_TITLEBAR.bas
src/M_EXCEL_UI_SNAPSHOT.bas
src/M_EXCEL_UI.bas
```

For upgrade and troubleshooting instructions, see [INSTALLATION.md](INSTALLATION.md).

### 2. Apply selective UI control

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Show, _
    ScrollBars:=UI_Hide, _
    FormulaBar:=UI_LeaveUnchanged, _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide, _
    TitleBar:=UI_Hide
```

Only explicitly requested elements are changed. The default target scope is
every current Excel window.

### 3. Target a specific window scope

```vb
' Active window only
UI_SetExcelUI _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide, _
    TargetScope:=UI_TargetActiveWindow

' All windows of the active workbook
UI_SetExcelUI _
    Headings:=UI_Show, _
    Gridlines:=UI_Show, _
    TargetScope:=UI_TargetActiveWorkbookWindows
```

`TargetScope` reaches only Headings, Workbook Tabs and Gridlines ([Target scopes](#target-scopes)).

### 4. Request structured diagnostics

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant
Dim i As Long

OK = UI_SetExcelUI_WithResult( _
        StatusBar:=UI_Show, _
        Headings:=UI_Hide, _
        Gridlines:=UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList, _
        TargetScope:=UI_TargetActiveWindow)

If Not OK Then
    Debug.Print FailureCount & " failure(s)"

    If IsArray(FailureList) Then
        For i = LBound(FailureList) To UBound(FailureList)
            Debug.Print FailureList(i)
        Next i
    End If
End If
```

Failure entries use `Stage | Detail`. Loop over the list's own bounds, not up
to `FailureCount`: the list can hold fewer entries than the count, and it can
be `Empty` while the count is not; see
[Execution and diagnostics](#execution-and-diagnostics).

### 5. Capture, hide and restore a managed baseline

```vb
OK = UI_CaptureExcelUIState_WithResult( _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)

UI_HideExcelUI

OK = UI_ResetExcelUIToSnapshot_WithResult( _
        FailureCount:=FailureCount, _
        FailureList:=FailureList, _
        RibbonPolicy:=UI_RibbonActivateCapturedWindow)

UI_ClearExcelUIStateSnapshot    ' when the baseline is no longer needed
```

`UI_HideExcelUI` hides and `UI_ShowExcelUI` shows every managed element;
neither restores a baseline. `UI_CaptureExcelUIState` and
`UI_ResetExcelUIToSnapshot` are the fire-and-forget forms. Capture and restore
always cover every window. `UI_RibbonActivateCapturedWindow` lets restore
activate the captured window to restore its Ribbon, which fires activation
events in your code ([Ribbon restore policies](#ribbon-restore-policies)).
[docs/EXAMPLES.md](docs/EXAMPLES.md) has more complete calls, up to a
production workbook lifecycle.

<a id="public-api"></a>

## 🧩 Public API

> [!NOTE]
> This section is the supported surface, covered by Semantic Versioning and
> recorded in the `[supported]` section of `tools/public_api_manifest.txt`.
> The `Public` helpers of the other three modules are project-private
> (`[project-public]`) and carry no compatibility promise.

### Public enums

```vb
Public Enum UIVisibility
    UI_LeaveUnchanged = -1
    UI_Hide = 0
    UI_Show = 1
End Enum

Public Enum UIWindowTargetScope
    UI_TargetAllExcelWindows = 0
    UI_TargetActiveWindow = 1
    UI_TargetActiveWorkbookWindows = 2
End Enum

Public Enum UIRibbonRestorePolicy
    UI_RibbonRefuseInactiveWindow = 0
    UI_RibbonActivateCapturedWindow = 1
    UI_RibbonLeaveUnchanged = 2
End Enum
```

`UI_LeaveUnchanged` neither reads nor writes the element, and an omitted
argument means `UI_LeaveUnchanged`. The neutral member is negative so that it
cannot be confused with an omitted `Boolean` (`False`, which reads as *hide*).
Every requested value is validated, so a number outside the enum is reported
as `invalid UIVisibility value: <n>` instead of being treated as a hide.

### API reference

| Member | Type | Purpose | Diagnostic behavior |
|---|---|---|---|
| `UIVisibility` | Public enum | Show, hide, or leave unchanged | Not applicable |
| `UIWindowTargetScope` | Public enum | Select window-level target scope | Invalid values are controlled by the apply path |
| `UIRibbonRestorePolicy` | Public enum | Choose how snapshot restore treats the Ribbon | Invalid values are a `RibbonPolicy` failure |
| `UI_SetExcelUI` | Public `Sub` | Apply selective managed UI state | Logs failures |
| `UI_SetExcelUI_WithResult` | Public `Function` | Apply selective state with structured result | Boolean + count + optional list |
| `UI_HideExcelUI` | Public `Sub` | Hide all managed UI elements | Fail-soft; logs failures |
| `UI_ShowExcelUI` | Public `Sub` | Show all managed UI elements | Fail-soft; logs failures |
| `UI_CaptureExcelUIState` | Public `Sub` | Capture a managed baseline | Best effort; logs failures |
| `UI_CaptureExcelUIState_WithResult` | Public `Function` | Capture with ordered structured diagnostics | Boolean + count + optional list |
| `UI_ResetExcelUIToSnapshot` | Public `Sub` | Restore the current snapshot, with an optional `RibbonPolicy` | Best effort; logs failures |
| `UI_ResetExcelUIToSnapshot_WithResult` | Public `Function` | Restore with ordered structured diagnostics | Boolean + count + optional list |
| `UI_HasExcelUIStateSnapshot` | Public `Function` | Report snapshot availability | Returns `Boolean` |
| `UI_ClearExcelUIStateSnapshot` | Public `Sub` | Discard snapshot state | No return value |

`TargetScope` and `RibbonPolicy` are optional trailing parameters. Their
defaults, `UI_TargetAllExcelWindows` and `UI_RibbonRefuseInactiveWindow`, keep
the behaviour of a call that omits them.

<a id="target-scopes"></a>

## 🎯 Target scopes

`UIWindowTargetScope` controls only Headings, Workbook Tabs and Gridlines:

| Value | Meaning |
|---|---|
| `UI_TargetAllExcelWindows` | Apply to every current Excel window; the default |
| `UI_TargetActiveWindow` | Apply only to `Application.ActiveWindow` |
| `UI_TargetActiveWorkbookWindows` | Apply to all windows in `ActiveWorkbook.Windows` |

Passing a `TargetScope` with `Ribbon:=` or `TitleBar:=` does not extend that
change to other windows. To give several windows the same Ribbon or title-bar
state, activate each in turn and call `UI_SetExcelUI` for each
([EXAMPLES.md](docs/EXAMPLES.md#11-working-with-more-than-one-window)).

Pass `TargetScope` by name. In `UI_SetExcelUI_WithResult` it is the eleventh
parameter, declared after `FailureCount` and `FailureList`.

When no safe scope can be resolved, the window-level writes are skipped and one
failure is recorded; the application-level and title-bar work still proceeds:

| Situation | Failure entry |
|---|---|
| `UI_TargetActiveWindow` with no active window | `TargetScope \| active Excel window is unavailable` |
| `UI_TargetActiveWorkbookWindows` with no active workbook | `TargetScope \| active workbook is unavailable` |
| A value outside the enum | `TargetScope \| invalid UIWindowTargetScope value: <n>` |

<a id="architecture"></a>

## 🏗️ Architecture

```mermaid
flowchart TD
    CALLER[Workbook, add-in, demo, or tests]
    FACADE[M_EXCEL_UI<br/>public facade and targeting]
    RUNTIME[M_EXCEL_UI_RUNTIME<br/>host operations and diagnostics]
    SNAPSHOT[M_EXCEL_UI_SNAPSHOT<br/>snapshot state and retained Window identity]
    TITLEBAR[M_EXCEL_UI_TITLEBAR<br/>WinAPI and owned style bits]
    EXCEL[Excel object model / Windows API]

    CALLER --> FACADE
    FACADE --> RUNTIME
    FACADE --> SNAPSHOT
    FACADE --> TITLEBAR
    SNAPSHOT --> RUNTIME
    SNAPSHOT --> TITLEBAR
    RUNTIME --> EXCEL
    TITLEBAR --> EXCEL
    SNAPSHOT --> EXCEL
```

`M_EXCEL_UI_RUNTIME` and `M_EXCEL_UI_TITLEBAR` depend on no other project
module; `M_EXCEL_UI_SNAPSHOT` depends on both; `M_EXCEL_UI` depends on all
three. The graph has no cycle and no mutable state is duplicated. All four
modules use `Option Explicit` and `Option Private Module`.
[docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) describes what each module owns,
the call flows and the error boundaries.

<a id="snapshot-lifecycle-and-identity"></a>

## 📸 Snapshot lifecycle and identity

The snapshot is stored in module memory and is lost after VBA reset, project
unload, the unload of the host workbook or add-in, or Excel exit. Persist your
own state if a workflow must survive a restart.

- `UI_CaptureExcelUIState` replaces any prior snapshot.
- Every captured element carries a `Known` flag. Capture continues after an
  element-level failure, and restore never writes a value that was not
  captured, so a partial capture is still a usable snapshot.
  `UI_HasExcelUIStateSnapshot` therefore reports availability, not
  completeness. Only an unexpected error discards a partial snapshot.
- Restoring keeps the snapshot so that it can be replayed.
  `UI_ClearExcelUIStateSnapshot` releases the retained `Window` references;
  call it when you are done, for example in `Workbook_BeforeClose`
  ([EXAMPLES.md](docs/EXAMPLES.md#8-production-workbook-lifecycle),
  [snapshot ownership](INSTALLATION.md#snapshot-lifetime-and-window-references)).

For each Excel window, the snapshot retains the captured `Window` object and a
diagnostic label, and for the title bar the handle that object reported. Restore
never selects a target by `Application.Windows` index, and requires that the
retained object still reports the captured handle; a handle alone is never
accepted as identity. As a result:

- window reordering and activation changes do not redirect captured state;
- a still-live captured window is restored after its collection position changes;
- a newly opened window is left unchanged;
- a closed, recreated or otherwise unusable captured window is reported as a
  failure, and its state is never applied to a replacement window.

<a id="ribbon-restore-policies"></a>

### Ribbon restore policies

Capture records the window the Ribbon was read from. The optional
`RibbonPolicy` argument of both restore calls decides what happens when that
window is not the active one
([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)):

| Policy | When the captured window is not active |
|---|---|
| `UI_RibbonRefuseInactiveWindow` (default) | A `Ribbon` failure; nothing is written and no window is activated. |
| `UI_RibbonActivateCapturedWindow` | The captured window is activated, the Ribbon is written, and the window that was active is activated again. |
| `UI_RibbonLeaveUnchanged` | The Ribbon is not read or written, and nothing is reported for it. |

Under the default and the activation policies a captured window that has
closed is a `Ribbon` failure, and nothing is activated. Any other value is a
`RibbonPolicy` failure: the Ribbon is left alone and the other elements are
still restored.

The activation policy checks each window by its handle, never by caption or
position. Its failures precede those of the application-level and window-level
elements, in this order: `RibbonActivate` (the captured window did not become
active; nothing is written), `Ribbon` (the
write failed) and `RibbonFocus` (the previous window could not be made active
again; focus stays where it is). Activation fires the activation events in your
code twice and does not change `Application.EnableEvents`. When no window was
active before the restore, focus stays on the captured window.

An event handler that runs during the restore cannot change the snapshot being
restored. A restore or capture call from the handler returns `False` with a
`RestoreInProgress` entry, and the capture keeps the existing snapshot.
`UI_ClearExcelUIStateSnapshot` takes effect when the restore ends.

<a id="title-bar-ownership"></a>

## 🪟 Title-bar ownership

The title-bar subsystem owns only the `GWL_STYLE` bits `WS_CAPTION`,
`WS_SYSMENU`, `WS_THICKFRAME`, `WS_MINIMIZEBOX` and `WS_MAXIMIZEBOX`. Showing
the title bar merges the captured owned bits into the current style; it never
restores a whole historical style, so unrelated style changes are preserved.

- **Visible means the complete caption mask.** `WS_CAPTION` is
  `WS_BORDER | WS_DLGFRAME`, and a title bar counts as visible only when
  `(style And WS_CAPTION) = WS_CAPTION`. A show uses a stored baseline only when
  it carries that complete mask; otherwise it merges the full owned frame into
  the current style. Every show, including a no-op, reads the style back and
  returns `False` with a `TitleBar` diagnostic when the caption is missing.
- **State per window.** Each handle's frame state retains its owning Excel
  `Window`, so a recycled handle cannot reuse stale state. While the component
  does not own a hidden state for a window, it re-reads the live owned bits, so
  a frame change made by Excel or another add-in is adopted, not reverted.
- **Active frame checks.** `UI_SetExcelUI`, `UI_HideExcelUI`, `UI_ShowExcelUI`
  and capture read the handle from `Application.ActiveWindow.hWnd`. They write
  nothing when no window is active (`no active Excel Window is available`) or
  when `Application.hWnd` names another frame (`the active Excel Window is not
  the active native frame`). This narrows an activation race; it does not
  close it.
- **Refresh is part of the write.** A frame repaint that Windows declines is
  recorded for that window and retried on the next call.

The WinAPI path is Windows-only and best effort. The source keeps 32-bit
declaration arms, checked statically, but only 64-bit Office is certified.
[docs/TITLE_BAR.md](docs/TITLE_BAR.md) describes the mechanics.

<a id="execution-and-diagnostics"></a>

## 🛡️ Execution and diagnostics

The component uses best-effort processing:

1. a failure is recorded or logged;
2. later unrelated operations are still attempted;
3. `ScreenUpdating` is restored only where the component **confirmed** it
   changed it;
4. public entry points are fail-soft and do not raise to the caller.

A fire-and-forget call logs each failure to the Immediate Window as
`ProcName failed @ Stage | Detail`. `Stage` names the element or phase, such as
`Ribbon`, `TitleBar`, `Headings [Book1 :: Book1]`, `TargetScope` or
`Unexpected`; `Detail` carries the host error text or the validation reason.
The `WithResult` entry points return the same entries as data, in insertion
order. [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) explains the entries.

On point 3, confirmed means read back. The quiet-update scope reads
`ScreenUpdating` on entry, writes only when it was enabled, reads it again and
claims ownership only if that read reports suppression; otherwise the matching
exit writes nothing. When the second read fails, the write has already happened
but the component cannot prove it, so it owns and restores nothing and redraw
can stay off. Turn it back on from your own code if you need it.

The `WithResult` APIs return:

| Output | Meaning |
|---|---|
| `True` | No failure was recorded |
| `False` | One or more failures were recorded |
| `FailureCount` | Number of failures |
| `FailureList` | Optional 1-based ordered string array, filled only when you pass it |

Output buffers are cleared on entry. `FailureCount` is authoritative and
`FailureList` is best effort. When you pass `FailureList`, read the two
together:

| `FailureCount` | `FailureList` | Meaning |
|---|---|---|
| `0` | `Empty` | No failure was recorded |
| Greater than `0` | `Empty` | The first entry could not be allocated, so no failure is listed |
| Greater than the number of entries | Array | The list is degraded or truncated |

- When the list cannot grow, its last entry is replaced in place with a
  `Diagnostics | failure list could not be grown; …` marker. Composing that
  marker needs one short string, so under the same memory pressure the list
  can stay as it was. When Excel runs out of memory, the count is the reliable
  signal.
- When you omit `FailureList`, no list is built, so an `Empty` variable then
  says nothing about allocation.
- Declare `FailureList` as `Variant`. A variable that cannot take the list,
  such as a `String` or a `Long`, is left as it was: the call returns `False`
  and counts the list it could not deliver as one more failure.
- Recording a failure never raises to the caller.

<a id="regression-testing"></a>

## ✅ Regression testing

The six test modules of `test/` are optional; import them after the
production modules, from the same commit, in the order of the development
table of [INSTALLATION.md](INSTALLATION.md#production-source-package). Their
public runners:

```vb
Test_EXCEL_UI_RunReleaseCertification     ' the release gate
Test_EXCEL_UI_RunAll                      ' interactive, not certification; opens and closes temporary windows
Test_EXCEL_UI_RunCore                     ' interactive, not certification
Test_EXCEL_UI_RunTitleBarOnly             ' interactive, not certification
Test_EXCEL_UI_RunSnapshotIdentity         ' a unit of the release gate; also runnable alone
Test_EXCEL_UI_RunTitleBarSdiIdentity      ' a unit of the release gate; destructive: opens and closes windows
Test_EXCEL_UI_RunAchievedStateVerification ' a unit of the release gate; destructive: toggles every managed element and reads it back
Test_EXCEL_UI_RunRibbonSdiProbe           ' characterization, asserts nothing, not part of the gate
Test_EXCEL_UI_RunCertificationSelfTest    ' an isolated unit of the release gate; a failed certification must re-raise
Test_EXCEL_UI_RunOwnershipCleanupChecks   ' an isolated unit of the release gate; cleanup, unit and inventory failures must fail certification
```

> [!IMPORTANT]
> Tests manipulate the real Excel UI of the current process. Run them in a
> controlled Excel instance and save your work first: the runners create and
> close temporary workbooks and toggle every managed element. Every
> destructive runner refuses to start while a snapshot exists, and leaves that
> snapshot in place.

While developing, run the narrowest runner that covers your change, and run
`Test_EXCEL_UI_RunTitleBarOnly` first in a fresh Excel session when you
investigate title-bar behaviour. The interactive runners record no case
inventory, run neither the isolated units nor the identity units, and produce
no evidence, so their result never stands for a release.

Only `Test_EXCEL_UI_RunReleaseCertification` is release certification. Compile
the project, then run it; a passing run ends with:

```text
RESULT: PASS | COMPLETE | units=6 failed=0 skipped=0 cleanup=OK
```

It runs every mandatory unit, counts units, failures, skips and cleanup
separately, and writes a JSON document and a text report that name the Excel
build. Completeness and correctness are separate: a run that skipped a unit, or
could not record a unit, skip or finding, is `FAIL | INCOMPLETE`. A failed run
raises an error that carries the verdict and every finding.

On Windows, `tools\Certify-EXCEL_UI.cmd` builds a development workbook from a
clean checkout, compiles it, runs the certification and collects the evidence
in a folder bound to the commit. `tools\Check-EXCEL_UI.cmd` runs that
certification, then the other runners, the demo checks and the add-in build
and actions, with a log per runner and a summary. [docs/EXCEL.md](docs/EXCEL.md) describes both, the
evidence bundle and its validation.

<a id="what-the-case-inventory-covers"></a>
<a id="what-the-achieved-state-covers"></a>
<a id="what-cleanup-ok-covers"></a>

Certification compares the cases that ran with the 69 cases of
[`tools/certification-manifest.json`](tools/certification-manifest.json), reads
back every write of the `AchievedStateVerification` unit, and compares the host
on exit with its state on entry. [docs/EXCEL.md](docs/EXCEL.md) states each
contract: the [case inventory](docs/EXCEL.md#case-inventory), the
[achieved state](docs/EXCEL.md#achieved-state) and
[`cleanup=OK`](docs/EXCEL.md#cleanup).

<a id="demo-and-release-assets"></a>

## 🖼️ Demo and release assets

The three demo modules of `demo/` build the demo sheet, `DEMO_UI`, which shows
each feature of the API on one page:

- The check boxes only **select** what the next **SHOW SELECTED UI** or
  **HIDE SELECTED UI** changes; only **SELECT ALL**, **CLEAR ALL** and
  **RESET SHEET** change them.
- The **NOW** column shows each element's state in the active window;
  **REFRESH STATE** reads it again.
- **KIOSK**, **ANALYST** and **MINIMAL** apply a view of all eight elements;
  **SHOW ALL UI** shows the Ribbon and the title bar of the active window, the
  headings, sheet tabs and gridlines of every window, and the Excel-wide
  elements.
- **Target scope** and **Ribbon restore** set the `TargetScope` and the
  `RibbonPolicy` the actions use; **CAPTURE STATE**, **RESTORE STATE** and
  **CLEAR SNAPSHOT** drive the snapshot.
- **LAST RESULT** lists every entry the API returned, so a partial result
  never looks like a success.

`Demo_CreateDemoSheet` builds the sheet. It deletes every cell and shape of
`DEMO_UI` and builds it again, so do not store other data there; it refuses a
protected sheet. Opening a saved demo workbook runs no macro: `ThisWorkbook`
holds no code. The demo is an example of calling the API, not a second
product: production code should call the API directly, not the demo
procedures, and `M_DEMO_TESTS` holds only a smoke test of the demo actions.

The macro-enabled demo workbook is not committed to Git. A tested workbook is
published as a GitHub Release asset, named for the tag it was built from:

```text
EXCEL_UI_DEMO_v<major>.<minor>.<patch>.xlsm
```

Use the workbook of the release you install. Not every release carries one, and
those older than v1.2.0 predate the demo sheet described above. To build one on
Windows, run `tools\Build-EXCEL_UI-Demo.cmd` from a clean checkout of the tag.
Each release also carries the source archives `VBA-EXCEL_UI-X.Y.Z.zip` and
`VBA-EXCEL_UI-X.Y.Z.tar.gz` and their `SHA256SUMS`;
[RELEASING.md](RELEASING.md) lists every asset.

From v1.4.0 on, a release also carries the Excel add-in
`EXCEL_UI_v<major>.<minor>.<patch>.xlam`. It adds an **Excel UI** tab to the
Ribbon that shows or hides each element of the active window, captures,
restores and clears the snapshot, and shows every element again; Ctrl+Shift+U
does the same when the Ribbon is hidden. No VBA is needed to use it.
[INSTALLATION.md](INSTALLATION.md#excel-add-in) explains how to load, update
and remove it; `tools\Build-EXCEL_UI-AddIn.cmd` builds it from a clean
checkout.

<a id="emergency-recovery"></a>

## 🆘 Emergency recovery

Run:

```vb
UI_ShowExcelUI
```

This does not require an existing snapshot and is the preferred recovery command after interrupted development, missing snapshot state, or a VBA reset. During development, keep a macro that calls it on the Quick Access Toolbar ([EXAMPLES.md](docs/EXAMPLES.md#9-emergency-recovery-macro)).

<a id="requirements"></a>

## 💻 Requirements

- Microsoft Excel desktop for Windows, VBA7, on 64-bit Office: the only
  bitness on which I certify releases. The 32-bit WinAPI declarations are kept
  and checked statically, but 32-bit Office is not certified
  ([#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51)).
- A macro-enabled workbook or add-in host, VBA project access for importing
  `.bas` modules, and a host policy that permits the required WinAPI calls.
- No third-party DLL, COM component, package manager, or non-standard VBA
  reference.

Excel for macOS, Excel for the web and non-Excel VBA hosts are not supported.

## 🔍 Scope and limitations

- **Windows only.** Title-bar control depends on WinAPI.
- **Current Excel instance.** Application-level properties affect the running Excel process.
- **In memory only, no durable transaction.** Snapshots do not survive VBA reset or Excel restart, and process termination can prevent restoration.
- **Ribbon restore needs the captured window active.** Restore refuses an inactive captured window unless you choose `UI_RibbonActivateCapturedWindow`, which fires activation events in your code ([Ribbon restore policies](#ribbon-restore-policies)).
- **Ribbon behaviour is measured on two hosts.** Excel 16.0 builds 20131 and 20430, 64-bit. It can vary by Office channel, update ring and administrative policy ([docs/RIBBON_SDI_BEHAVIOR.md](docs/RIBBON_SDI_BEHAVIOR.md)).
- **Best-effort Ribbon and frame behavior.** Excel, Windows, add-ins, and window mode can affect visible results.
- **Not a security boundary.** Hidden Excel UI does not prevent other code or informed users from changing state.

## Documentation map

| Document | Purpose |
|---|---|
| [INSTALLATION.md](INSTALLATION.md) | Fresh install of the modules or the Excel add-in, upgrade, required modules, validation, troubleshooting, removal |
| [CHANGELOG.md](CHANGELOG.md) | Release history, including what each release changed and certified |
| [CONTRIBUTING.md](CONTRIBUTING.md) | Contributor workflow: branches, commits, validation, evidence and pull requests; it links [docs/GOVERNANCE.md](docs/GOVERNANCE.md) and [docs/ISSUE_LABELS.md](docs/ISSUE_LABELS.md) |
| [RELEASING.md](RELEASING.md) | Release preparation, certification, evidence and publication |
| [SECURITY.md](SECURITY.md) | Security reporting and safe-use boundaries |
| [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md) | Expected conduct and how it is enforced |
| [AGENTS.md](AGENTS.md) | Instructions for automated coding assistants working in this repository |
| [docs/EXAMPLES.md](docs/EXAMPLES.md) | Practical calls of the API, from a lighter shell to a production workbook lifecycle |
| [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) | Symptoms, the failure entries behind them, and what to do |
| [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) | What each module owns, the call flows, error boundaries and design principles |
| [docs/TITLE_BAR.md](docs/TITLE_BAR.md) | How the title bar is written through WinAPI: owned bits, the frame registry, recovery and test seams |
| [docs/RIBBON_SDI_BEHAVIOR.md](docs/RIBBON_SDI_BEHAVIOR.md) | Measured Ribbon behaviour across workbook windows, and the model it commits the component to |
| [docs/EXCEL.md](docs/EXCEL.md) | Excel certification, the regression runners, the demo and add-in checks, and importing modules into a workbook or add-in from the command line |
| [docs/VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md) | Rules for the VBA source |
| [docs/VBA_CALL_CHECKER.md](docs/VBA_CALL_CHECKER.md) | The advisory check of calls across modules |
| [docs/REPOSITORY_STRUCTURE.md](docs/REPOSITORY_STRUCTURE.md) | The file tree and what each directory holds |
| [Regression tests](test/) | Behavioral verification: the harness and one module per suite |
| [GitHub Releases](https://github.com/danielep71/VBA-EXCEL_UI/releases) | Release notes, source archives, tested demo workbooks and add-ins |

<a id="status"></a>

## 📌 Status

Stable. The current release is v1.3.0. Every public `UI_...` procedure and enum
member keeps its name, parameter order and defaults; [CHANGELOG.md](CHANGELOG.md)
lists what each release changed and certified, and
[INSTALLATION.md](INSTALLATION.md#current-release-boundaries) states what the
current release certifies.

## 👤 Author

**Daniele Penza**

## 📄 License

Licensed under the [MIT License](LICENSE).
