# 🏗️ Architecture

The component is four cohesive modules with `M_EXCEL_UI` as the public facade.
The [README](../README.md#architecture) gives the module graph and the
dependency rules; this page describes what each module owns, how a call flows
through them, and where failures are contained.

---

## 🧱 Module responsibilities

### `M_EXCEL_UI` — the facade

Owns the documented `UI_…` surface, the three public enums, visibility and scope validation, and apply orchestration. Delegates everything else.

Holds **no** mutable state.

### `M_EXCEL_UI_RUNTIME` — shared services

| Group | Members |
|---|---|
| Diagnostics | `UI_RuntimeHandleFailure`, `UI_RuntimePublishFailureList`, `UI_RuntimeClearResultBuffer`, `UI_RuntimeBuildErrorText`, `UI_RuntimeBuildWindowLabel`, `UI_RuntimeLogFailure` |
| Quiet-update scope | `UI_RuntimeBeginQuietUpdate`, `UI_RuntimeEndQuietUpdate` |
| Host access | `UI_RuntimeTryGetRibbonVisible`, `UI_RuntimeTrySetRibbonVisibleIfNeeded`, `UI_RuntimeTryGetBooleanProperty`, `UI_RuntimeTrySetBooleanPropertyIfNeeded`, `UI_RuntimeSetScrollBarsKeepingTabs` (writes back each window's Workbook Tabs after a Scroll Bars change, [#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)) |

Has **no** project-module dependency.

Its only mutable state is three one-shot regression seams: failure-list growth, failure-list first allocation and the quiet-update scope. Everything else is stateless.

> [!IMPORTANT]
> The failure accumulator is reached **from error handlers**, so it is built so that the outputs which cannot fail happen before the ones that can. `Succeeded` is cleared and `FailureCount` incremented before any allocation is attempted, because a diagnostic that replaces the failure it was invoked to record is worse than no diagnostic at all.
>
> `FailureCount` is therefore authoritative and `FailureList` is best effort. They can disagree. When the list cannot grow, a `Diagnostics` marker replaces the last existing entry in place, without copying the list, because reporting an allocation failure must not itself allocate ([#277](https://github.com/danielep71/VBA-EXCEL_UI/issues/277)). When not even the first entry can be allocated there is no slot to mark, so the list stays `Empty` while `FailureCount` still counts every failure. Neither case guarantees diagnostic text when Excel is out of memory; the count is the reliable signal.

### `M_EXCEL_UI_SNAPSHOT` — snapshot subsystem

Owns all snapshot state, the retained `Window` identities, the captured title-bar frame identity, and both capture and restoration passes. It also owns the Ribbon restore policies, the activation and focus return of `UI_RibbonActivateCapturedWindow`, and the guard that keeps a running restore from being changed by a handler it triggers. See [Snapshot lifecycle and identity](../README.md#snapshot-lifecycle-and-identity).

### `M_EXCEL_UI_TITLEBAR` — WinAPI subsystem

Owns every WinAPI declaration, the owned style-bit mask, and a **per-window frame registry** keyed by top-level handle, in which each entry retains the Excel `Window` that owns the handle as its generation identity. See [TITLE_BAR.md](TITLE_BAR.md).

Has **no** project-module dependency — which is why it carries its own error-text builder rather than calling the runtime one. The duplication is the price of that isolation and is intentional.

Its surface is split deliberately: explicit-handle entry points for callers that must read now and write later, and active-window wrappers for callers that have no target of their own.

| Form | Used by |
|---|---|
| `UI_TryGetActiveFramePair`, `…ForHwnd` / `…ForHwndIfNeeded`, `UI_InternalIsTitleBarFrameAlive` | `M_EXCEL_UI_SNAPSHOT` — pairs the active `Window` with its handle at capture, then writes through the captured handle |
| `UI_TryGetTitleBarVisible` / `UI_TrySetTitleBarVisibleIfNeeded` | `M_EXCEL_UI` — acts on the active window |

---

## 🔗 Dependency graph

```text
M_EXCEL_UI
├── M_EXCEL_UI_RUNTIME
├── M_EXCEL_UI_TITLEBAR
└── M_EXCEL_UI_SNAPSHOT
    ├── M_EXCEL_UI_RUNTIME
    └── M_EXCEL_UI_TITLEBAR
```

Deliberately acyclic. No snapshot state or title-bar state is duplicated in the facade.

---

## 🔀 Call flow — a selective apply

```text
UI_SetExcelUI  /  UI_SetExcelUI_WithResult
        │
        ▼
UI_ApplyExcelUIState                    (shared worker)
        │
        ├─ enter quiet-update scope
        ├─ validate every UIVisibility and the TargetScope
        ├─ Ribbon            ──► UI_RuntimeTrySetRibbonVisibleIfNeeded
        ├─ application-level ──► UI_RuntimeTrySetBooleanPropertyIfNeeded
        ├─ window-level      ──► UI_ApplyWindowLevelState   (per window)
        ├─ title bar         ──► UI_TrySetTitleBarVisibleIfNeeded   (active window)
        └─ leave quiet-update scope
```

Both selective entry points delegate to one worker, so validation, ordering and best-effort semantics cannot drift between the logging and structured-result paths.

Snapshot restoration takes a different route for the title bar, and the difference is the point:

```text
UI_ResetExcelUIToSnapshot  /  …_WithResult
        │
        ▼
UI_SnapshotRestoreCore
        │
        ├─ title bar         ──► UI_SnapshotTryResolveTitleBarFrame (Window/hWnd pair)
        │                        then UI_TrySetTitleBarVisibleForHwndIfNeeded
        ├─ Ribbon            ──► by RibbonPolicy:
        │                          refuse (default)  UI_SnapshotTryResolveRibbonWindow (captured window must be open and active)
        │                                            then UI_RuntimeTrySetRibbonVisibleIfNeeded
        │                          activate          UI_SnapshotRestoreRibbonByActivation (activate, write, return focus)
        │                          leave unchanged   skipped
        ├─ application-level ──► UI_RuntimeTrySetBooleanPropertyIfNeeded
        │                        (Scroll Bars through UI_RuntimeSetScrollBarsKeepingTabs)
        └─ per window        ──► retained Window object, liveness-probed
```

The apply path acts on the active window; the restore path acts on the **captured** window. The Ribbon has no window argument, so by default restore writes it only while the captured window is the active one, and otherwise reports a failure without activating anything. `RibbonPolicy:=UI_RibbonActivateCapturedWindow` activates the captured window, proves each activation by `Window.hWnd`, writes the Ribbon and returns focus, reporting `RibbonActivate`, `Ribbon` and `RibbonFocus` in that order ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)). See [Ribbon restore policies](../README.md#ribbon-restore-policies).

---

## 🛡️ Error boundaries

Failure containment is layered:

| Layer | Boundary |
|---|---|
| Property write | `UI_RuntimeTrySet…` returns `False` plus a reason; never raises |
| Per window | `UI_ApplyWindowLevelState` handles errors locally, records one entry, returns — so the enumeration continues |
| Whole pass | `UI_ApplyExcelUIState` records an `Unexpected` entry and ends the quiet-update scope, which restores `ScreenUpdating` only if it confirmed the suppression |

> [!NOTE]
> The per-window boundary matters most with multi-window targeting: without it, one unusable window would abandon every window still to be visited.

---

## 🧰 Internal test seams

The `UI_Internal*` members of `M_EXCEL_UI_RUNTIME`, `M_EXCEL_UI_SNAPSHOT` and `M_EXCEL_UI_TITLEBAR` are `Public` only for same-project regression access; the one exception, `UI_InternalIsTitleBarFrameAlive`, is a liveness probe the snapshot engine uses. `Option Private Module` keeps them out of the cross-project automation namespace, and `tools/public_api_manifest.txt` tracks them under `[project-public]`, with no compatibility promise. **Production code must not call the seams.** The two below shape the title-bar design; [TITLE_BAR.md](TITLE_BAR.md#-regression-seams) lists the title-bar seams, and each seam's header in the source says why it exists.

| Seam | Purpose |
|---|---|
| `UI_InternalMergeTitleBarStyleBits` | Validate the merge policy as pure arithmetic, with no window and no host |
| `UI_InternalResetTitleBarBaseline` | Discard the captured owned-bit baseline, reproducing post-project-reset state |

The second exists because a regression case cannot otherwise reach the cold-start branch: VBA offers no supported way to clear another module's private state, and any earlier title-bar operation in the session captures a baseline first.

---

## 🧭 Design principles

1. **Explicit caller intent:** tri-state values, never ambiguous optional Booleans.
2. **One owner for UI state:** no scattered raw toggles.
3. **Continue where safe:** one failed element never blocks the rest.
4. **Diagnostics on demand:** log, or receive failures as data.
5. **Show-all is not restore:** two different operations, two different calls.
6. **Preserve host state:** skip no-op writes, and restore only a `ScreenUpdating` suppression confirmed by readback.
7. **Never write to an object you cannot prove is the right one:** refusing and reporting beats a silent misdirection.
8. **Document platform sensitivity:** the Ribbon and the title bar are best effort, and their measured limits are published rather than assumed.
