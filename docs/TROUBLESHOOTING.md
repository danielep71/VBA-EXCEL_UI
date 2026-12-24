# 🧯 Troubleshooting

Each section names a symptom, what causes it, and what to do. Recovery is best
effort: the [README](../README.md#emergency-recovery) explains what
`UI_ShowExcelUI` can and cannot promise, and
[TITLE_BAR.md](TITLE_BAR.md) explains how the title bar is written.

---

## 🆘 Excel UI is stuck hidden

**Run this first:**

```vb
UI_ShowExcelUI
```

It asks every managed element to show and needs no snapshot, so it also works
after a VBA project reset, when the snapshot is gone. It is best effort. If an
element does not come back, it logs the failure in the Immediate Window: for
the title bar, `TitleBar | title-bar show did not produce a visible caption`,
or a refusal such as `no active Excel Window is available`. Activate a workbook
window and run it again.

With the [Excel add-in](../INSTALLATION.md#excel-add-in) loaded, press
**Ctrl+Shift+U** instead: it runs **Show all UI**, also when the Ribbon is
hidden.

If the module is not currently importable, for example in a broken project
state, restart Excel. The window style belongs to the process and resets with
it.

An interrupted regression run can leave the UI hidden in the same way: run
`UI_ShowExcelUI`.

---

## ⚙️ Compile errors

### *Sub or Function not defined*

All four `src/` modules are required; importing only `M_EXCEL_UI.bas` is not a
valid installation. Import `M_EXCEL_UI_RUNTIME`, `M_EXCEL_UI_TITLEBAR`,
`M_EXCEL_UI_SNAPSHOT` and `M_EXCEL_UI`, then recompile. See
[INSTALLATION.md](../INSTALLATION.md).

### *Ambiguous name detected*

A module was imported twice, or the old single module was left in place
alongside the new ones. Remove the duplicates and import each module once.

---

## 🧪 Certification or a runner refuses to start

Every destructive runner refuses to start while a snapshot exists, and leaves
that snapshot in place. Run `UI_ClearExcelUIStateSnapshot`, then retry.

---

## 🎀 Ribbon changed on the wrong window

**Symptom:** the Ribbon hid or reappeared on a different workbook window than
expected, or a restored snapshot left the original window's Ribbon unchanged.

**This is expected.** Ribbon visibility is per workbook window under the Single
Document Interface, and every mechanism Excel exposes acts on the active
window; none accepts a window argument.

| Operation | Reaches |
|---|---|
| `UI_SetExcelUI Ribbon:=…` | The active window |
| Snapshot restore (default policy) | The captured window only, and only while it is active. Otherwise a `Ribbon` failure is reported and nothing is written |
| Snapshot restore with `RibbonPolicy:=UI_RibbonActivateCapturedWindow` | The captured window, which restore activates for the write before returning focus |

**Work around it** by restoring with the captured window active, by activating
each window in turn and calling `UI_SetExcelUI Ribbon:=…` for each, or by
passing `RibbonPolicy:=UI_RibbonActivateCapturedWindow`, which fires window
and workbook activation events in your code twice
([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)). See
[Ribbon restore policies](../README.md#ribbon-restore-policies) and the
measured behaviour in [RIBBON_SDI_BEHAVIOR.md](RIBBON_SDI_BEHAVIOR.md).

---

## 🎀 A Ribbon failure is reported on restore

These stages come from the `RibbonPolicy` of a restore, or from an activation
handler that calls the API while the restore runs:

| Stage | Meaning |
|---|---|
| `Ribbon` | The captured window is closed, its handle changed or, under the default policy, it is not active (nothing written, no window activated); or the Ribbon write itself failed |
| `RibbonActivate` | The activation policy could not make the captured window active; the Ribbon was not written |
| `RibbonFocus` | The window that was active before could not be activated again after the Ribbon step, whether or not the write succeeded; focus stays where it is |
| `RibbonPolicy` | The `RibbonPolicy` value is not a `UIRibbonRestorePolicy` member; the Ribbon was left alone and the other elements were restored |
| `RestoreInProgress` | A restore or capture was called, for example from a `Workbook_WindowActivate` handler, while a restore was running; the running restore is unchanged |

For a `Ribbon` failure, activate the captured window and restore again, pass
`RibbonPolicy:=UI_RibbonActivateCapturedWindow`, or set the Ribbon with
`UI_SetExcelUI`.

---

## 🪟 Title bar changed on the wrong window

**Symptom:** a hide or show affected a different window than intended.

`UI_HideExcelUI`, `UI_ShowExcelUI` and `UI_SetExcelUI` act on the active
window. Activate the one you mean first.

Snapshot restoration targets the captured window regardless of which is
active. The apply path follows you; the restore path follows the snapshot.

---

## ⚠️ A `TitleBar` failure is reported on restore

```text
TitleBar | captured title-bar window is no longer open; no state was applied
```

**This is correct behaviour, not a defect.** The window whose frame was
captured has closed, so there is nothing correct to restore to. Applying one
window's captured frame to whichever window happens to be active is the
misdirection this refusal prevents.

The same refusal, with nothing written, reads
`captured title-bar window is no longer open or usable` when the retained
`Window` no longer responds, and
`captured title-bar Window/hWnd identity no longer matches` when the retained
`Window` reports a different handle: the captured window was recreated, or
its handle was reissued.

**Fix:** capture again from the window you intend to restore, or call
`UI_ShowExcelUI`, which acts on the active window and needs no snapshot.

---

## 🪟 A show did not restore the frame I captured

**Symptom:** you hid the title bar, something else changed the window frame,
and your next `UI_ShowExcelUI` left that change in place instead of restoring
the frame as it was before your hide.

**This is intended.** While this component holds a frame hidden, a frame
change made by Excel or another add-in contradicts the bits it last wrote. The
registry then discards its stored baseline instead of overriding the other
component's change. The next show starts from the live frame: it keeps that
frame if it already has a complete caption, and otherwise merges in the full
owned frame (caption, system menu, sizing frame, minimize and maximize boxes).

**Fix:** if you need specific frame bits back, set them yourself after the
show. A snapshot does not help here: it records only whether the title bar was
visible, and restores it through the same frame registry as a show.
`UI_ShowExcelUI` either leaves a complete caption or reports a `TitleBar`
failure; it does not promise the frame you had before the hide.

---

## 🪟 A title-bar or Ribbon call is refused

These texts can follow `TitleBar |` or `Ribbon |` in a failure entry:

| Text | Meaning | What to do |
|---|---|---|
| `no active Excel Window is available` | No workbook window is active, so there is no frame to address | Activate a workbook window and retry |
| `the active Excel Window is not the active native frame` | `Application.ActiveWindow` and `Application.Hwnd` disagree, usually during an activation change | Retry once the window switch has finished |
| `unable to allocate title-bar frame state` | No open Excel window reports the handle, or the frame registry could not grow | Activate a workbook window and retry |
| `title-bar show did not produce a visible caption` / `title-bar show completed without a visible caption` | The readback after a show lacks `WS_BORDER` or `WS_DLGFRAME` | Retry `UI_ShowExcelUI`; if it persists, restart Excel |
| `no active Excel Window owns the Ribbon; its state was not captured` | Capture found no active window for the Ribbon | Capture with a workbook window active |
| `captured Ribbon window is no longer open or usable; no state was applied` | The window the Ribbon was read from has closed or no longer responds | Capture again, or set the Ribbon with `UI_SetExcelUI` |
| `captured Ribbon window is no longer open or usable; its frame handle changed, so no state was applied` | The retained Window now reports another handle | Capture again |
| `captured Ribbon window is not the active window; the Ribbon acts only on the active window, so no state was applied and no window was activated` | Default policy: another window is active | Activate the captured window and restore again, or pass `UI_RibbonActivateCapturedWindow` |
| `no Excel Window is active; the Ribbon was not restored and no window was activated` | No workbook window is active during the restore | Activate the captured window and restore again |
| `captured Ribbon window could not be activated; the Ribbon was not restored` | Stage `RibbonActivate`: the activation policy could not make the captured window active | Activate the captured window yourself and restore again |
| `previously active window is no longer open or usable; focus was left on the captured Ribbon window` | Stage `RibbonFocus`: focus could not return after the Ribbon step | Activate the window you want |

---

## 🎀 Ribbon does not react

**Symptom:** `Ribbon:=UI_Hide` appears to do nothing, while other elements
respond.

**Causes:** host-specific Ribbon behaviour, Excel 4 macro restrictions in the
environment, or transient UI lag.

**Check:**

- Do other application-level elements respond? If so, the API path is fine.
- Allow a short settle period after the call.
- Run `Test_EXCEL_UI_RunCore` and read the Immediate Window.
- Run `Test_EXCEL_UI_RunRibbonSdiProbe` to characterize the behaviour on your
  host.
- In the demo, use **REFRESH STATE** and read the **NOW** column to see what
  the active window reports.

Ribbon control depends on legacy macro support and is best effort. A failed
Ribbon *read* does not block the *write*; it only disables no-op suppression.

---

## 🪟 Title bar does not hide cleanly

**Symptom:** a thin strip remains, or the round trip looks slightly
inconsistent.

**Causes:** the WinAPI path is best effort; residual non-client frame
rendering; Excel version, window state or desktop composition differences.

**Check:**

- Test in both restored and maximized states.
- Run `Test_EXCEL_UI_RunTitleBarOnly`.
- With two workbooks open, run `Test_EXCEL_UI_RunTitleBarSdiIdentity`.
- Read [TITLE_BAR.md](TITLE_BAR.md).

---

## 📸 Restore does not reproduce everything

| Situation | Behaviour |
|---|---|
| A captured window was closed | Reported and skipped; state is never applied to a replacement |
| A window opened after capture | Left unchanged; nothing was captured for it |
| An element was unreadable at capture | Left alone; restore never writes an uncaptured value |
| The captured title-bar window was closed | Reported as a `TitleBar` failure; never redirected |
| The captured Ribbon window is closed or not active | Reported as a `Ribbon` failure; nothing is written and no window is activated, unless `RibbonPolicy:=UI_RibbonActivateCapturedWindow` activates an open captured window |

Windows being reordered is not a cause: restoration matches by retained object
identity, not collection index. Look for entries like:

```text
WindowIdentity [Book1 :: Book1] | captured window is no longer open or usable; no state was applied
```

---

## ☑️ Demo sheet looks wrong

The check boxes are only the selection for the next **SHOW SELECTED UI** or
**HIDE SELECTED UI**; the current state is in the **NOW** column. If the sheet
itself looks wrong, check that it is named `DEMO_UI` and rebuild it with
`Demo_CreateDemoSheet`.

`Demo_CreateDemoSheet` rebuilds `DEMO_UI` destructively and clears the
selection. Do not store unrelated data on that sheet.

---

## 📝 The Immediate Window shows failures but execution continued

Normal. The component is fail-soft: one failed element does not stop later
ones.

Some diagnostics appear during a passing test run:
`UI_ResetExcelUIToSnapshot failed @ NoSnapshot` during
`TST_Case_ResetWithoutSnapshot_NoOp` is the expected behaviour being observed.

To get failures as data rather than log output, use the `_WithResult` entry
points and read `FailureCount` and `FailureList`
([EXAMPLES.md](EXAMPLES.md#12-verifying-a-restore-actually-worked)).
