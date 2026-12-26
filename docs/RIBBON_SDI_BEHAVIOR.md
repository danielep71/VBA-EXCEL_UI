# 🎀 Ribbon behaviour under the Single Document Interface

> **Model:** active-window only, measured on two 64-bit hosts.
> **Produced by:** `Test_EXCEL_UI_RunRibbonSdiProbe` in `test/M_EXCEL_UI_TEST_SNAPSHOT.bas`, a characterization that asserts nothing and is not part of the release gate.

Modern Excel uses the Single Document Interface: each workbook window is its own top-level window with its own Ribbon. Every mechanism the component can use to read or write the Ribbon is application-scoped and takes no window argument:

```text
Application.CommandBars("Ribbon").Visible                     no window argument
Application.ExecuteExcel4Macro("Get.ToolBar(7,""Ribbon"")")   no window argument
Application.ExecuteExcel4Macro("Show.TOOLBAR(""Ribbon"",…)")  no window argument
```

So a per-window Ribbon can only show up as a difference between readings taken while different windows are active, or as a disagreement between the mechanisms. This document records that measurement and the contract built on it.

## 🔁 How to reproduce

Save unsaved work first: the probe creates and closes temporary workbooks and toggles the Ribbon.

1. Import all four `src/` modules and the six modules of `test/`, or build a development workbook as [EXCEL.md](EXCEL.md#workbook-sync) describes.
2. **Debug → Compile VBAProject.**
3. In the Immediate Window (**Ctrl+G**):

```vba
Test_EXCEL_UI_RunRibbonSdiProbe
```

The probe writes `EXCEL_UI_certification_*.ribbon.txt` and `.ribbon.json` to `%TEMP%` and prints both. Add a new host to the measurements below when its readings differ.

## 📏 What is measured

| Reading | Why it is recorded |
|---|---|
| `CommandBars("Ribbon").Visible` | The component's primary read. |
| `CommandBars("Ribbon").Height` | A collapsed, rather than hidden, Ribbon can report `Visible = True` while its height falls to the tab strip. |
| `Get.ToolBar(7,"Ribbon")` | The component's XLM fallback, used when the object model refuses. |

| # | Scenario | Question it answers |
|---|---|---|
| 1 | Baseline, window A | What does a visible Ribbon read as on this host? |
| 2 | Hide with A active, observe A then B | Does hiding affect a window that already existed? |
| 3 | Show with B active, observe B then A | Is the behaviour symmetric? |
| 4 | Create window C after a hide, observe C then A | Does a new window inherit the hidden state? |
| 5 | Capture on A, hide, activate B, restore, observe B then A | Does the snapshot contract hold for the Ribbon? |

## 📊 Measurements

| Host | Excel | Windows | Recorded |
|---|---|---|---|
| 1 | 16.0 build 20131, x64, VBA7 | Windows (64-bit) NT 10.00 | 2026-08-19 18:51:14 |
| 2 | 16.0 build 20430, x64, VBA7 | Windows (64-bit) NT 10.00 | 2026-11-06 15:00:47, with the fail-closed Ribbon restore |

Both hosts recorded the same nine readings:

```text
scenario              window  CommandBars.Visible  Height  XLM
1-Baseline            A       True                 178     True
2-HiddenOnA           A       False                178     False
2-HiddenOnA           B       True                 178     True
3-ShownOnB            B       True                 178     True
3-ShownOnB            A       False                178     False
4-NewWindowAfterHide  C       False                178     False
4-NewWindowAfterHide  A       False                178     False
5-RestoredFromB       B       True                 178     True
5-RestoredFromB       A       False                178     False
```

In scenario 5, host 2 also logged the refused restore:

```text
UI_ResetExcelUIToSnapshot failed @ Ribbon | captured Ribbon window is not the active window; the Ribbon acts only on the active window, so no state was applied and no window was activated | EXCEL_UI_Development.xlsm :: EXCEL_UI_Development.xlsm
```

## 🔎 Findings

- **The Ribbon is per-window.** Hiding with A active left B visible (scenario 2); showing with B active left A hidden (scenario 3). Each write affects the active window and nothing else.
- **A window created after a hide is hidden** (scenario 4). At that moment the last write and the active window's state were both hidden, so the measurement cannot tell which one a new window inherits.
- **A restore through the active window misses the captured one** (scenario 5). A value captured from A and applied while B is active lands on B and leaves A hidden. Without the fail-closed restore this reported success; with it, the restore reports a `Ribbon` failure and writes nothing. The readings are the same in both cases, because B was already visible.
- **`Height` is inert**: 178 in all nine readings, hidden ones included, so it cannot detect a collapsed Ribbon on these hosts.
- **The two reads agree**: `Visible` and `Get.ToolBar(7,"Ribbon")` returned the same value in all nine readings.

| Model | Verdict |
|---|---|
| Application-wide | Ruled out by scenarios 2 and 3. |
| **Active-window only** | **Selected.** Every write affects the active window alone. |
| Cached and propagated | Partly true: new windows inherit at creation (scenario 4), a property of window creation, not of the write scope. |
| Host-dependent | Not ruled out; two hosts gave the same readings. |

## 📜 Contract

Unlike the title bar, whose style the component writes to a captured window handle, the Ribbon can be restored to a specific window only by activating that window, writing, and returning focus. Activation is visible and can fire `Workbook_WindowActivate` handlers in caller code, so the caller chooses it with the `RibbonPolicy` argument of the restore calls. When the captured window is not active, `UI_RibbonRefuseInactiveWindow` (the default) reports a `Ribbon` failure and writes nothing, `UI_RibbonActivateCapturedWindow` activates the captured window, writes, and activates the previous window again, and `UI_RibbonLeaveUnchanged` leaves the Ribbon alone. [Ribbon restore policies](../README.md#ribbon-restore-policies) in the README gives the full contract.

The `TitleBarSdiIdentity` certification unit runs the five cases of these policies. `README.md` states the Ribbon's scope as the active window.

Open questions, with no current decision depending on them:

- whether `UI_SetExcelUI(Ribbon:=…)` should apply to every window or only the active one, the public-contract question the `UIWindowTargetScope` enum already raises for other elements;
- whether a new window inherits from the active window or from the last write.

## ⚠️ Limitations

- The probe measures what the host reports, not what is drawn on screen.
- Two 64-bit hosts are two data points. Ribbon behaviour can vary by Office channel, update ring and administrative policy, and 32-bit Office is neither measured nor certified ([#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51)).
- An add-in that manipulates the Ribbon can influence the readings. Prefer a clean Excel session with other add-ins disabled, the Excel UI add-in among them.
