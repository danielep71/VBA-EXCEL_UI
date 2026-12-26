# 💡 Examples

Practical calls of the public API, roughly in order of increasing
sophistication. The [README](../README.md#quick-start) introduces each entry
point; [TROUBLESHOOTING.md](TROUBLESHOOTING.md) explains the failures these
examples can report.

---

## 🪶 1. Lighter shell

Reduce chrome but keep the worksheet aids.

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Hide, _
    ScrollBars:=UI_Show, _
    FormulaBar:=UI_Show, _
    Headings:=UI_Show, _
    WorkbookTabs:=UI_Show, _
    Gridlines:=UI_Show, _
    TitleBar:=UI_LeaveUnchanged
```

---

## 📊 2. Worksheet aids only

Omitted arguments are `UI_LeaveUnchanged`, so this touches nothing else.

```vb
UI_SetExcelUI _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide
```

---

## 🔒 3. Full constrained shell

```vb
UI_HideExcelUI
```

> [!WARNING]
> `UI_ShowExcelUI` later means *show everything*, not *restore what was there*. If the user's original layout matters, use a snapshot — example 5.

---

## 🎯 4. Target the active window only

```vb
UI_SetExcelUI _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide, _
    TargetScope:=UI_TargetActiveWindow
```

Other open windows keep their current appearance. See [Target scopes](../README.md#target-scopes).

---

## 📸 5. Capture, constrain, restore

The core workflow.

```vb
UI_CaptureExcelUIState

UI_HideExcelUI

'   ... guided workflow ...

UI_ResetExcelUIToSnapshot
UI_ClearExcelUIStateSnapshot
```

> [!TIP]
> The final clear releases the retained `Window` references. Restoring alone does not — the snapshot is deliberately kept so it can be replayed.

---

## 🩺 6. Structured diagnostics

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant
Dim i As Long

OK = UI_SetExcelUI_WithResult( _
        Ribbon:=UI_Hide, _
        StatusBar:=UI_Show, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)

If Not OK Then
    Debug.Print CStr(FailureCount) & " failure(s)"
    If IsArray(FailureList) Then
        For i = LBound(FailureList) To UBound(FailureList)
            Debug.Print FailureList(i)
        Next i
    End If
End If
```

---

## ✅ 7. Confirmed capture

When you must know the baseline was actually recorded before constraining the shell.

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant

OK = UI_CaptureExcelUIState_WithResult(FailureCount, FailureList)

If Not OK Then
    Debug.Print "Capture incomplete: " & FailureCount & " failure(s)"
End If

If UI_HasExcelUIStateSnapshot Then
    UI_HideExcelUI
End If
```

> [!NOTE]
> `False` does not mean *no snapshot*. A partial capture is still usable — the failure list names what was missed, and restore simply leaves those elements alone.

---

<a id="8-production-workbook-lifecycle"></a>

## 🏭 8. Production workbook lifecycle

The pattern most application-style workbooks want: change only this workbook's windows, check each result, and give the shell back when the workbook really closes.

```vb
'--- ThisWorkbook -------------------------------------------------------------

Private Sub Workbook_Open()
    Dim OK As Boolean
    Dim FailureCount As Long
    Dim FailureList As Variant

    'Record the state to return to; a partial capture is still usable
    OK = UI_CaptureExcelUIState_WithResult(FailureCount, FailureList)
    If Not UI_HasExcelUIStateSnapshot Then Exit Sub

    'Change only this workbook's windows: it is the active workbook here
    OK = UI_SetExcelUI_WithResult( _
            Ribbon:=UI_Hide, _
            StatusBar:=UI_Hide, _
            Headings:=UI_Hide, _
            WorkbookTabs:=UI_Hide, _
            Gridlines:=UI_Hide, _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            TargetScope:=UI_TargetActiveWorkbookWindows)

    'Undo a partial change rather than leave a half-configured shell
    If Not OK Then OK = UI_ResetExcelUIToSnapshot_WithResult(FailureCount, FailureList)
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Dim OK As Boolean
    Dim FailureCount As Long
    Dim FailureList As Variant

    'Ask about unsaved changes here, so Excel's own prompt cannot cancel the close
    If Not Me.Saved Then
        Select Case MsgBox("Save changes to " & Me.Name & "?", vbYesNoCancel + vbQuestion)
            Case vbYes
                'A cancelled save, or Save As, leaves the workbook unsaved
                Me.Save
                If Not Me.Saved Then
                    Cancel = True
                    Exit Sub
                End If
            Case vbNo
                Me.Saved = True
            Case Else
                Cancel = True
                Exit Sub
        End Select
    End If

    'Give the shell back, the Ribbon too if another window is active,
    'then release the retained window references
    OK = UI_ResetExcelUIToSnapshot_WithResult( _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            RibbonPolicy:=UI_RibbonActivateCapturedWindow)
    If Not OK Then Debug.Print "Restore reported " & CStr(FailureCount) & " failure(s)."
    UI_ClearExcelUIStateSnapshot
End Sub
```

- **Scope.** `UI_TargetActiveWorkbookWindows` keeps the headings, sheet tabs and gridlines of other workbooks as they are. The Ribbon and the title bar belong to the active window. The status bar, formula bar and scroll bars are Excel-wide whatever the scope, so hiding them affects every workbook while this one is open.
- **Restore.** The snapshot holds every window that was open at capture, and restore writes each of them back. A change you make to another of those workbooks while this one is open is undone when it closes.
- **Close.** The workbook handles its own save prompt, so the restore runs only when the close goes ahead; a save that is cancelled, by your `Workbook_BeforeSave` or in the Save As dialog, cancels the close too. Another handler or add-in that sets `Cancel` after this one would still leave the workbook open, with the shell restored and the snapshot cleared.
- **Ribbon.** `UI_RibbonActivateCapturedWindow` restores the Ribbon even when the workbook is closed from another window, for example when Excel quits. It runs your window activation events twice; pass the default policy if that is a problem ([Restoring the Ribbon from another window](#restoring-the-ribbon-from-another-window)).

> [!IMPORTANT]
> Clearing on close releases the retained window references. Without it, a long-running session holds them until the project resets.

---

<a id="9-emergency-recovery-macro"></a>

## 🆘 9. Emergency recovery macro

Keep this reachable from the Quick Access Toolbar during development.

```vb
Public Sub RestoreExcelUI()
    UI_ShowExcelUI
End Sub
```

Needs no snapshot, so it also works after a VBA project reset, when the snapshot is gone. It is best effort: an element that does not come back is logged in the Immediate Window instead of being reported as shown.

---

<a id="10-demo-quick-start"></a>

## ▶️ 10. Demo quick start

```vb
Demo_CreateDemoSheet
```

Then, on the generated `DEMO_UI` sheet:

1. Check the elements to affect, and choose a **Target scope**
2. **HIDE SELECTED UI** or **SHOW SELECTED UI**, or a complete view: **KIOSK**, **ANALYST** or **MINIMAL**
3. Read the **NOW** column for the current state, and **LAST RESULT** for the outcome
4. **CAPTURE STATE** / **RESTORE STATE** / **CLEAR SNAPSHOT** for the snapshot workflow, with the **Ribbon restore** choice

See [Demo and release assets](../README.md#demo-and-release-assets).

---

<a id="11-working-with-more-than-one-window"></a>

## 🪟 11. Working with more than one window

Under the Single Document Interface, the Ribbon and the title bar act on the **active** window. Applying a shell to several windows means visiting each.

```vb
Public Sub ApplyKioskShellToAllWindows()
    Dim Original As Window
    Dim W As Window

    Set Original = ActiveWindow

    'Window-level elements reach every window in one call
    UI_SetExcelUI _
        Headings:=UI_Hide, _
        WorkbookTabs:=UI_Hide, _
        Gridlines:=UI_Hide, _
        TargetScope:=UI_TargetAllExcelWindows

    'The Ribbon and title bar do not, so visit each visible window
    For Each W In Application.Windows
        If W.Visible Then
            W.Activate
            UI_SetExcelUI Ribbon:=UI_Hide, TitleBar:=UI_Hide
        End If
    Next W

    Original.Activate
End Sub
```

> [!IMPORTANT]
> Restore with the **captured window active** if the Ribbon matters to you. Snapshot restoration returns the title bar to its captured window. The Ribbon has no window argument: restore writes it only while the captured window is active, and otherwise reports a `Ribbon` failure and writes nothing. You can opt in to restoring it from any window, as the next example shows.

### Restoring the Ribbon from another window

```vb
Public Sub RestoreFromAnyWindow()
    Dim OK As Boolean
    Dim FailureCount As Long
    Dim FailureList As Variant

    'Activates the captured window for the Ribbon write, then returns focus
    OK = UI_ResetExcelUIToSnapshot_WithResult( _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            RibbonPolicy:=UI_RibbonActivateCapturedWindow)

    If Not OK Then Debug.Print "Restore reported " & CStr(FailureCount) & " failure(s)."
End Sub
```

The activation fires `Workbook_WindowActivate` and `Workbook_WindowDeactivate` in your code twice: once for the captured window and once for the return. A failed step is reported as `RibbonActivate`, `Ribbon` or `RibbonFocus` ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)). Pass `UI_RibbonLeaveUnchanged` instead to restore everything except the Ribbon. See [Snapshot lifecycle and identity](../README.md#snapshot-lifecycle-and-identity).

---

<a id="12-verifying-a-restore-actually-worked"></a>

## 🔁 12. Verifying a restore actually worked

Fire-and-forget calls log to the Immediate Window. When the outcome matters, take the failures as data:

```vb
Public Sub RestoreAndReport()
    Dim OK As Boolean
    Dim FailureCount As Long
    Dim FailureList As Variant
    Dim i As Long

    OK = UI_ResetExcelUIToSnapshot_WithResult( _
            FailureCount:=FailureCount, _
            FailureList:=FailureList)

    If OK Then Exit Sub

    'FailureCount is authoritative; the list is best effort and may be shorter
    Debug.Print "Restore reported " & CStr(FailureCount) & " failure(s)."

    If IsArray(FailureList) Then
        For i = LBound(FailureList) To UBound(FailureList)
            Debug.Print "  " & FailureList(i)
        Next i
    End If
End Sub
```

A `TitleBar` entry saying the captured window is no longer open is **expected** when that window has been closed — the component refuses to write the captured frame to a different window rather than doing it silently. Expect the same refusal when the captured `Window` reports a different handle (`captured title-bar Window/hWnd identity no longer matches`), and a `Ribbon` entry when the captured Ribbon window is closed or, under the default policy, not active.
