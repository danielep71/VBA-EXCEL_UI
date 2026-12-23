Attribute VB_Name = "M_DEMO_TESTS"

Option Explicit

'
'==============================================================================
' MODULE: M_DEMO_TESTS
'==============================================================================
' PURPOSE
'   Smoke test of the demo sheet, and the entry points tools\Check-EXCEL_UI.ps1
'   and tools\Build-EXCEL_UI-Demo.ps1 run through Application.Run.
'
' WHY THIS EXISTS
'   The demo actions must keep driving the public API as the sheet promises:
'   SHOW and HIDE change only the checked elements, and no action but SELECT
'   ALL and CLEAR ALL rewrites the selection. A script cannot read the
'   Immediate window, so the entry points also return their verdict as text.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Demo_Test_RunSelectorChecks drives the demo actions on DEMO_UI and
'     checks the elements they change, the selection they keep and the
'     result they render (Z01-Z05)
'   - Demo_Test_RunLogged runs one demo macro and returns a one-line verdict;
'     Demo_Test_TitleBarState returns the title-bar state as text
'   - DEMO_CT_Print sends every line to the Immediate window and, while
'     Demo_Test_RunLogged runs, to its log file
'
' ERROR POLICY
'   - Demo_Test_RunSelectorChecks raises vbObjectError + 2199 after cleanup
'     when any check failed, and re-raises an error that stopped the run
'   - A scenario records an unexpected error as a failed check and does not
'     raise
'   - Demo_Test_RunLogged and Demo_Test_TitleBarState return text instead of
'     raising
'   - The log sink never raises; a failed write ends writing and is reported in
'     the verdict
'
' DEPENDENCIES
'   - M_DEMO_BUILDER: DEMO_CB_TryGetState and DEMO_CB_TrySetState
'   - M_EXCEL_UI_DEMO: Demo_CreateDemoSheet, Demo_ClearAllUI,
'     Demo_HideSelectedUI and Demo_ShowSelectedUI, which Demo_Test_RunLogged
'     runs on request, and the actions Demo_Test_RunSelectorChecks drives
'   - M_EXCEL_UI: UI_SetExcelUI_WithResult, UI_ClearExcelUIStateSnapshot and
'     UI_RuntimeTryGetRibbonVisible
'   - M_EXCEL_UI_TITLEBAR: UI_TryGetTitleBarVisible
'   - VBA file statements (Open, Put, Close) for the log sink
'
' NOTES
'   Needs a real Excel host; no static check replaces a run
'
' PUBLIC SURFACE
'   - Demo_Test_RunSelectorChecks
'   - Demo_Test_RunLogged and Demo_Test_TitleBarState, which the scripts call
'     through Application.Run
'
' LOG SINK
'   Every line this module prints goes through DEMO_CT_Print. While
'   Demo_Test_RunLogged runs a macro, the line is also appended to its log
'   file as UTF-8. A failed write never raises: it ends writing and is
'   reported in the verdict Demo_Test_RunLogged returns.
'
' SAFETY
'   - Demo_Test_RunSelectorChecks works on DEMO_UI in this workbook and adds
'     one temporary workbook that it closes without saving. It changes the
'     Excel UI and the snapshot, and writes back the elements, the selection
'     and the options it found; the snapshot is left cleared
'   - Demo_Test_RunLogged runs the demo macro it is given in this workbook:
'     Demo_CreateDemoSheet rebuilds DEMO_UI, and the HIDE and SHOW actions
'     change the Excel UI. It appends to the log file it is given
'
' AUTHOR
'   Daniele Penza
'
' VERSION
'   1.2.0
'
' HISTORY
'   2026-12-23 - Replaces M_DEMO_CLEANUP_TESTS: keeps the selector checks and
'                the scripted entry points; the sheet-reset, fast-mode,
'                check-box and page-break scenarios S01-S49 are removed with
'                the code they tested (#330).
'
' UPDATED
'   2026-12-23
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Demo sheet cells and choices the selector checks use; mirror M_EXCEL_UI_DEMO
    Private Const SEL_SHEET_NAME        As String = "DEMO_UI"
    Private Const SEL_SCOPE_CELL        As String = "H18"
    Private Const SEL_POLICY_CELL       As String = "H19"
    Private Const SEL_SCOPE_ALL         As String = "All windows"
    Private Const SEL_POLICY_DEFAULT    As String = "Refuse inactive window"
    Private Const SEL_ELEMENTS          As Long = 8

    'Raised by the runner when any check failed
    Private Const ERR_RUN_FAILED    As Long = vbObjectError + 2199

    'Raised inside Demo_Test_RunLogged for a macro it does not run
    Private Const ERR_UNKNOWN_MACRO As Long = vbObjectError + 2200

'------------------------------------------------------------------------------
' PRIVATE MODULE STATE
'------------------------------------------------------------------------------
    Private mChecks             As Long 'Checks evaluated in this run
    Private mFailures           As Long 'Checks failed in this run
    Private mScenarios          As Long 'Scenarios started in this run
    Private mScenarioFailures   As Long 'Scenarios with at least one failure

    Private mLogSinkPath    As String   'Log file of Demo_Test_RunLogged; empty = no sink
    Private mLogSinkFailure As String   'First failed write to it; empty = none


Public Sub Demo_Test_RunSelectorChecks()

'
'------------------------------------------------------------------------------
'                         RUN THE DEMO SELECTOR CHECKS
'------------------------------------------------------------------------------
' PURPOSE
'   Drive the demo actions of M_EXCEL_UI_DEMO on the demo sheet and check what
'   they change, what they leave alone and what they render (#22)
'
' WHY THIS EXISTS
'   The check boxes are only the selection for the next action. These checks
'   prove that SHOW and HIDE touch only the checked elements, that no action
'   but SELECT ALL and CLEAR ALL rewrites the selection, and that a failure is
'   rendered instead of looking like a success
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Builds the demo sheet when it is missing, and activates it
'   - Records the state of the eight elements, the selection and the two
'     option cells, and sets the options to their defaults
'   - Z01: one-hot SHOW. For each element, from all eight hidden, only that
'     element checked, SHOW makes only that element visible
'   - Z02: one-hot HIDE. The same from all eight visible
'   - Z03: a mixed selection of an active-window, an application-level and a
'     window-level element
'   - Z04: REFRESH STATE, CAPTURE, a preset view, RESTORE, CLEAR SNAPSHOT,
'     RESTORE without a snapshot and SHOW ALL UI each leave the selection as
'     it was, and each renders the expected outcome
'   - Z05: a restore whose captured workbook has closed renders the failure
'     and names that workbook
'   - Writes back the recorded state, selection and options, and clears the
'     snapshot, on every exit. The scenarios apply their baselines to every
'     window, so the Headings, Workbook Tabs and Gridlines of each window open
'     on entry are recorded and written back to that window
'   - Prints one line per scenario and a DEMO SELECTOR CHECKS summary
'
' ERROR POLICY
'   Raises vbObjectError + 2199 after cleanup when any check failed, and
'   re-raises an error that stopped the run itself
'
' DEPENDENCIES
'   - M_EXCEL_UI_DEMO: Demo_CreateDemoSheet and the demo actions, and
'     Demo_LastResultText
'   - M_EXCEL_UI: UI_SetExcelUI_WithResult, UI_ClearExcelUIStateSnapshot
'   - M_DEMO_BUILDER: DEMO_CB_TryGetState, DEMO_CB_TrySetState
'   - DEMO_CT_SelectorOneHot, DEMO_CT_SelectorMixed, DEMO_CT_SelectorKept,
'     DEMO_CT_SelectorClosedWindow, DEMO_CT_ReadStates, DEMO_CT_ReadSelection,
'     DEMO_CT_ApplyStates, DEMO_CT_WriteSelection, DEMO_CT_RecordWindows and
'     DEMO_CT_RestoreWindows
'
' NOTES
'   Needs a real Excel host and the demo workbook, where tools\Check-EXCEL_UI.ps1
'   runs it. It hides and shows the Ribbon and the title bar, and it replaces
'   and then clears the EXCEL_UI snapshot. It is not part of release
'   certification
'
' CALLED FROM
'   - Demo_Test_RunLogged
'   - Invoked directly, from the Immediate window or the Macros dialog
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Demo_Test_RunSelectorChecks"

    Dim WS                  As Worksheet    'Demo sheet
    Dim EntryStates         As String       'Element states on entry, as V/H/?
    Dim EntrySelection      As String       'Selection on entry, as 1/0/?
    Dim EntryScope          As Variant      'Target scope cell on entry
    Dim EntryPolicy         As Variant      'Ribbon policy cell on entry
    Dim EntryWindows        As Collection   'Window-level settings of every window on entry
    Dim EntryRecorded       As Boolean      'The entry values above are valid
    Dim Summary             As String       'Summary line
    Dim RaisedNumber        As Long         'Error that stopped the run
    Dim RaisedSource        As String       'Source of that error
    Dim RaisedDescription   As String       'Text of that error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start from zero counters
        mChecks = 0
        mFailures = 0
        mScenarios = 0
        mScenarioFailures = 0

        On Error GoTo ErrorHandler

        DEMO_CT_Print PROC_NAME & ": START " & Format$(Now, "yyyy-mm-dd hh:nn:ss")

'------------------------------------------------------------------------------
' ARRANGE THE DEMO SHEET
'------------------------------------------------------------------------------
    'Build the sheet when it is missing, then make it the active sheet
        ThisWorkbook.Activate

        If Not DEMO_CT_SheetExists(ThisWorkbook, SEL_SHEET_NAME) Then
            Demo_CreateDemoSheet
        End If

        Set WS = ThisWorkbook.Worksheets(SEL_SHEET_NAME)
        WS.Activate

    'Record what the run changes, then set the default options
        EntryStates = DEMO_CT_ReadStates()
        EntrySelection = DEMO_CT_ReadSelection(WS)
        EntryScope = WS.Range(SEL_SCOPE_CELL).Value
        EntryPolicy = WS.Range(SEL_POLICY_CELL).Value
        Set EntryWindows = DEMO_CT_RecordWindows()
        EntryRecorded = True

        WS.Range(SEL_SCOPE_CELL).Value = SEL_SCOPE_ALL
        WS.Range(SEL_POLICY_CELL).Value = SEL_POLICY_DEFAULT

'------------------------------------------------------------------------------
' RUN SCENARIOS
'------------------------------------------------------------------------------
        DEMO_CT_SelectorOneHot WS, "Z01_OneHotShow", True
        DEMO_CT_SelectorOneHot WS, "Z02_OneHotHide", False
        DEMO_CT_SelectorMixed WS, "Z03_MixedSelection"
        DEMO_CT_SelectorKept WS, "Z04_SelectionKept"
        DEMO_CT_SelectorClosedWindow WS, "Z05_ClosedWindowRendered"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Write back what the run changed; the snapshot is released
        On Error Resume Next
        UI_ClearExcelUIStateSnapshot

        If EntryRecorded Then
            ThisWorkbook.Activate
            WS.Activate
            DEMO_CT_ApplyStates EntryStates
            DEMO_CT_RestoreWindows EntryWindows
            DEMO_CT_WriteSelection WS, EntrySelection
            WS.Range(SEL_SCOPE_CELL).Value = EntryScope
            WS.Range(SEL_POLICY_CELL).Value = EntryPolicy
        End If

        Set WS = Nothing
        Set EntryWindows = Nothing
        On Error GoTo 0

    'Print the summary line
        If RaisedNumber = 0 And mFailures = 0 Then
            Summary = "DEMO SELECTOR CHECKS: PASS"
        Else
            Summary = "DEMO SELECTOR CHECKS: FAIL"
        End If
        Summary = Summary & " | scenarios " & CStr(mScenarios) & _
                  ", failed " & CStr(mScenarioFailures) & _
                  " | checks " & CStr(mChecks) & _
                  ", failed " & CStr(mFailures)
        If RaisedNumber <> 0 Then
            Summary = Summary & " | run stopped: " & CStr(RaisedNumber) & _
                      " | " & RaisedSource & " | " & RaisedDescription
        End If
        DEMO_CT_Print Summary

    'Report a failed run to the caller; the handler is already disabled
        If RaisedNumber <> 0 Then
            Err.Raise RaisedNumber, RaisedSource, RaisedDescription
        End If
        If mFailures <> 0 Then
            Err.Raise ERR_RUN_FAILED, PROC_NAME, _
                      CStr(mFailures) & " of " & CStr(mChecks) & " selector checks failed"
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture before the cleanup touches Err
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Resume SafeExit

End Sub

Public Function Demo_Test_RunLogged( _
    ByVal MacroName As String, _
    ByVal LogPath As String) _
    As String
'
'------------------------------------------------------------------------------
'                       RUN A DEMO MACRO WITH A LOG SINK
'------------------------------------------------------------------------------
' PURPOSE
'   Runs one demo macro with the log sink set and returns its verdict as one
'   line instead of raising.
'
' WHY THIS EXISTS
'   tools\Check-EXCEL_UI.ps1 drives the demo through Application.Run. A
'   script cannot read the Immediate window, and a macro that raises into
'   Application.Run stops Excel on a run-time error message that someone must
'   dismiss. Through this function every line this module prints also
'   reaches LogPath, and the outcome comes back as a value.
'
' INPUTS
'   MacroName
'     Demo_Test_RunSelectorChecks, or one of the demo actions the script drives: Demo_CreateDemoSheet,
'     Demo_ClearAllUI, Demo_HideSelectedUI and Demo_ShowSelectedUI
'
'   LogPath
'     The log file to append to. Empty runs the macro with no sink
'
' RETURNS
'   One line: "RESULT: PASS" when the macro returned,
'   "RESULT: FAIL | Error <n> | Source: <source> | <description>" when it
'   raised. When a line could not be written to LogPath,
'   " | LOG WRITE FAILED: <reason>" follows
'
' BEHAVIOR
'   - Prints a START line, runs the macro, then prints the verdict line, which
'     is also the last line of the log, and stops the sink
'   - What the macro itself prints is unchanged; only its error is caught
'
' ERROR POLICY
'   Does not raise; an unknown macro name gives a FAIL verdict. A log write
'   failure never changes the macro's PASS or FAIL
'
' DEPENDENCIES
'   - Demo_Test_RunSelectorChecks, Demo_CreateDemoSheet, Demo_ClearAllUI, Demo_HideSelectedUI and
'     Demo_ShowSelectedUI (M_EXCEL_UI_DEMO), selected by MacroName
'   - DEMO_CT_Print, and the module-level log sink mLogSinkPath and
'     mLogSinkFailure it feeds
'
' NOTES
'   Only this module prints through the sink. The demo actions report a
'   failure with Debug.Print in M_EXCEL_UI_DEMO, which stays in the
'   Immediate window
'
' HISTORY
'   2026-12-23 - No longer runs the removed cleanup checks, so no run is
'                INCOMPLETE (#330).
'   2026-12-17 - Runs Demo_Test_RunSelectorChecks (#22).
'   2026-11-16 - Added for the scripted Excel checks (#197).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Demo_Test_RunLogged"

    Dim Verdict             As String   'The verdict line
    Dim SinkFailure         As String   'First log write failure, if any
    Dim RaisedNumber        As Long     'Error the macro raised
    Dim RaisedSource        As String   'Source of that error
    Dim RaisedDescription   As String   'Text of that error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the sink; an earlier failure belongs to an earlier run
        mLogSinkPath = LogPath
        mLogSinkFailure = vbNullString

        DEMO_CT_Print PROC_NAME & ": START " & MacroName & " " & _
                      Format$(Now, "yyyy-mm-dd hh:nn:ss")

        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
        Select Case MacroName

            Case "Demo_CreateDemoSheet"
                Demo_CreateDemoSheet

            Case "Demo_ClearAllUI"
                Demo_ClearAllUI

            Case "Demo_HideSelectedUI"
                Demo_HideSelectedUI

            Case "Demo_ShowSelectedUI"
                Demo_ShowSelectedUI

            Case "Demo_Test_RunSelectorChecks"
                Demo_Test_RunSelectorChecks

            Case Else
                Err.Raise ERR_UNKNOWN_MACRO, PROC_NAME, "unknown macro: " & MacroName

        End Select

        Verdict = "RESULT: PASS"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Every path arrives here with the handler disabled or released
        On Error GoTo 0

    'One line, whatever line breaks the error text held
        Verdict = Replace(Replace(Replace(Verdict, vbCrLf, " / "), vbCr, " / "), _
                          vbLf, " / ")

        DEMO_CT_Print Verdict

    'Stop the sink; a failed write is reported, never raised
        SinkFailure = mLogSinkFailure
        mLogSinkPath = vbNullString
        mLogSinkFailure = vbNullString

        If Len(SinkFailure) > 0 Then
            Verdict = Verdict & " | LOG WRITE FAILED: " & _
                      Replace(Replace(SinkFailure, vbCr, " "), vbLf, " ")
        End If

        Demo_Test_RunLogged = Verdict

        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture before anything else touches Err
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

    'The verdict names the error
        Verdict = "RESULT: FAIL | Error " & CStr(RaisedNumber) & _
                  " | Source: " & RaisedSource & _
                  " | " & RaisedDescription

        Resume SafeExit

End Function

Public Function Demo_Test_TitleBarState() As String

'
'------------------------------------------------------------------------------
'                             READ TITLE BAR STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the title-bar state of the frame Excel reports as active:
'   VISIBLE or HIDDEN, read through UI_TryGetTitleBarVisible, or
'   "UNKNOWN | <reason>" when it cannot be read.
'
' WHY THIS EXISTS
'   tools\Check-EXCEL_UI.ps1 hides and shows the title bar through the
'   chkTitleBar selection and the HIDE and SHOW actions of the demo sheet,
'   then reads the state back. Application.Run returns a function's value but
'   not its ByRef arguments, so the read is wrapped here.
'
' INPUTS
'   None
'
' RETURNS
'   String:
'   - "VISIBLE" or "HIDDEN" when UI_TryGetTitleBarVisible succeeds
'   - "UNKNOWN | <reason>" when it returns False, with the reason it reports
'   - "UNKNOWN | error <number>: <description>" when an unexpected error occurs
'
' BEHAVIOR
'   - Calls UI_TryGetTitleBarVisible with a Boolean and a message variable
'   - Maps a True result to VISIBLE or HIDDEN from the Boolean, and a False
'     result to UNKNOWN plus the message
'   - Maps an unexpected error to UNKNOWN plus its number and description
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   UI_TryGetTitleBarVisible (M_EXCEL_UI_TITLEBAR)
'
' NOTES
'   None
'
' HISTORY
'   2026-11-16 - Added for the scripted Excel checks (#197).
'
' UPDATED
'   2026-11-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.Demo_Test_TitleBarState"

    Dim IsVisible           As Boolean  'Title-bar visibility read
    Dim FailMsg             As String   'Reason the read failed
    Dim RaisedNumber        As Long     'Unexpected error number
    Dim RaisedDescription   As String   'Unexpected error text

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' READ STATE
'------------------------------------------------------------------------------
        If UI_TryGetTitleBarVisible(IsVisible, FailMsg) Then
            If IsVisible Then
                Demo_Test_TitleBarState = "VISIBLE"
            Else
                Demo_Test_TitleBarState = "HIDDEN"
            End If
        Else
            Demo_Test_TitleBarState = "UNKNOWN | " & FailMsg
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        RaisedNumber = Err.Number
        RaisedDescription = Err.Description

        Demo_Test_TitleBarState = "UNKNOWN | error " & CStr(RaisedNumber) & _
                                  ": " & RaisedDescription

        Resume SafeExit

End Function

Private Sub DEMO_CT_SelectorOneHot( _
    ByVal WS As Worksheet, _
    ByVal Scenario As String, _
    ByVal ShowAction As Boolean)
'
'------------------------------------------------------------------------------
'                     CHECK ONE ELEMENT SELECTED AT A TIME
'------------------------------------------------------------------------------
' PURPOSE
'   For each of the eight elements, select only that one and check that SHOW
'   (or HIDE) changes that element only
'
' WHY THIS EXISTS
'   An unchecked element must receive UI_LeaveUnchanged (#22)
'
' INPUTS
'   WS
'     The demo sheet
'
'   Scenario
'     The scenario name printed on its result line
'
'   ShowAction
'     True to start from all hidden and run SHOW; False to start from all
'     visible and run HIDE
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - For each element: applies the opposite baseline to all eight, writes a
'     selection with only that element, runs the action, then checks the
'     eight states and that the selection is unchanged
'
' ERROR POLICY
'   - An unexpected error is a failed check; the scenario ends
'
' DEPENDENCIES
'   - DEMO_CT_ApplyStates, DEMO_CT_WriteSelection, DEMO_CT_ReadStates,
'     DEMO_CT_ReadSelection, DEMO_CT_CheckText
'   - Demo_ShowSelectedUI, Demo_HideSelectedUI
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_SelectorOneHot"

    Dim FailuresBefore  As Long     'Failures when the scenario started
    Dim ElementIndex    As Long     'Element selected in this pass
    Dim Baseline        As String   'All eight in the opposite state
    Dim Picked          As String   'Only this element selected
    Dim Expected        As String   'States expected after the action

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()
        On Error GoTo ErrorHandler

        If ShowAction Then
            Baseline = String$(SEL_ELEMENTS, "H")
        Else
            Baseline = String$(SEL_ELEMENTS, "V")
        End If

'------------------------------------------------------------------------------
' RUN EACH ELEMENT
'------------------------------------------------------------------------------
        For ElementIndex = 1 To SEL_ELEMENTS

        'Only this element is selected, and only it may change
            Picked = String$(SEL_ELEMENTS, "0")
            Mid$(Picked, ElementIndex, 1) = "1"
            Expected = Baseline
            Mid$(Expected, ElementIndex, 1) = IIf(ShowAction, "V", "H")

            DEMO_CT_ApplyStates Baseline
            DEMO_CT_WriteSelection WS, Picked

            If ShowAction Then
                Demo_ShowSelectedUI
            Else
                Demo_HideSelectedUI
            End If

            DEMO_CT_CheckText Scenario & ".States." & DEMO_CT_ElementName(ElementIndex), _
                              Expected, DEMO_CT_ReadStates()
            DEMO_CT_CheckText Scenario & ".Selection." & DEMO_CT_ElementName(ElementIndex), _
                              Picked, DEMO_CT_ReadSelection(WS)

        Next ElementIndex

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        DEMO_CT_EndScenario Scenario, FailuresBefore
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        DEMO_CT_Fail Scenario & ".Unexpected", DEMO_CT_ErrText(Err.Number, Err.Source, Err.Description)
        Resume SafeExit

End Sub

Private Sub DEMO_CT_SelectorMixed( _
    ByVal WS As Worksheet, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                           CHECK A MIXED SELECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Select the Ribbon, the Status Bar and the Gridlines, run SHOW from all
'   hidden, and check that exactly those three become visible
'
' INPUTS
'   WS
'     The demo sheet
'
'   Scenario
'     The scenario name printed on its result line
'
' RETURNS
'   Nothing
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_SelectorMixed"

    Dim FailuresBefore  As Long 'Failures when the scenario started

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
        DEMO_CT_ApplyStates "HHHHHHHH"
        DEMO_CT_WriteSelection WS, "11000010"
        Demo_ShowSelectedUI

        DEMO_CT_CheckText Scenario & ".States", "VVHHHHVH", DEMO_CT_ReadStates()
        DEMO_CT_CheckText Scenario & ".Selection", "11000010", DEMO_CT_ReadSelection(WS)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        DEMO_CT_EndScenario Scenario, FailuresBefore
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        DEMO_CT_Fail Scenario & ".Unexpected", DEMO_CT_ErrText(Err.Number, Err.Source, Err.Description)
        Resume SafeExit

End Sub

Private Sub DEMO_CT_SelectorKept( _
    ByVal WS As Worksheet, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'              CHECK THAT NO OTHER ACTION REWRITES THE SELECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Run every demo action that is not a selection action, check after each
'   one that the selection is unchanged and that the result area renders the
'   expected outcome
'
' WHY THIS EXISTS
'   Before #22 the sync, the restore and the sheet build rewrote the check
'   boxes from the current state, replacing the user's selection
'
' INPUTS
'   WS
'     The demo sheet
'
'   Scenario
'     The scenario name printed on its result line
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes the selection 10101010 and runs, in order: REFRESH STATE,
'     CAPTURE STATE, the ANALYST view, RESTORE STATE, CLEAR SNAPSHOT,
'     RESTORE STATE without a snapshot, and SHOW ALL UI
'   - After each, checks the selection and the start of the rendered result
'   - Checks the states the ANALYST view, the restore and SHOW ALL UI leave
'
' ERROR POLICY
'   - An unexpected error is a failed check; the scenario ends
'
' DEPENDENCIES
'   - The demo actions of M_EXCEL_UI_DEMO and Demo_LastResultText
'   - DEMO_CT_CheckKept, DEMO_CT_ApplyStates, DEMO_CT_WriteSelection,
'     DEMO_CT_ReadStates, DEMO_CT_CheckText
'
' NOTES
'   The capture is taken with every element visible, so the restore after
'   the ANALYST view must show the Ribbon again
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_SelectorKept"

    Const KEPT_PATTERN  As String = "10101010"

    Dim FailuresBefore  As Long 'Failures when the scenario started

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()
        On Error GoTo ErrorHandler

        DEMO_CT_ApplyStates "VVVVVVVV"
        DEMO_CT_WriteSelection WS, KEPT_PATTERN

'------------------------------------------------------------------------------
' RUN EACH ACTION
'------------------------------------------------------------------------------
        Demo_RefreshUIState
        DEMO_CT_CheckKept WS, Scenario & ".Refresh", KEPT_PATTERN, vbNullString

        Demo_CaptureUIState
        DEMO_CT_CheckKept WS, Scenario & ".Capture", KEPT_PATTERN, "OK:"

        Demo_PresetAnalyst
        DEMO_CT_CheckKept WS, Scenario & ".Analyst", KEPT_PATTERN, "OK:"
        DEMO_CT_CheckText Scenario & ".Analyst.States", "HVVVVVVV", DEMO_CT_ReadStates()

        Demo_ResetUIToCapturedState
        DEMO_CT_CheckKept WS, Scenario & ".Restore", KEPT_PATTERN, "OK:"
        DEMO_CT_CheckText Scenario & ".Restore.States", "VVVVVVVV", DEMO_CT_ReadStates()

        Demo_ClearSnapshot
        DEMO_CT_CheckKept WS, Scenario & ".Clear", KEPT_PATTERN, "The snapshot was released."

        Demo_ResetUIToCapturedState
        DEMO_CT_CheckKept WS, Scenario & ".RestoreNoSnapshot", KEPT_PATTERN, "FAILED: "
        DEMO_CT_Check InStr(1, Demo_LastResultText, "NoSnapshot", vbBinaryCompare) > 0, _
                      Scenario & ".RestoreNoSnapshot.Entry", "[" & Demo_LastResultText & "]"

        DEMO_CT_ApplyStates "HHHHHHHH"
        Demo_ShowAllUI
        DEMO_CT_CheckKept WS, Scenario & ".ShowAll", KEPT_PATTERN, "OK:"
        DEMO_CT_CheckText Scenario & ".ShowAll.States", "VVVVVVVV", DEMO_CT_ReadStates()

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        DEMO_CT_EndScenario Scenario, FailuresBefore
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        DEMO_CT_Fail Scenario & ".Unexpected", DEMO_CT_ErrText(Err.Number, Err.Source, Err.Description)
        Resume SafeExit

End Sub

Private Sub DEMO_CT_SelectorClosedWindow( _
    ByVal WS As Worksheet, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                   CHECK THAT A WINDOW FAILURE IS RENDERED
'------------------------------------------------------------------------------
' PURPOSE
'   Capture with a temporary workbook open, close it, restore, and check that
'   the result area reports the failure and names the closed workbook
'
' WHY THIS EXISTS
'   A partial restore must not look successful, and it must name the window
'   it could not restore (#22)
'
' INPUTS
'   WS
'     The demo sheet
'
'   Scenario
'     The scenario name printed on its result line
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds a workbook, captures, closes the workbook without saving, makes
'     the demo sheet active again and restores
'   - Checks that the result starts with FAILED and holds a WindowIdentity
'     entry with the workbook's name
'   - Clears the snapshot and closes the workbook on every exit
'
' ERROR POLICY
'   - An unexpected error is a failed check; the scenario ends
'
' DEPENDENCIES
'   - Demo_CaptureUIState, Demo_ResetUIToCapturedState, Demo_LastResultText
'   - UI_ClearExcelUIStateSnapshot
'   - DEMO_CT_Check
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_SelectorClosedWindow"

    Dim FailuresBefore  As Long     'Failures when the scenario started
    Dim TempWorkbook    As Workbook 'Workbook captured and then closed
    Dim TempName        As String   'Its name
    Dim ResultText      As String   'Text the restore rendered

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' CAPTURE, CLOSE, RESTORE
'------------------------------------------------------------------------------
        Set TempWorkbook = Workbooks.Add(xlWBATWorksheet)
        TempName = TempWorkbook.Name

        Demo_CaptureUIState

        TempWorkbook.Close SaveChanges:=False
        Set TempWorkbook = Nothing

        ThisWorkbook.Activate
        WS.Activate
        Demo_ResetUIToCapturedState

'------------------------------------------------------------------------------
' CHECK THE RENDERED FAILURE
'------------------------------------------------------------------------------
        ResultText = Demo_LastResultText

        DEMO_CT_Check InStr(1, ResultText, vbLf & "FAILED: ", vbBinaryCompare) > 0, _
                      Scenario & ".Failed", "[" & ResultText & "]"
        DEMO_CT_Check InStr(1, ResultText, "WindowIdentity [", vbBinaryCompare) > 0, _
                      Scenario & ".WindowIdentity", "[" & ResultText & "]"
        DEMO_CT_Check InStr(1, ResultText, TempName, vbBinaryCompare) > 0, _
                      Scenario & ".NamesWorkbook", "expected [" & TempName & "] in [" & ResultText & "]"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        On Error Resume Next
        UI_ClearExcelUIStateSnapshot
        If Not TempWorkbook Is Nothing Then
            TempWorkbook.Close SaveChanges:=False
        End If
        Set TempWorkbook = Nothing
        ThisWorkbook.Activate
        WS.Activate
        On Error GoTo 0

        DEMO_CT_EndScenario Scenario, FailuresBefore
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        DEMO_CT_Fail Scenario & ".Unexpected", DEMO_CT_ErrText(Err.Number, Err.Source, Err.Description)
        Resume SafeExit

End Sub

Private Sub DEMO_CT_CheckKept( _
    ByVal WS As Worksheet, _
    ByVal CheckName As String, _
    ByVal Pattern As String, _
    ByVal ResultStart As String)
'
'------------------------------------------------------------------------------
'                 CHECK THE SELECTION AND THE RENDERED RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Check that the selection still reads Pattern and, unless ResultStart is
'   empty, that the second line of the result area starts with ResultStart
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_CheckKept"

    Dim ResultText  As String   'Text of the result area

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        DEMO_CT_CheckText CheckName & ".Selection", Pattern, DEMO_CT_ReadSelection(WS)

        If Len(ResultStart) > 0 Then
            ResultText = Demo_LastResultText
            DEMO_CT_Check InStr(1, ResultText, vbLf & ResultStart, vbBinaryCompare) > 0, _
                          CheckName & ".Result", "expected a line starting [" & ResultStart & _
                          "] in [" & ResultText & "]"
        End If

End Sub

Private Function DEMO_CT_ReadStates() _
    As String
'
'------------------------------------------------------------------------------
'                        READ THE EIGHT ELEMENT STATES
'------------------------------------------------------------------------------
' PURPOSE
'   Read the eight managed elements independently of the demo, in the order
'   Ribbon, Status Bar, Scroll Bars, Formula Bar, Headings, Workbook Tabs,
'   Gridlines, Title Bar
'
' RETURNS
'   String
'     Eight characters: V visible, H hidden, ? unreadable
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_ReadStates"

    Dim ElementIndex    As Long     'Element being read
    Dim IsVisible       As Boolean  'Its visibility
    Dim States          As String   'Characters read so far

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        For ElementIndex = 1 To SEL_ELEMENTS
            If Not DEMO_CT_TryReadElement(ElementIndex, IsVisible) Then
                States = States & "?"
            ElseIf IsVisible Then
                States = States & "V"
            Else
                States = States & "H"
            End If
        Next ElementIndex

        DEMO_CT_ReadStates = States

End Function

Private Function DEMO_CT_TryReadElement( _
    ByVal ElementIndex As Long, _
    ByRef IsVisible As Boolean) _
    As Boolean
'
'------------------------------------------------------------------------------
'                            READ ONE ELEMENT STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Read one element through the production readers and Application, never
'   through the demo's own NOW column
'
' WHY THIS EXISTS
'   The checks must not trust the column the code under test writes
'
' INPUTS
'   ElementIndex
'     1 Ribbon, 2 Status Bar, 3 Scroll Bars, 4 Formula Bar, 5 Headings,
'     6 Workbook Tabs, 7 Gridlines, 8 Title Bar
'
'   IsVisible
'     Receives the element's visibility when the read succeeds
'
' RETURNS
'   Boolean
'     True when the element could be read
'
' BEHAVIOR
'   - The Ribbon and the title bar are read through the production readers
'   - The other six are read from Application and the active window
'
' ERROR POLICY
'   - Does not raise; a failed read returns False
'
' DEPENDENCIES
'   - UI_RuntimeTryGetRibbonVisible, UI_TryGetTitleBarVisible
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_TryReadElement"

    Dim FailMsg As String   'Reason a production read failed

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        DEMO_CT_TryReadElement = True

        Select Case ElementIndex
            Case 1
                DEMO_CT_TryReadElement = UI_RuntimeTryGetRibbonVisible(IsVisible, FailMsg)
            Case 2
                IsVisible = Application.DisplayStatusBar
            Case 3
                IsVisible = Application.DisplayScrollBars
            Case 4
                IsVisible = Application.DisplayFormulaBar
            Case 5
                IsVisible = ActiveWindow.DisplayHeadings
            Case 6
                IsVisible = ActiveWindow.DisplayWorkbookTabs
            Case 7
                IsVisible = ActiveWindow.DisplayGridlines
            Case 8
                DEMO_CT_TryReadElement = UI_TryGetTitleBarVisible(IsVisible, FailMsg)
            Case Else
                DEMO_CT_TryReadElement = False
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        DEMO_CT_TryReadElement = False

End Function

Private Sub DEMO_CT_ApplyStates( _
    ByVal States As String)
'
'------------------------------------------------------------------------------
'                          APPLY EIGHT ELEMENT STATES
'------------------------------------------------------------------------------
' PURPOSE
'   Apply a V/H string to the eight elements in every window through the
'   production API
'
' WHY THIS EXISTS
'   Each scenario starts from a known baseline that the demo did not set
'
' INPUTS
'   States
'     Eight characters in element order: V show, H hide, anything else
'     leaves the element unchanged
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - One UI_SetExcelUI_WithResult call on all Excel windows
'
' ERROR POLICY
'   - A failed apply is a failed check named Arrange.<States>; an error
'     raised by the call reaches the caller
'
' DEPENDENCIES
'   - UI_SetExcelUI_WithResult, DEMO_CT_StateRequest, DEMO_CT_Fail
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_ApplyStates"

    Dim FailureCount    As Long     'Failures the API reported
    Dim FailureList     As Variant  'Their list

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
        If Not UI_SetExcelUI_WithResult( _
            Ribbon:=DEMO_CT_StateRequest(States, 1), _
            StatusBar:=DEMO_CT_StateRequest(States, 2), _
            ScrollBars:=DEMO_CT_StateRequest(States, 3), _
            FormulaBar:=DEMO_CT_StateRequest(States, 4), _
            Headings:=DEMO_CT_StateRequest(States, 5), _
            WorkbookTabs:=DEMO_CT_StateRequest(States, 6), _
            Gridlines:=DEMO_CT_StateRequest(States, 7), _
            TitleBar:=DEMO_CT_StateRequest(States, 8), _
            FailureCount:=FailureCount, _
            FailureList:=FailureList) Then
            DEMO_CT_Fail "Arrange." & States, CStr(FailureCount) & " failure(s) applying the baseline"
        End If

End Sub

Private Function DEMO_CT_StateRequest( _
    ByVal States As String, _
    ByVal ElementIndex As Long) _
    As UIVisibility
'
'------------------------------------------------------------------------------
'                        TRANSLATE ONE STATE CHARACTER
'------------------------------------------------------------------------------
' PURPOSE
'   Turn the V/H/? character of one element into a UIVisibility request
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' TRANSLATE
'------------------------------------------------------------------------------
        Select Case Mid$(States, ElementIndex, 1)
            Case "V"
                DEMO_CT_StateRequest = UI_Show
            Case "H"
                DEMO_CT_StateRequest = UI_Hide
            Case Else
                DEMO_CT_StateRequest = UI_LeaveUnchanged
        End Select

End Function

Private Function DEMO_CT_RecordWindows() _
    As Collection
'
'------------------------------------------------------------------------------
'               RECORD THE WINDOW-LEVEL SETTINGS OF EACH WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Record Headings, Workbook Tabs and Gridlines of every Excel window, each
'   with its own Window object
'
' WHY THIS EXISTS
'   The selector scenarios apply their baselines to every window. Writing
'   back the demo window's values would overwrite the settings each other
'   window had
'
' INPUTS
'   None
'
' RETURNS
'   Collection
'     One Array(Window, Headings, WorkbookTabs, Gridlines) per window that
'     could be read
'
' BEHAVIOR
'   - Reads each window of Application.Windows; a window that cannot be read
'     is left out
'
' ERROR POLICY
'   - Does not raise
'
' DEPENDENCIES
'   - Excel object model: Application.Windows
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_RecordWindows"

    Dim Recorded    As Collection   'Settings read so far
    Dim W           As Window       'Window being read
    Dim Entry       As Variant      'Its settings

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error Resume Next
        Set Recorded = New Collection

'------------------------------------------------------------------------------
' READ EACH WINDOW
'------------------------------------------------------------------------------
        For Each W In Application.Windows
            Err.Clear
            Entry = Array(W, W.DisplayHeadings, W.DisplayWorkbookTabs, W.DisplayGridlines)
            If Err.Number = 0 Then
                Recorded.Add Entry
            End If
        Next W

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
        On Error GoTo 0
        Set DEMO_CT_RecordWindows = Recorded

End Function

Private Sub DEMO_CT_RestoreWindows( _
    ByVal Recorded As Collection)
'
'------------------------------------------------------------------------------
'             WRITE BACK THE WINDOW-LEVEL SETTINGS OF EACH WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Write the settings DEMO_CT_RecordWindows read back to each window that
'   is still open; a failed write is a failed check
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_RestoreWindows"

    Dim Entry   As Variant  'Settings of one window

'------------------------------------------------------------------------------
' WRITE EACH WINDOW
'------------------------------------------------------------------------------
        If Recorded Is Nothing Then Exit Sub

        On Error Resume Next
        For Each Entry In Recorded
            Err.Clear
            Entry(0).DisplayHeadings = Entry(1)
            Entry(0).DisplayWorkbookTabs = Entry(2)
            Entry(0).DisplayGridlines = Entry(3)
            If Err.Number <> 0 Then
                DEMO_CT_Fail "Cleanup.Windows", DEMO_CT_ErrText(Err.Number, Err.Source, Err.Description)
            End If
        Next Entry
        On Error GoTo 0

End Sub

Private Function DEMO_CT_ReadSelection( _
    ByVal WS As Worksheet) _
    As String
'
'------------------------------------------------------------------------------
'                              READ THE SELECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Read the eight check boxes of the demo sheet in element order
'
' RETURNS
'   String
'     Eight characters: 1 checked, 0 unchecked, ? unreadable
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_ReadSelection"

    Dim ElementIndex    As Long     'Check box being read
    Dim IsChecked       As Boolean  'Its state
    Dim FailMsg         As String   'Reason a read failed
    Dim Marks           As String   'Characters read so far

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        For ElementIndex = 1 To SEL_ELEMENTS
            If Not DEMO_CB_TryGetState(WS, DEMO_CT_ElementCheckBox(ElementIndex), IsChecked, FailMsg) Then
                Marks = Marks & "?"
            ElseIf IsChecked Then
                Marks = Marks & "1"
            Else
                Marks = Marks & "0"
            End If
        Next ElementIndex

        DEMO_CT_ReadSelection = Marks

End Function

Private Sub DEMO_CT_WriteSelection( _
    ByVal WS As Worksheet, _
    ByVal Marks As String)
'
'------------------------------------------------------------------------------
'                             WRITE THE SELECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Write a 1/0 string to the eight check boxes, as a user's clicks would;
'   a ? character leaves its check box unchanged
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_WriteSelection"

    Dim ElementIndex    As Long     'Check box being written
    Dim Mark            As String   'Its character
    Dim FailMsg         As String   'Reason a write failed

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
        For ElementIndex = 1 To SEL_ELEMENTS
            Mark = Mid$(Marks, ElementIndex, 1)
            If Mark = "1" Or Mark = "0" Then
                If Not DEMO_CB_TrySetState(WS, DEMO_CT_ElementCheckBox(ElementIndex), _
                                           Mark = "1", FailMsg) Then
                    DEMO_CT_Fail "Arrange.Selection", FailMsg
                End If
            End If
        Next ElementIndex

End Sub

Private Function DEMO_CT_ElementCheckBox( _
    ByVal ElementIndex As Long) _
    As String
'
'------------------------------------------------------------------------------
'                         NAME AN ELEMENT'S CHECK BOX
'------------------------------------------------------------------------------
' PURPOSE
'   Return the demo check-box name of an element, mirroring the CB_
'   constants of M_EXCEL_UI_DEMO
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' NAME
'------------------------------------------------------------------------------
        DEMO_CT_ElementCheckBox = CStr(Choose(ElementIndex, "chkRibbon", "chkStatusBar", _
            "chkScrollBars", "chkFormulaBar", "chkHeadings", "chkWorkbookTabs", _
            "chkGridlines", "chkTitleBar"))

End Function

Private Function DEMO_CT_ElementName( _
    ByVal ElementIndex As Long) _
    As String
'
'------------------------------------------------------------------------------
'                               NAME AN ELEMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Return the element name used in check names
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' NAME
'------------------------------------------------------------------------------
        DEMO_CT_ElementName = CStr(Choose(ElementIndex, "Ribbon", "StatusBar", _
            "ScrollBars", "FormulaBar", "Headings", "WorkbookTabs", _
            "Gridlines", "TitleBar"))

End Function

Private Function DEMO_CT_SheetExists( _
    ByVal WB As Workbook, _
    ByVal SheetName As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                            TEST FOR A SHEET NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when WB has a sheet of any type named SheetName.
'
' ERROR POLICY
'   Does not raise
'
' HISTORY
'   2026-11-14 - Added for #74.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_SheetExists"

    Dim Found   As Object   'Sheet with that name, if any

'------------------------------------------------------------------------------
' LOOK UP
'------------------------------------------------------------------------------
        On Error Resume Next
        Set Found = WB.Sheets(SheetName)
        Err.Clear
        On Error GoTo 0

        DEMO_CT_SheetExists = Not Found Is Nothing

End Function

Private Function DEMO_CT_ErrText( _
    ByVal Number As Long, _
    ByVal Source As String, _
    ByVal Description As String) _
    As String
'
'------------------------------------------------------------------------------
'                           FORMAT AN ERROR AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Formats an error as "number | source | description".
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

        DEMO_CT_ErrText = CStr(Number) & " | " & Source & " | " & Description

End Function

Private Function DEMO_CT_BeginScenario() As Long

'
'------------------------------------------------------------------------------
'                               START A SCENARIO
'------------------------------------------------------------------------------
' PURPOSE
'   Counts a scenario and returns the failure count at its start.
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

        mScenarios = mScenarios + 1
        DEMO_CT_BeginScenario = mFailures

End Function

Private Sub DEMO_CT_EndScenario( _
    ByVal Scenario As String, _
    ByVal FailuresBefore As Long)
'
'------------------------------------------------------------------------------
'                                END A SCENARIO
'------------------------------------------------------------------------------
' PURPOSE
'   Prints the scenario result line: FAIL when a check failed, otherwise
'   PASS.
'
' ERROR POLICY
'   Does not raise, so it is safe at SafeExit
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

        If mFailures <> FailuresBefore Then
            mScenarioFailures = mScenarioFailures + 1
            DEMO_CT_Print "  FAIL " & Scenario & " (" & CStr(mFailures - FailuresBefore) & " check(s) failed)"
        Else
            DEMO_CT_Print "  PASS " & Scenario
        End If

End Sub

Private Sub DEMO_CT_Check( _
    ByVal Condition As Boolean, _
    ByVal CheckName As String, _
    ByVal Detail As String)
'
'------------------------------------------------------------------------------
'                               RECORD ONE CHECK
'------------------------------------------------------------------------------
' PURPOSE
'   Records one check and prints its name and detail when it fails.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        mChecks = mChecks + 1

        If Not Condition Then
            DEMO_CT_Fail CheckName, Detail
        End If

End Sub

Private Sub DEMO_CT_Fail( _
    ByVal CheckName As String, _
    ByVal Detail As String)
'
'------------------------------------------------------------------------------
'                              RECORD ONE FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   Records and prints one failure.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        mFailures = mFailures + 1
        DEMO_CT_Print "    FAIL " & CheckName & ": " & Detail

End Sub

Private Sub DEMO_CT_Print(ByVal LineText As String)

'
'------------------------------------------------------------------------------
'                                PRINT ONE LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Prints one line to the Immediate window and appends it to the log sink
'   when Demo_Test_RunLogged has set one.
'
' ERROR POLICY
'   Does not raise
'
' NOTES
'   With no sink set, the Immediate window shows exactly what the
'   Debug.Print this replaces showed.
'
' HISTORY
'   2026-11-16 - Added for the scripted Excel checks (#197).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

        Debug.Print LineText
        DEMO_CT_LogSinkWrite LineText

End Sub

Private Sub DEMO_CT_LogSinkWrite(ByVal LineText As String)

'
'------------------------------------------------------------------------------
'                        APPEND A LINE TO THE LOG SINK
'------------------------------------------------------------------------------
' PURPOSE
'   Appends one line to the log sink as UTF-8, when a sink is set.
'
' WHY THIS EXISTS
'   tools\Check-EXCEL_UI.ps1 cannot read the Immediate window, so the lines
'   this module prints are also appended to a log file it can read (#197).
'
' INPUTS
'   LineText
'     The line to append, without line break
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Does nothing when no sink is set, or after a write to it failed
'   - Opens, appends to and closes the file for every line, so that nothing
'     stays open when a macro stops part-way
'
' ERROR POLICY
'   Does not raise. The first failure is kept for Demo_Test_RunLogged and
'   ends writing until its next run
'
' DEPENDENCIES
'   - DEMO_CT_LogSinkEncode
'   - VBA file statements FreeFile, Open, Put, LOF and Close
'   - mLogSinkPath and mLogSinkFailure
'
' NOTES
'   The file is opened in binary mode and each line is written at its end,
'   behind LOF.
'
' HISTORY
'   2026-11-16 - Added for the scripted Excel checks (#197).
'
' UPDATED
'   2026-11-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_LogSinkWrite"

    Dim LineBytes()     As Byte     'UTF-8 bytes of the line and CR LF
    Dim FileNumber      As Integer  'Free file handle
    Dim FileOpen        As Boolean  'TRUE while the file is open
    Dim FailNumber      As Long     'Captured write error number
    Dim FailDescription As String   'Captured write error text

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'With no sink, or after a failed write, there is nothing to do
        If Len(mLogSinkPath) = 0 Or Len(mLogSinkFailure) > 0 Then
            Exit Sub
        End If

        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' APPEND LINE
'------------------------------------------------------------------------------
        LineBytes = DEMO_CT_LogSinkEncode(LineText)

        FileNumber = FreeFile
        Open mLogSinkPath For Binary Access Write As #FileNumber
        FileOpen = True

        Put #FileNumber, LOF(FileNumber) + 1, LineBytes

        Close #FileNumber
        FileOpen = False

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Close a file that a failed write left open
        If FileOpen Then
            On Error Resume Next
            Close #FileNumber
            On Error GoTo 0
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture before anything else touches Err, and keep the failure
        FailNumber = Err.Number
        FailDescription = Err.Description

        mLogSinkFailure = "error " & CStr(FailNumber) & " writing " & _
                          mLogSinkPath & ": " & FailDescription

        Resume SafeExit

End Sub

Private Function DEMO_CT_LogSinkEncode(ByVal LineText As String) As Byte()

'
'------------------------------------------------------------------------------
'                            ENCODE A LINE AS UTF-8
'------------------------------------------------------------------------------
' PURPOSE
'   Returns one log line as UTF-8 bytes followed by CR LF.
'
' WHY THIS EXISTS
'   VBA file statements write text in the system code page, which cannot
'   carry every character that a localized Excel error text may hold. The
'   demo workbook does not hold the test harness, so this module has its own
'   copy of the encoder in M_EXCEL_UI_TEST_HARNESS.
'
' INPUTS
'   LineText
'     The line to encode, as UTF-16 text
'
' RETURNS
'   The UTF-8 bytes of LineText, then CR LF. A UTF-16 surrogate that is not
'   part of a pair is written as U+FFFD
'
' BEHAVIOR
'   - Sizes the result at three bytes per UTF-16 code unit plus two for CR LF
'   - Joins a UTF-16 surrogate pair into one scalar value and replaces an
'     unpaired surrogate with U+FFFD
'   - Writes one to four UTF-8 bytes per scalar value, then CR LF, and trims
'     the array to the bytes written
'
' ERROR POLICY
'   Raises only when memory runs out; DEMO_CT_LogSinkWrite keeps that as a
'   write failure
'
' DEPENDENCIES
'   VBA AscW, Mid$ and Len
'
' NOTES
'   None
'
' HISTORY
'   2026-11-16 - Added for the scripted Excel checks (#197).
'
' UPDATED
'   2026-11-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TESTS.DEMO_CT_LogSinkEncode"

    Dim Bytes()     As Byte 'Encoded line
    Dim TextLength  As Long 'UTF-16 code units in LineText
    Dim CharIdx     As Long 'Current code unit, 1-based
    Dim ByteIdx     As Long 'Next byte to write, 0-based
    Dim CodeUnit    As Long 'Current UTF-16 code unit
    Dim NextUnit    As Long 'Following UTF-16 code unit
    Dim CodePoint   As Long 'Scalar value being encoded

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Three bytes per code unit is the most UTF-8 needs; two more hold CR LF
        TextLength = Len(LineText)
        ReDim Bytes(0 To 3 * TextLength + 1)

        CharIdx = 1
        ByteIdx = 0

'------------------------------------------------------------------------------
' ENCODE
'------------------------------------------------------------------------------
        Do While CharIdx <= TextLength

            CodeUnit = AscW(Mid$(LineText, CharIdx, 1)) And &HFFFF&
            CodePoint = CodeUnit

        'Join a surrogate pair into one scalar; replace a lone surrogate
            If CodeUnit >= &HD800& And CodeUnit <= &HDFFF& Then
                CodePoint = &HFFFD&
                If CodeUnit <= &HDBFF& And CharIdx < TextLength Then
                    NextUnit = AscW(Mid$(LineText, CharIdx + 1, 1)) And &HFFFF&
                    If NextUnit >= &HDC00& And NextUnit <= &HDFFF& Then
                        CodePoint = &H10000 + (CodeUnit - &HD800&) * &H400& + _
                                    (NextUnit - &HDC00&)
                        CharIdx = CharIdx + 1
                    End If
                End If
            End If

        'Write one to four bytes
            If CodePoint < &H80& Then
                Bytes(ByteIdx) = CodePoint
                ByteIdx = ByteIdx + 1
            ElseIf CodePoint < &H800& Then
                Bytes(ByteIdx) = &HC0& Or (CodePoint \ &H40&)
                Bytes(ByteIdx + 1) = &H80& Or (CodePoint And &H3F&)
                ByteIdx = ByteIdx + 2
            ElseIf CodePoint < &H10000 Then
                Bytes(ByteIdx) = &HE0& Or (CodePoint \ &H1000&)
                Bytes(ByteIdx + 1) = &H80& Or ((CodePoint \ &H40&) And &H3F&)
                Bytes(ByteIdx + 2) = &H80& Or (CodePoint And &H3F&)
                ByteIdx = ByteIdx + 3
            Else
                Bytes(ByteIdx) = &HF0& Or (CodePoint \ &H40000)
                Bytes(ByteIdx + 1) = &H80& Or ((CodePoint \ &H1000&) And &H3F&)
                Bytes(ByteIdx + 2) = &H80& Or ((CodePoint \ &H40&) And &H3F&)
                Bytes(ByteIdx + 3) = &H80& Or (CodePoint And &H3F&)
                ByteIdx = ByteIdx + 4
            End If

            CharIdx = CharIdx + 1

        Loop

'------------------------------------------------------------------------------
' RETURN LINE
'------------------------------------------------------------------------------
        Bytes(ByteIdx) = 13
        Bytes(ByteIdx + 1) = 10

        ReDim Preserve Bytes(0 To ByteIdx + 1)

        DEMO_CT_LogSinkEncode = Bytes

End Function

Private Sub DEMO_CT_CheckText( _
    ByVal CheckName As String, _
    ByVal Expected As String, _
    ByVal Actual As String)
'
'------------------------------------------------------------------------------
'                        CHECK THAT TWO TEXTS ARE EQUAL
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that two strings are equal, case included.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_Check StrComp(Expected, Actual, vbBinaryCompare) = 0, CheckName, _
                      "expected [" & Expected & "] but read [" & Actual & "]"

End Sub
