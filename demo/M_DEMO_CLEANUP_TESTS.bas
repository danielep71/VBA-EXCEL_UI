Attribute VB_Name = "M_DEMO_CLEANUP_TESTS"

Option Explicit

'
'==============================================================================
' MODULE: M_DEMO_CLEANUP_TESTS
'==============================================================================
' PURPOSE
'   Bounded Excel harness for the single-pass cleanup of DEMO_Sheet_Reset and
'   DEMO_Sheet_BuildTemplate (#71), for the fast-mode Application-state
'   scope of M_DEMO_BUILDER (#70), for its Forms and ActiveX check-box
'   helpers (#73), for the layout validation and owned-sheet cleanup of
'   DEMO_Sheet_BuildTemplate (#74), and for the page-break handling of both
'   procedures (#187). Its page-break scenarios report a host that cannot lay
'   out a sheet as a skip, not as a failure (#199). It also holds the entry
'   points tools\Check-EXCEL_UI.ps1 runs through Application.Run (#197),
'   and the selector checks of the demo sheet (#22).
'
' WHY THIS EXISTS
'   The demo-cleanup source fixtures in tools/ check the shape of the cleanup
'   code, not what Excel does with it. This harness runs both procedures in
'   Excel through success, ordinary failure, unprotect failure and cleanup
'   failure, and reads back the protection Excel actually holds afterwards.
'   It also fails each fast-mode write in turn and reads back the
'   Application settings Excel holds afterwards, reads and writes real
'   Forms and ActiveX controls, and checks that an invalid template request
'   leaves an existing sheet and the sheet count as they were.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Demo_Test_RunCleanupChecks creates a temporary workbook and runs
'     scenarios S01 to S49 in order through DEMO_CT_ scenario procedures;
'     scenarios of one kind share a procedure and differ in its arguments
'   - A scenario arms the M_DEMO_BUILDER cleanup probe or fault seam it needs,
'     makes the calls under test and records its checks through DEMO_CT_Check
'   - DEMO_CT_Print sends every line to the Immediate window and, while
'     Demo_Test_RunLogged runs, to its log file
'   - A page-break scenario whose arrange step meets a page-layout error (1004)
'     stops there and is counted as skipped, with the error text in its SKIP
'     line; the summary line names every skipped scenario
'   - Demo_Test_RunSelectorChecks drives the demo actions on DEMO_UI and
'     checks the elements they change, the selection they keep and the
'     result they render (Z01-Z05)
'   - Demo_Test_RunLogged runs one demo macro and returns a one-line verdict;
'     Demo_Test_TitleBarState returns the title-bar state as text
'
' ERROR POLICY
'   - Demo_Test_RunCleanupChecks raises vbObjectError + 2199 after cleanup
'     when any check failed, vbObjectError + 2201 when none failed but a
'     scenario was skipped, and re-raises an error that stopped the run. A
'     skip is not a pass
'   - Demo_Test_RunSelectorChecks raises vbObjectError + 2199 after cleanup
'     when any check failed, and re-raises an error that stopped the run
'   - A scenario records an unexpected error as a failed check and does not
'     raise
'   - Demo_Test_RunLogged and Demo_Test_TitleBarState return text instead of
'     raising; a run with skips and no failure returns RESULT: INCOMPLETE
'   - The log sink never raises; a failed write ends writing and is reported in
'     the verdict
'
' DEPENDENCIES
'   - M_DEMO_BUILDER: DEMO_Sheet_Reset, DEMO_Sheet_BuildTemplate,
'     DEMO_FastMode_Begin, DEMO_FastMode_End, DEMO_FastMode_EndPreservingError,
'     DEMO_CB_TryGetState, DEMO_CB_TrySetState, the DEMO_InternalCleanupProbe*
'     seams and the tDEMOFastModeState type
'   - M_EXCEL_UI_DEMO: Demo_CreateDemoSheet, Demo_ClearAllUI,
'     Demo_HideSelectedUI and Demo_ShowSelectedUI, which Demo_Test_RunLogged
'     runs on request, and the actions Demo_Test_RunSelectorChecks drives
'   - M_EXCEL_UI: UI_SetExcelUI_WithResult, UI_ClearExcelUIStateSnapshot and
'     UI_RuntimeTryGetRibbonVisible
'   - M_EXCEL_UI_TITLEBAR: UI_TryGetTitleBarVisible
'   - Excel object model: Application settings, Workbooks, worksheet
'     protection, Shapes, OLEObjects and page breaks
'   - VBA file statements (Open, Put, Close) for the log sink
'
' NOTES
'   Needs a real Excel host; no static check replaces a run. The scenario
'   numbers S01-S49 in SCENARIOS are the order in which
'   Demo_Test_RunCleanupChecks calls the scenario procedures.
'
' PUBLIC SURFACE
'   - Demo_Test_RunCleanupChecks
'   - Demo_Test_RunSelectorChecks
'   - Demo_Test_RunLogged and Demo_Test_TitleBarState, which
'     tools\Check-EXCEL_UI.ps1 calls through Application.Run
'
' SCENARIOS
'   S01  Reset success, protection options set A, reprotected
'   S02  Reset success, protection options set B, reprotected
'   S03  Reset success with the default ReProtectAtEnd=False
'   S04  Reset ordinary error: WS_In is not a worksheet
'   S05  Reset ordinary error after its own unprotect
'   S06  Reset ordinary error on a sheet that was not protected
'   S07  Reset unprotect failure: wrong password
'   S08  Reset unprotect failure: missing password
'   S09  Reset reprotect failure without an operation error
'   S10  Reset reprotect failure after an operation error
'   S11  Reset EnableSelection restoration failure
'   S12  Reset operation, Protect and EnableSelection failures together
'   S13  BuildTemplate error inside its guarded body; created sheet removed
'        and the entry sheet active again
'   S14  BuildTemplate propagating a nested Reset failure
'   S15  Fast mode entered and left; INFO line with entry/fast/exit values
'   S16  Fast-mode entry fault at ScreenUpdating, rolled back
'   S17  Fast-mode entry fault at EnableEvents, rolled back
'   S18  Fast-mode entry fault at DisplayAlerts, rolled back
'   S19  Fast-mode entry fault at Calculation, rolled back
'   S20  Fast-mode entry fault at Cursor, rolled back
'   S21  Fast-mode restore fault at ScreenUpdating; the other four restored
'   S22  Fast-mode restore fault at EnableEvents; the other four restored
'   S23  Fast-mode restore fault at DisplayAlerts; the other four restored
'   S24  Fast-mode restore fault at Calculation; the other four restored
'   S25  Fast-mode restore fault at Cursor; the other four restored
'   S26  Fast-mode entry fault whose rollback also fails
'   S27  Caller cleanup keeps an operation error and adds a restore failure
'   S28  Caller cleanup raises a restore failure alone; second End is inert
'   S29  DisplayFormulaBar is not owned by fast mode
'   S30  BuildTemplate DisplayFormulaBar write failure
'   S31  Forms check box written and read, True and False
'   S32  ActiveX check box with its same-name shape, written and read
'   S33  Plain shape, Forms button, ActiveX button, missing and blank names
'   S34  Mixed Forms and Null ActiveX check boxes refused on read
'   S35  BuildTemplate blank ContentColumns; existing sheet untouched
'   S36  BuildTemplate three-part ContentColumns; existing sheet untouched
'   S37  BuildTemplate ContentColumns that are not column letters
'   S38  BuildTemplate ContentColumns beyond the grid; sheet untouched
'   S39  BuildTemplate HideRowsFrom 0; existing sheet untouched
'   S40  BuildTemplate HideRowsFrom beyond the last row; sheet untouched
'   S41  BuildTemplate invalid sheet name; no sheet created
'   S42  BuildTemplate rename failure of a new sheet; no stray sheet, and
'        the entry sheet active again
'   S43  BuildTemplate name held by a chart sheet; nothing created
'   S44  BuildTemplate valid rebuild of a populated sheet
'   S45  Reset removes a manual row break and a manual column break
'   S46  Reset leaves hidden page-break indicators unwritten
'   S47  Reset hides shown page-break indicators with one write
'   S48  BuildTemplate keeps a manual break and writes no page-break setting
'   S49  A page-layout error injected while S45 arranges is a skip; an error of
'        any other number is a failure
'
' EVIDENCE
'   Each reset and build scenario (S01-S14) checks the error that reaches
'   the caller (number, source and description), the M_DEMO_BUILDER cleanup
'   probe counters (handler entries, cleanup passes, Protect and
'   EnableSelection attempts), whether the reset body ran, and a readback of
'   the fifteen Protect options and EnableSelection. The fast-mode scenarios
'   check the entry and restoration writes reached and read back
'   ScreenUpdating, EnableEvents, DisplayAlerts, Calculation and Cursor. The
'   check-box scenarios check each result, value and message; the layout
'   scenarios check the error, the sheet count, the existing sheet and the
'   active sheet; the page-break scenarios check the page-break probe
'   counters and read back the breaks and their indicators. A failed check
'   prints the expected and actual values.
'
' LOG SINK
'   Every line this module prints goes through DEMO_CT_Print. While
'   Demo_Test_RunLogged runs a macro, the line is also appended to its log
'   file as UTF-8. With no sink set, the Immediate window shows exactly
'   what it showed before the sink existed. A failed write never raises: it
'   ends writing and is reported in the verdict Demo_Test_RunLogged returns.
'
' SAFETY
'   - Demo_Test_RunCleanupChecks works only in a temporary workbook it
'     creates and closes without saving; no existing workbook or sheet is
'     touched
'   - Demo_Test_RunSelectorChecks works on DEMO_UI in this workbook and adds
'     one temporary workbook that it closes without saving. It changes the
'     Excel UI and the snapshot, and writes back the elements, the selection
'     and the options it found; the snapshot is left cleared
'   - Demo_Test_RunLogged runs the demo macro it is given in this workbook:
'     Demo_CreateDemoSheet rebuilds DEMO_UI, and the HIDE and SHOW actions
'     change the Excel UI. It appends to the log file it is given
'   - Every scenario is a straight sequence of calls; nothing waits or retries
'   - The cleanup probe and its faults are disarmed after every call and on
'     every exit
'   - Never calls Unprotect without a password, so Excel never prompts
'   - Records ScreenUpdating, EnableEvents, DisplayAlerts, Calculation,
'     Cursor and DisplayFormulaBar before the first scenario and writes them
'     back on every exit. The fast-mode scenarios set a baseline first:
'     screen updating, events and alerts on, the session's calculation mode
'     (automatic when the session is manual) and the north-west arrow cursor.
'     Switching to automatic calculation recalculates open workbooks.
'
' LIMITATIONS
'   - Reprotection and EnableSelection failures, and an operation error after
'     a successful unprotect, are injected through the M_DEMO_BUILDER seams;
'     no worksheet condition produces them on demand
'   - Fast-mode and DisplayFormulaBar write failures are injected the same
'     way, by failing the value of the write; Excel's own setter never fails
'     here
'   - The wrong-password error number and text are Excel's; only that an error
'     arrived without a cleanup diagnostic is checked
'   - UserInterfaceOnly is read back in the same session only
'   - Not a watchdog: if Excel blocks inside a call, the harness blocks too
'   - S32-S34 create ActiveX controls in the temporary workbook. With ActiveX
'     controls disabled in the Trust Center that creation fails, and so do
'     those scenarios
'   - S45 and S48 set and read manual page breaks and S47 shows the
'     page-break indicators, which makes Excel lay those sheets out through
'     the default printer driver; on a slow or offline printer they wait for
'     it. The probe counts the page-break calls the demo code reaches; it
'     cannot see whether Excel queried the printer
'   - A driver that cannot lay a sheet out makes Excel raise error 1004 in that
'     arrange step. S45-S48 report only that error as a skip (#199); the
'     reset, the template and every other error stay failures. S49 injects the
'     error, so the skip path runs on a host whose printer lays sheets out
'
' AUTHOR
'   Daniele Penza
'
' VERSION
'   1.1.3
'
' HISTORY
'   2026-12-17 - Demo_Test_RunSelectorChecks, Z01-Z05 (#22).
'   2026-12-13 - The header matches the v1.1.3 behavior: scenarios of one
'                kind share a procedure, EVIDENCE lists the checks of each
'                kind, and SAFETY separates Demo_Test_RunCleanupChecks from
'                Demo_Test_RunLogged (#36).
'   2026-12-08 - S13 and S42 check that the sheet active before the failed
'                build is active again (#225).
'   2026-11-27 - A page-layout error while S45-S48 arrange is a skip,
'                counted apart from passes and failures; S49; RESULT:
'                INCOMPLETE (#199).
'   2026-11-16 - Log sink, Demo_Test_RunLogged and Demo_Test_TitleBarState
'                for the scripted Excel checks (#197).
'   2026-11-15 - Page-break scenarios S45-S48 (#187).
'   2026-11-14 - Layout scenarios S35-S44; S13 now injects its error and
'                checks the created sheet is removed (#74).
'   2026-11-14 - Check-box scenarios S31-S34 (#73).
'   2026-11-14 - Fast-mode and formula-bar scenarios S15-S30 (#70).
'   2026-11-06 - Added for #71.
'
' UPDATED
'   2026-12-17
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const PROTECT_PASSWORD  As String = "ct-71-pass"    'Password the harness protects with
    Private Const WRONG_PASSWORD    As String = "ct-71-wrong"   'Password that must be refused
    Private Const BODY_MARKER       As String = "ct-71 marker"  'A1 text cleared by the reset body

    'Fifteen Protect options in Worksheet.Protect order after Password:
    'DrawingObjects, Contents, Scenarios, UserInterfaceOnly, then the eleven
    'Allow* options. "1" means True. Set B is the complement of set A.
    Private Const OPTIONS_A As String = "010101010101010"
    Private Const OPTIONS_B As String = "101010101010101"
    Private Const OPTION_NAMES     As String = "DrawingObjects,Contents,Scenarios,UserInterfaceOnly," & _
        "AllowFormattingCells,AllowFormattingColumns,AllowFormattingRows,AllowInsertingColumns," & _
        "AllowInsertingRows,AllowInsertingHyperlinks,AllowDeletingColumns,AllowDeletingRows," & _
        "AllowSorting,AllowFiltering,AllowUsingPivotTables"
    Private Const OPTION_COUNT  As Long = 15

    'Cleanup probe sites; mirror M_DEMO_BUILDER
    Private Const PROBE_RESET_HANDLER   As Long = 1
    Private Const PROBE_RESET_CLEANUP   As Long = 2
    Private Const PROBE_RESET_PROTECT   As Long = 3
    Private Const PROBE_RESET_SELECTION As Long = 4
    Private Const PROBE_BUILD_HANDLER   As Long = 5
    Private Const PROBE_BUILD_CLEANUP   As Long = 6
    Private Const PROBE_PAGE_BREAKS     As Long = 9
    Private Const PROBE_DISPLAY_BREAKS  As Long = 10

    'One-shot cleanup fault bits; mirror M_DEMO_BUILDER
    Private Const FAULT_NONE        As Long = 0
    Private Const FAULT_BODY        As Long = 1
    Private Const FAULT_PROTECT     As Long = 2
    Private Const FAULT_SELECTION   As Long = 4

    'Injected faults; mirror M_DEMO_BUILDER
    Private Const ERR_BODY          As Long = vbObjectError + 2190
    Private Const SRC_BODY          As String = "M_DEMO_BUILDER.DEMO_Sheet_Reset.InjectedOperationFault"
    Private Const DESC_BODY         As String = "Injected operation fault after the protection steps."
    Private Const ERR_PROTECT       As Long = vbObjectError + 2191
    Private Const SRC_PROTECT       As String = "M_DEMO_BUILDER.DEMO_Sheet_Reset.InjectedProtectFault"
    Private Const DESC_PROTECT      As String = "Injected reprotection fault."
    Private Const ERR_SELECTION     As Long = vbObjectError + 2192
    Private Const SRC_SELECTION     As String = "M_DEMO_BUILDER.DEMO_Sheet_Reset.InjectedSelectionFault"
    Private Const DESC_SELECTION    As String = "Injected EnableSelection restoration fault."

    'Real validation errors of M_DEMO_BUILDER
    Private Const SRC_RESET             As String = "M_DEMO_BUILDER.DEMO_Sheet_Reset"
    Private Const ERR_NO_PASSWORD       As Long = vbObjectError + 2100
    Private Const DESC_NO_PASSWORD      As String = "Worksheet is protected and no password was supplied."
    Private Const ERR_NOT_WORKSHEET     As Long = vbObjectError + 2103
    Private Const DESC_NOT_WORKSHEET    As String = "WS_In must be a Worksheet when supplied."
    Private Const SRC_BUILD             As String = "M_DEMO_BUILDER.DEMO_Sheet_BuildTemplate"
    Private Const ERR_BLANK_CONTENT     As Long = vbObjectError + 2021
    Private Const DESC_BLANK_CONTENT    As String = "ContentColumns cannot be blank."

    'Fast-mode settings, probe sites and fault bits; mirror M_DEMO_BUILDER
    Private Const FM_SCREENUPDATING     As Long = 1
    Private Const FM_ENABLEEVENTS       As Long = 2
    Private Const FM_DISPLAYALERTS      As Long = 4
    Private Const FM_CALCULATION        As Long = 8
    Private Const FM_CURSOR             As Long = 16
    Private Const FM_ALL                As Long = 31
    Private Const PROBE_FM_ENTRY        As Long = 7
    Private Const PROBE_FM_RESTORE      As Long = 8
    Private Const FAULT_FORMULABAR      As Long = 8
    Private Const FAULT_FM_ENTRY_UNIT   As Long = 256
    Private Const FAULT_FM_RESTORE_UNIT As Long = 8192

    'Fast-mode and formula-bar errors; mirror M_DEMO_BUILDER
    Private Const ERR_FM_ENTRY      As Long = vbObjectError + 2193
    Private Const SRC_FM_ENTRY      As String = "M_DEMO_BUILDER.DEMO_FastMode.InjectedEntryFault"
    Private Const DESC_FM_ENTRY     As String = "Injected fast-mode entry fault: "
    Private Const ERR_FM_RESTORE    As Long = vbObjectError + 2194
    Private Const SRC_FM_RESTORE    As String = "M_DEMO_BUILDER.DEMO_FastMode.InjectedRestoreFault"
    Private Const DESC_FM_RESTORE   As String = "Injected fast-mode restore fault: "
    Private Const ERR_FM_END        As Long = vbObjectError + 2026
    Private Const SRC_FM_END        As String = "M_DEMO_BUILDER.DEMO_FastMode_End"
    Private Const DESC_FM_END       As String = "Fast-mode restore failed: "
    Private Const ROLLBACK_MARKER   As String = "Cleanup failure: Fast-mode rollback failed: "
    Private Const ERR_FORMULABAR    As Long = vbObjectError + 2195
    Private Const SRC_FORMULABAR    As String = "M_DEMO_BUILDER.DEMO_Sheet_BuildTemplate.InjectedFormulaBarFault"
    Private Const DESC_FORMULABAR   As String = "Injected DisplayFormulaBar fault."

    'The operation error a caller's handler holds in S27
    Private Const ERR_OPERATION     As Long = vbObjectError + 2198
    Private Const SRC_OPERATION     As String = "M_DEMO_CLEANUP_TESTS.SimulatedOperation"
    Private Const DESC_OPERATION    As String = "Simulated operation error."

    'Baseline cursor: neither xlDefault nor the fast-mode xlWait
    Private Const BASELINE_CURSOR   As Long = xlNorthwestArrow

    'A layout every template call accepts
    Private Const VALID_CONTENT     As String = "C:M"
    Private Const VALID_HIDE_ROWS   As Long = 200

    'Manual page-break positions inside the template's visible area
    Private Const BREAK_ROW     As Long = 20
    Private Const BREAK_COLUMN  As Long = 6

    'Page-layout errors while a scenario arranges its sheet (#199). Excel raises
    '1004 when the default printer driver cannot lay the sheet out
    Private Const ERR_PAGE_LAYOUT   As Long = 1004
    Private Const MSG_LAYOUT_SKIP   As String = "the default printer driver could not lay out the sheet"
    Private Const ERR_LAYOUT_OTHER  As Long = 5
    Private Const SRC_LAYOUT_FAULT  As String = "M_DEMO_CLEANUP_TESTS.InjectedLayoutFault"
    Private Const DESC_LAYOUT_FAULT As String = "Injected page-layout fault."

    'Layout and naming errors and seams; mirror M_DEMO_BUILDER
    Private Const BUILD_TITLE           As String = "CT Title"
    Private Const ERR_CONTENT_SHAPE     As Long = vbObjectError + 2022
    Private Const DESC_CONTENT_SHAPE    As String = "ContentColumns must resolve to one column or one contiguous column range."
    Private Const ERR_CONTENT_ROOM      As Long = vbObjectError + 2023
    Private Const DESC_CONTENT_ROOM     As String = "ContentColumns must leave room for a separator column and at least one hidden trailing column."
    Private Const ERR_HIDE_ROWS         As Long = vbObjectError + 2019
    Private Const DESC_HIDE_ROWS        As String = "HideRowsFrom must be between 1 and the worksheet last row."
    Private Const NAME_INVALID          As String = "Bad[Name"
    Private Const ERR_NAME_INVALID      As Long = vbObjectError + 2027
    Private Const DESC_NAME_INVALID     As String = "Worksheet name is not valid: it contains the character ["
    Private Const ERR_NAME_TAKEN        As Long = vbObjectError + 2028
    Private Const DESC_NAME_TAKEN       As String = "The name is already used by a sheet that is not a worksheet: "
    Private Const FAULT_SHEET_NAME      As Long = 16
    Private Const ERR_NAME_FAULT        As Long = vbObjectError + 2196
    Private Const SRC_NAME_FAULT        As String = "M_DEMO_BUILDER.DEMO_Sheet_GetOrCreate.InjectedNameFault"
    Private Const DESC_NAME_FAULT       As String = "Injected worksheet naming fault."

    'Check-box fixtures and diagnostics; the messages mirror M_DEMO_BUILDER
    Private Const CB_TARGET                 As String = "ctCheckBox"
    Private Const CB_MISSING                As String = "ctMissing"
    Private Const CB_FORMS_MIXED            As String = "ctFormsMixed"
    Private Const CB_ACTIVEX_MIXED          As String = "ctActiveXMixed"
    Private Const SHAPE_PLAIN               As String = "ctShape"
    Private Const BUTTON_FORMS              As String = "ctFormsButton"
    Private Const BUTTON_ACTIVEX            As String = "ctActiveXButton"
    Private Const PROGID_CHECKBOX           As String = "Forms.CheckBox.1"
    Private Const PROGID_BUTTON             As String = "Forms.CommandButton.1"
    Private Const MSG_NOT_CONTROL           As String = "shape exists but is not a Forms or ActiveX control"
    Private Const MSG_FORMS_NOT_CHECKBOX    As String = "Forms control exists but is not a CheckBox"
    Private Const MSG_ACTIVEX_NOT_CHECKBOX  As String = "ActiveX control exists but is not a CheckBox"
    Private Const MSG_NOT_FOUND             As String = "check box not found"
    Private Const MSG_BLANK_NAME            As String = "control name is blank"
    Private Const MSG_MIXED                 As String = "check box state is mixed: neither checked nor unchecked"
    Private Const ERR_ACTIVEX_SETUP         As Long = vbObjectError + 2197
    Private Const PROC_ACTIVEX_SETUP        As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_AddActiveX"

    'Cleanup diagnostic markers written by DEMO_Sheet_Reset
    Private Const CLEANUP_MARKER    As String = "Cleanup failure: "
    Private Const SELECTION_MARKER  As String = " | EnableSelection: "

    'Demo sheet cells and choices the selector checks use; mirror M_EXCEL_UI_DEMO
    Private Const SEL_SHEET_NAME        As String = "DEMO_UI"
    Private Const SEL_SCOPE_CELL        As String = "H18"
    Private Const SEL_POLICY_CELL       As String = "H19"
    Private Const SEL_SCOPE_ALL         As String = "All windows"
    Private Const SEL_POLICY_DEFAULT    As String = "Refuse inactive window"
    Private Const SEL_ELEMENTS          As Long = 8

    'Raised by the runner when any check failed
    Private Const ERR_RUN_FAILED    As Long = vbObjectError + 2199

    'Raised by the runner when no check failed but a scenario was skipped
    Private Const ERR_RUN_INCOMPLETE    As Long = vbObjectError + 2201

    'Raised inside Demo_Test_RunLogged for a macro it does not run
    Private Const ERR_UNKNOWN_MACRO As Long = vbObjectError + 2200

'------------------------------------------------------------------------------
' PRIVATE MODULE STATE
'------------------------------------------------------------------------------
    Private mChecks             As Long     'Checks evaluated in this run
    Private mFailures           As Long     'Checks failed in this run
    Private mScenarios          As Long     'Scenarios started in this run
    Private mScenarioFailures   As Long     'Scenarios with at least one failure
    Private mSkipped            As Long     'Scenarios skipped in this run
    Private mSkippedNames       As String   'Names of the skipped scenarios, comma separated
    Private mSkipReason         As String   'Why the running scenario is skipped; empty = not skipped
    Private mLastSkipReason     As String   'Reason of the scenario skipped last
    Private mLayoutFault        As Long     'Error the arrange helpers raise; 0 = none (S49 only)
    Private mPrintMuted         As Boolean  'DEMO_CT_Print writes nothing (S49 only)

    Private mSessionCaptured        As Boolean  'Session settings below are valid
    Private mSessionScreenUpdating  As Boolean  'Session Application.ScreenUpdating
    Private mSessionEnableEvents    As Boolean  'Session Application.EnableEvents
    Private mSessionDisplayAlerts   As Boolean  'Session Application.DisplayAlerts
    Private mSessionCalculation     As Long     'Session Application.Calculation
    Private mSessionCursor          As Long     'Session Application.Cursor
    Private mSessionFormulaBar      As Boolean  'Session Application.DisplayFormulaBar
    Private mBaselineCalculation    As Long     'Calculation of the fast-mode baseline

    Private mLogSinkPath    As String   'Log file of Demo_Test_RunLogged; empty = no sink
    Private mLogSinkFailure As String   'First failed write to it; empty = none


Public Sub Demo_Test_RunCleanupChecks()

'
'------------------------------------------------------------------------------
'                          RUN ALL CLEANUP SCENARIOS
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every #71 cleanup scenario, every #70 fast-mode scenario, every #73
'   check-box scenario, every #74 layout scenario and every #187 page-break
'   scenario in a temporary workbook and prints one line per scenario and a
'   PASS, INCOMPLETE or FAIL summary to the Immediate window.
'
' WHY THIS EXISTS
'   The source fixtures in tools/ check the shape of the cleanup code, not what
'   Excel does with it. This is the entry point that runs the scenarios in
'   Excel (#71, #70, #73, #74, #187).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Creates one temporary workbook; each scenario adds its own sheet to it
'   - A scenario that fails or raises unexpectedly is reported and the run
'     continues with the next one
'   - A scenario the host could not arrange is reported as skipped and counted
'     apart; the summary is INCOMPLETE when only skips kept it from PASS
'   - Disarms the cleanup probe, closes the temporary workbook without
'     saving and writes back the session's Application settings on every
'     exit; a failed write-back is a failed check
'
' ERROR POLICY
'   Raises vbObjectError + 2199 after cleanup when any check failed,
'   vbObjectError + 2201 when none failed but a scenario was skipped, and
'   re-raises an error that stopped the run itself, so a failed or incomplete
'   run cannot be mistaken for a passing one
'
' DEPENDENCIES
'   - M_DEMO_BUILDER (DEMO_Sheet_Reset, DEMO_Sheet_BuildTemplate, the
'     DEMO_FastMode_* scope, DEMO_CB_TryGetState, DEMO_CB_TrySetState and
'     the DEMO_InternalCleanupProbe* seams)
'
' NOTES
'   Needs a real Excel host. The Application settings the scenarios change are
'   recorded first and written back at SafeExit; the temporary workbook is
'   closed without saving.
'
' CALLED FROM
'   - Invoked directly, from the Immediate window or the Macros dialog
'
' HISTORY
'   2026-11-27 - S49; skipped scenarios counted apart; INCOMPLETE summary (#199).
'   2026-11-16 - Prints its START line through DEMO_CT_Print, which mirrors
'                it to the log of Demo_Test_RunLogged (#197).
'   2026-11-15 - S45-S48 (#187).
'   2026-11-14 - S35-S44 (#74).
'   2026-11-14 - S31-S34 (#73).
'   2026-11-14 - Session settings captured and written back; S15-S30 (#70).
'   2026-11-06
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Demo_Test_RunCleanupChecks"

    Dim WB                  As Workbook 'Temporary workbook
    Dim Summary             As String   'Summary line
    Dim RaisedNumber        As Long     'Error that stopped the run
    Dim RaisedSource        As String   'Source of that error
    Dim RaisedDescription   As String   'Text of that error
    Dim SessionFailures     As String   'Session settings not written back

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start from zero counters and a disarmed probe
        mChecks = 0
        mFailures = 0
        mScenarios = 0
        mScenarioFailures = 0
        mSkipped = 0
        mSkippedNames = vbNullString
        mSkipReason = vbNullString
        mLastSkipReason = vbNullString
        mLayoutFault = 0
        mPrintMuted = False

        On Error GoTo ErrorHandler

        DEMO_InternalCleanupProbeEnd

        DEMO_CT_Print PROC_NAME & ": START " & Format$(Now, "yyyy-mm-dd hh:nn:ss")

    'Record the Application settings the scenarios change
        DEMO_CT_CaptureSession

    'Create the only workbook the scenarios touch; it is the active workbook
        Set WB = Workbooks.Add(xlWBATWorksheet)

'------------------------------------------------------------------------------
' RUN SCENARIOS
'------------------------------------------------------------------------------
    'Success and readback
        DEMO_CT_ResetSuccess WB, "S01_SuccessA", OPTIONS_A, xlUnlockedCells
        DEMO_CT_ResetSuccess WB, "S02_SuccessB", OPTIONS_B, xlNoSelection
        DEMO_CT_ResetWithoutReprotect WB, "S03_NoReprotect"

    'Ordinary failure
        DEMO_CT_ResetNotWorksheet WB, "S04_NotWorksheet"
        DEMO_CT_ResetOperationFault WB, "S05_OperationFault"
        DEMO_CT_ResetOperationFaultUnprotected WB, "S06_OperationUnprot"

    'Unprotect failure
        DEMO_CT_ResetUnprotectFailure WB, "S07_WrongPassword", WRONG_PASSWORD
        DEMO_CT_ResetUnprotectFailure WB, "S08_MissingPassword", vbNullString

    'Cleanup failure
        DEMO_CT_ResetProtectFault WB, "S09_ProtectFault", False
        DEMO_CT_ResetProtectFault WB, "S10_ProtectAfterOp", True
        DEMO_CT_ResetSelectionFault WB, "S11_SelectionFault"
        DEMO_CT_ResetAllCleanupFaults WB, "S12_AllFaults"

    'BuildTemplate propagation
        DEMO_CT_BuildOrdinaryError WB, "S13_BuildError"
        DEMO_CT_BuildNestedResetError WB, "S14_BuildNested"

    'Fast-mode entry, restoration and ownership (#70)
        DEMO_CT_FastModeSuccess "S15_FastModeSuccess"
        DEMO_CT_FastModeEntryFault "S16_EntryScreenUpdating", FM_SCREENUPDATING, 1
        DEMO_CT_FastModeEntryFault "S17_EntryEnableEvents", FM_ENABLEEVENTS, 2
        DEMO_CT_FastModeEntryFault "S18_EntryDisplayAlerts", FM_DISPLAYALERTS, 3
        DEMO_CT_FastModeEntryFault "S19_EntryCalculation", FM_CALCULATION, 4
        DEMO_CT_FastModeEntryFault "S20_EntryCursor", FM_CURSOR, 5
        DEMO_CT_FastModeRestoreFault "S21_RestoreScreenUpdating", FM_SCREENUPDATING
        DEMO_CT_FastModeRestoreFault "S22_RestoreEnableEvents", FM_ENABLEEVENTS
        DEMO_CT_FastModeRestoreFault "S23_RestoreDisplayAlerts", FM_DISPLAYALERTS
        DEMO_CT_FastModeRestoreFault "S24_RestoreCalculation", FM_CALCULATION
        DEMO_CT_FastModeRestoreFault "S25_RestoreCursor", FM_CURSOR
        DEMO_CT_FastModeRollbackFault "S26_RollbackFault"
        DEMO_CT_FastModeCallerMerge "S27_CallerMerge"
        DEMO_CT_FastModeCleanupOnly "S28_CleanupOnly"

    'Formula-bar ownership and failure (#70)
        DEMO_CT_FormulaBarPolicy "S29_FormulaBarPolicy"
        DEMO_CT_FormulaBarFault WB, "S30_FormulaBarFault"

    'Forms and ActiveX check-box state (#73)
        DEMO_CT_CheckBoxForms WB, "S31_CheckBoxForms"
        DEMO_CT_CheckBoxActiveX WB, "S32_CheckBoxActiveX"
        DEMO_CT_CheckBoxRefusals WB, "S33_CheckBoxRefusals"
        DEMO_CT_CheckBoxMixed WB, "S34_CheckBoxMixed"

    'Template layout validated before any reset or creation (#74)
        DEMO_CT_BuildInvalidLayout WB, "S35_BlankContent", vbNullString, VALID_HIDE_ROWS, _
                                   ERR_BLANK_CONTENT, DESC_BLANK_CONTENT, False
        DEMO_CT_BuildInvalidLayout WB, "S36_ContentParts", "C:E:G", VALID_HIDE_ROWS, _
                                   ERR_CONTENT_SHAPE, DESC_CONTENT_SHAPE, False
        DEMO_CT_BuildInvalidLayout WB, "S37_ContentSyntax", "C1", VALID_HIDE_ROWS, _
                                   ERR_CONTENT_SHAPE, DESC_CONTENT_SHAPE, False
        DEMO_CT_BuildInvalidLayout WB, "S38_ContentBounds", "XFD", VALID_HIDE_ROWS, _
                                   ERR_CONTENT_ROOM, DESC_CONTENT_ROOM, True
        DEMO_CT_BuildInvalidLayout WB, "S39_HideRowsZero", VALID_CONTENT, 0, _
                                   ERR_HIDE_ROWS, DESC_HIDE_ROWS, False
        DEMO_CT_BuildInvalidLayout WB, "S40_HideRowsBeyond", VALID_CONTENT, WB.Worksheets(1).Rows.Count + 1, _
                                   ERR_HIDE_ROWS, DESC_HIDE_ROWS, True
        DEMO_CT_BuildInvalidName WB, "S41_InvalidName"
        DEMO_CT_BuildNameFault WB, "S42_NameFault"
        DEMO_CT_BuildChartCollision WB, "S43_ChartCollision"
        DEMO_CT_BuildValidRebuild WB, "S44_ValidRebuild"

    'Page breaks and their indicators without a needless printer query (#187)
        DEMO_CT_ResetManualBreaks WB, "S45_ResetManualBreaks"
        DEMO_CT_ResetBreakIndicators WB, "S46_BreaksHidden", False
        DEMO_CT_ResetBreakIndicators WB, "S47_BreaksShown", True
        DEMO_CT_BuildKeepsPageBreaks WB, "S48_BuildKeepsBreaks"

    'The skip path of S45-S48, run on any host through an injected error (#199)
        DEMO_CT_LayoutSkipPath WB, "S49_LayoutSkipPath"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Disarm the probe and discard the temporary workbook
        On Error Resume Next
        DEMO_InternalCleanupProbeEnd
        If Not WB Is Nothing Then
            WB.Close SaveChanges:=False
        End If
        Set WB = Nothing
        On Error GoTo 0

    'Write back the session's Application settings; a failure fails the run
        SessionFailures = DEMO_CT_RestoreSession()
        If Len(SessionFailures) > 0 Then
            DEMO_CT_Fail "Session.Restore", SessionFailures
        End If

    'Print the summary line
        If RaisedNumber = 0 And mFailures = 0 And mSkipped = 0 Then
            Summary = "DEMO CLEANUP CHECKS: PASS"
        ElseIf RaisedNumber = 0 And mFailures = 0 Then
            Summary = "DEMO CLEANUP CHECKS: INCOMPLETE"
        Else
            Summary = "DEMO CLEANUP CHECKS: FAIL"
        End If
        Summary = Summary & " | scenarios " & CStr(mScenarios) & _
                  ", failed " & CStr(mScenarioFailures) & _
                  ", skipped " & CStr(mSkipped) & _
                  " | checks " & CStr(mChecks) & _
                  ", failed " & CStr(mFailures)
        If mSkipped > 0 Then
            Summary = Summary & " | skipped " & mSkippedNames
        End If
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
            Err.Raise ERR_RUN_FAILED, PROC_NAME, Summary
        End If
        If mSkipped <> 0 Then
            Err.Raise ERR_RUN_INCOMPLETE, PROC_NAME, _
                "skipped " & CStr(mSkipped) & " of " & CStr(mScenarios) & _
                " scenarios: " & mSkippedNames
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error that stopped the run, then release and report once
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Resume SafeExit

End Sub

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
        mSkipped = 0
        mSkippedNames = vbNullString
        mSkipReason = vbNullString
        mPrintMuted = False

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
'     Demo_Test_RunCleanupChecks, Demo_Test_RunSelectorChecks, or one of
'     the demo actions the script drives: Demo_CreateDemoSheet,
'     Demo_ClearAllUI, Demo_HideSelectedUI and Demo_ShowSelectedUI
'
'   LogPath
'     The log file to append to. Empty runs the macro with no sink
'
' RETURNS
'   One line: "RESULT: PASS" when the macro returned,
'   "RESULT: INCOMPLETE | <skipped scenarios>" when Demo_Test_RunCleanupChecks
'   skipped scenarios and nothing failed, or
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
'   - Demo_Test_RunCleanupChecks, Demo_Test_RunSelectorChecks,
'     Demo_CreateDemoSheet, Demo_ClearAllUI, Demo_HideSelectedUI and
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
'   2026-12-17 - Runs Demo_Test_RunSelectorChecks (#22).
'   2026-11-27 - RESULT: INCOMPLETE for a run that only skipped (#199).
'   2026-11-16 - Added for the scripted Excel checks (#197).
'
' UPDATED
'   2026-12-17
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

            Case "Demo_Test_RunCleanupChecks"
                Demo_Test_RunCleanupChecks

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

    'A run that only skipped is incomplete, not failed; its description names the skips
        If RaisedNumber = ERR_RUN_INCOMPLETE Then
            Verdict = "RESULT: INCOMPLETE | " & RaisedDescription
        Else
            Verdict = "RESULT: FAIL | Error " & CStr(RaisedNumber) & _
                      " | Source: " & RaisedSource & _
                      " | " & RaisedDescription
        End If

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.Demo_Test_TitleBarState"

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

Private Sub DEMO_CT_ResetSuccess( _
    ByVal WB As Workbook, _
    ByVal Scenario As String, _
    ByVal Options As String, _
    ByVal SelectionPolicy As Long)
'
'------------------------------------------------------------------------------
'                      CHECK RESET SUCCESS WITH REPROTECT
'------------------------------------------------------------------------------
' PURPOSE
'   S01/S02: a protected sheet reset with the right password and
'   ReProtectAtEnd=True ends protected again with every entry option.
'
' WHY THIS EXISTS
'   Shows in Excel that DEMO_Sheet_Reset, given the right password and
'   ReProtectAtEnd=True, hands the sheet back with the protection it had, which
'   the source fixtures cannot show (#71). S01 and S02 use complementary option
'   sets, so every option is seen in both states.
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S01_SuccessA or S02_SuccessB); it names the sheet and
'     prefixes every check name
'
'   Options
'     Option string for DEMO_CT_Protect: fifteen characters, "1" meaning True,
'     in Worksheet.Protect order after Password
'
'   SelectionPolicy
'     EnableSelection value the sheet is protected with
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet, protects it with Options and SelectionPolicy, reads both
'     back and checks the host kept them
'   - Calls DEMO_Sheet_Reset through DEMO_CT_CallReset with PROTECT_PASSWORD
'     and ReProtectAtEnd=True
'   - Checks the outcome listed under CHECKS
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - Worksheet.EnableSelection
'   - Harness helpers: DEMO_CT_BodyRan, DEMO_CT_CallReset, DEMO_CT_Check,
'     DEMO_CT_CheckLong, DEMO_CT_CheckNoError, DEMO_CT_CheckOptions,
'     DEMO_CT_CheckPasswordReapplied, DEMO_CT_CheckProbe, DEMO_CT_NewSheet,
'     DEMO_CT_Protect, DEMO_CT_ReadOptions
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' CHECKS
'   - the host kept the requested options before the reset
'   - no error; one cleanup pass; no handler entry; one Protect and one
'     EnableSelection attempt
'   - the reset body ran
'   - the fifteen options and EnableSelection read back as on entry
'   - the supplied password protects the sheet again
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetSuccess"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim EntryOptions        As String       'Options read back on entry
    Dim EntrySelection      As Long         'EnableSelection read back on entry
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        DEMO_CT_Protect WS, Options, SelectionPolicy

        EntryOptions = DEMO_CT_ReadOptions(WS)
        EntrySelection = WS.EnableSelection

        DEMO_CT_CheckOptions Scenario & ".Setup.Options", Options, EntryOptions
        DEMO_CT_CheckLong Scenario & ".Setup.EnableSelection", SelectionPolicy, EntrySelection

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallReset WS, FAULT_NONE, PROTECT_PASSWORD, True, _
                          RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckNoError Scenario & ".NoError", RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 1, 1, 1, 0, 0
        DEMO_CT_Check DEMO_CT_BodyRan(WS), Scenario & ".BodyRan", "the reset body did not clear A1"
        DEMO_CT_CheckOptions Scenario & ".Readback.Options", EntryOptions, DEMO_CT_ReadOptions(WS)
        DEMO_CT_CheckLong Scenario & ".Readback.EnableSelection", EntrySelection, WS.EnableSelection
        DEMO_CT_CheckPasswordReapplied Scenario & ".Readback.Password", WS

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_ResetWithoutReprotect( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                        CHECK RESET WITHOUT REPROTECT
'------------------------------------------------------------------------------
' PURPOSE
'   S03: with the default ReProtectAtEnd=False, a successful reset leaves the
'   sheet unprotected and never attempts Protect.
'
' WHY THIS EXISTS
'   Covers the default ReProtectAtEnd=False path of DEMO_Sheet_Reset in Excel:
'   the reset must leave the sheet unprotected and never attempt Protect (#71).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S03_NoReprotect); it names the sheet and prefixes every
'     check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet and protects it with OPTIONS_A and xlUnlockedCells
'   - Calls DEMO_Sheet_Reset through DEMO_CT_CallReset with PROTECT_PASSWORD
'     and ReProtectAtEnd=False
'   - Checks no error, one cleanup pass and no Protect or EnableSelection
'     attempt, that the body ran and that the sheet is unprotected
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - Harness helpers: DEMO_CT_BodyRan, DEMO_CT_CallReset, DEMO_CT_Check,
'     DEMO_CT_CheckNoError, DEMO_CT_CheckProbe, DEMO_CT_IsProtected,
'     DEMO_CT_NewSheet, DEMO_CT_Protect
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetWithoutReprotect"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        DEMO_CT_Protect WS, OPTIONS_A, xlUnlockedCells

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallReset WS, FAULT_NONE, PROTECT_PASSWORD, False, _
                          RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckNoError Scenario & ".NoError", RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 1, 0, 0, 0, 0
        DEMO_CT_Check DEMO_CT_BodyRan(WS), Scenario & ".BodyRan", "the reset body did not clear A1"
        DEMO_CT_Check Not DEMO_CT_IsProtected(WS), Scenario & ".Unprotected", _
                      "the sheet is protected although ReProtectAtEnd was False"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_ResetNotWorksheet( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                        CHECK RESET OF A NON-WORKSHEET
'------------------------------------------------------------------------------
' PURPOSE
'   S04: a real ordinary error raised inside the guarded body (WS_In is a
'   Workbook) reaches the caller once, unchanged, after one handler entry and
'   one cleanup pass, with no protection attempt.
'
' WHY THIS EXISTS
'   Covers an ordinary error that a real condition raises inside the guarded
'   body of DEMO_Sheet_Reset, a Workbook passed as WS_In, rather than an
'   injected fault (#71).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; it is passed
'     to the reset as the invalid WS_In
'
'   Scenario
'     Scenario name (S04_NotWorksheet); it prefixes every check name and no
'     sheet is added
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Calls DEMO_Sheet_Reset through DEMO_CT_CallReset with WB as the sheet,
'     PROTECT_PASSWORD and ReProtectAtEnd=True, no fault armed
'   - Checks the error is ERR_NOT_WORKSHEET from SRC_RESET with
'     DESC_NOT_WORKSHEET
'   - Checks one handler entry and one cleanup pass, and no Protect or
'     EnableSelection attempt
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - Harness helpers: DEMO_CT_CallReset, DEMO_CT_CheckError,
'     DEMO_CT_CheckProbe
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetNotWorksheet"

    Dim FailuresBefore      As Long     'Failure count at scenario start
    Dim RaisedNumber        As Long     'Error reaching the caller
    Dim RaisedSource        As String   'Its source
    Dim RaisedDescription   As String   'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        DEMO_CT_CallReset WB, FAULT_NONE, PROTECT_PASSWORD, True, _
                          RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_NOT_WORKSHEET, SRC_RESET, DESC_NOT_WORKSHEET, _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 1, 1, 0, 0, 0, 0

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_ResetOperationFault( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                     CHECK RESET AFTER AN OPERATION FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   S05: an ordinary error after this call's own unprotect reaches the caller
'   once and unchanged, and cleanup still restores the entry protection.
'
' WHY THIS EXISTS
'   Covers an operation error after the reset's own unprotect: cleanup must
'   still restore the entry protection, and the error must reach the caller
'   unchanged (#71).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S05_OperationFault); it names the sheet and prefixes every
'     check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet, protects it with OPTIONS_A and xlUnlockedCells and reads
'     the options and EnableSelection back
'   - Calls DEMO_Sheet_Reset through DEMO_CT_CallReset with FAULT_BODY,
'     PROTECT_PASSWORD and ReProtectAtEnd=True
'   - Checks the injected body error (ERR_BODY, SRC_BODY, DESC_BODY), one
'     handler entry, one cleanup pass, one Protect and one EnableSelection
'     attempt
'   - Checks the options and EnableSelection read back as on entry and that the
'     password protects the sheet again
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - Worksheet.EnableSelection
'   - Harness helpers: DEMO_CT_CallReset, DEMO_CT_CheckError,
'     DEMO_CT_CheckLong, DEMO_CT_CheckOptions, DEMO_CT_CheckPasswordReapplied,
'     DEMO_CT_CheckProbe, DEMO_CT_NewSheet, DEMO_CT_Protect,
'     DEMO_CT_ReadOptions
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetOperationFault"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim EntryOptions        As String       'Options read back on entry
    Dim EntrySelection      As Long         'EnableSelection read back on entry
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        DEMO_CT_Protect WS, OPTIONS_A, xlUnlockedCells

        EntryOptions = DEMO_CT_ReadOptions(WS)
        EntrySelection = WS.EnableSelection

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallReset WS, FAULT_BODY, PROTECT_PASSWORD, True, _
                          RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_BODY, SRC_BODY, DESC_BODY, _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 1, 1, 1, 1, 0, 0
        DEMO_CT_CheckOptions Scenario & ".Readback.Options", EntryOptions, DEMO_CT_ReadOptions(WS)
        DEMO_CT_CheckLong Scenario & ".Readback.EnableSelection", EntrySelection, WS.EnableSelection
        DEMO_CT_CheckPasswordReapplied Scenario & ".Readback.Password", WS

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_ResetOperationFaultUnprotected( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                CHECK OPERATION FAULT ON AN UNPROTECTED SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   S06: the same ordinary error on a sheet that was not protected reaches the
'   caller once, and cleanup does not protect a sheet this call never
'   unprotected, even with a password and ReProtectAtEnd=True.
'
' WHY THIS EXISTS
'   Covers the same operation error on a sheet the reset never unprotected:
'   cleanup must not protect it (#71).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S06_OperationUnprot); it names the sheet and prefixes
'     every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds an unprotected sheet
'   - Calls DEMO_Sheet_Reset through DEMO_CT_CallReset with FAULT_BODY,
'     PROTECT_PASSWORD and ReProtectAtEnd=True
'   - Checks the injected body error, one handler entry, one cleanup pass and
'     no Protect or EnableSelection attempt
'   - Checks the sheet is still unprotected
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - Harness helpers: DEMO_CT_CallReset, DEMO_CT_Check, DEMO_CT_CheckError,
'     DEMO_CT_CheckProbe, DEMO_CT_IsProtected, DEMO_CT_NewSheet
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetOperationFaultUnprotected"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallReset WS, FAULT_BODY, PROTECT_PASSWORD, True, _
                          RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_BODY, SRC_BODY, DESC_BODY, _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 1, 1, 0, 0, 0, 0
        DEMO_CT_Check Not DEMO_CT_IsProtected(WS), Scenario & ".StillUnprotected", _
                      "cleanup protected a sheet this call never unprotected"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_ResetUnprotectFailure( _
    ByVal WB As Workbook, _
    ByVal Scenario As String, _
    ByVal Password As String)
'
'------------------------------------------------------------------------------
'                        CHECK RESET UNPROTECT FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   S07/S08: a wrong or missing password fails the unprotect; the error
'   reaches the caller once without a cleanup diagnostic, no Protect is
'   attempted, the body does not run and the entry protection is unchanged.
'
' WHY THIS EXISTS
'   Covers the two ways the unprotect inside DEMO_Sheet_Reset can fail, a wrong
'   password and a missing one, and shows that nothing else happens afterwards
'   (#71).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S07_WrongPassword or S08_MissingPassword); it names the
'     sheet and prefixes every check name
'
'   Password
'     WRONG_PASSWORD, or vbNullString for a missing password (the default of
'     ProtectPassword)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet, protects it with OPTIONS_A and xlUnlockedCells and reads
'     the options and EnableSelection back
'   - Calls DEMO_Sheet_Reset through DEMO_CT_CallReset with Password and
'     ReProtectAtEnd=True
'   - Checks the error: ERR_NO_PASSWORD for an empty Password, otherwise any
'     error without a cleanup diagnostic
'   - Checks one handler entry and one cleanup pass, no Protect attempt, that
'     the body did not run and that the options and EnableSelection are
'     unchanged
'   - Unprotects with PROTECT_PASSWORD to prove the protection is still the
'     original one
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario. The final unprotect runs under On Error Resume Next,
'   and only its error number is read.
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - Worksheet.Unprotect, Worksheet.EnableSelection
'   - Harness helpers: DEMO_CT_BodyRan, DEMO_CT_CallReset, DEMO_CT_Check,
'     DEMO_CT_CheckError, DEMO_CT_CheckLong, DEMO_CT_CheckOptions,
'     DEMO_CT_CheckProbe, DEMO_CT_CountText, DEMO_CT_IsProtected,
'     DEMO_CT_NewSheet, DEMO_CT_Protect, DEMO_CT_ReadOptions
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' CHECKS
'   - missing password: the exact vbObjectError + 2100 validation error
'   - wrong password: Excel's error, whatever its number, without a cleanup
'     diagnostic
'   - the original password still unprotects the sheet afterwards
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetUnprotectFailure"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim EntryOptions        As String       'Options read back on entry
    Dim EntrySelection      As Long         'EnableSelection read back on entry
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description
    Dim UnprotectNumber     As Long         'Error of the final original-password unprotect

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        DEMO_CT_Protect WS, OPTIONS_A, xlUnlockedCells

        EntryOptions = DEMO_CT_ReadOptions(WS)
        EntrySelection = WS.EnableSelection

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallReset WS, FAULT_NONE, Password, True, _
                          RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        If Len(Password) = 0 Then
            DEMO_CT_CheckError Scenario & ".Error", ERR_NO_PASSWORD, SRC_RESET, DESC_NO_PASSWORD, _
                               RaisedNumber, RaisedSource, RaisedDescription
        Else
            DEMO_CT_Check RaisedNumber <> 0, Scenario & ".Error", _
                          "a wrong password reached the caller without an error"
            DEMO_CT_CheckLong Scenario & ".NoCleanupDiagnostic", 0, _
                              DEMO_CT_CountText(RaisedDescription, CLEANUP_MARKER)
        End If

        DEMO_CT_CheckProbe Scenario & ".Probe", 1, 1, 0, 0, 0, 0
        DEMO_CT_Check Not DEMO_CT_BodyRan(WS), Scenario & ".BodyNotRun", _
                      "the reset body ran although the unprotect failed"
        DEMO_CT_CheckOptions Scenario & ".Readback.Options", EntryOptions, DEMO_CT_ReadOptions(WS)
        DEMO_CT_CheckLong Scenario & ".Readback.EnableSelection", EntrySelection, WS.EnableSelection

    'The protection must still be the original one, not a reprotection
        On Error Resume Next
        WS.Unprotect Password:=PROTECT_PASSWORD
        UnprotectNumber = Err.Number
        Err.Clear
        On Error GoTo ErrorHandler

        DEMO_CT_Check UnprotectNumber = 0 And Not DEMO_CT_IsProtected(WS), _
                      Scenario & ".OriginalPassword", _
                      "the original password no longer unprotects the sheet"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_ResetProtectFault( _
    ByVal WB As Workbook, _
    ByVal Scenario As String, _
    ByVal WithOperationFault As Boolean)
'
'------------------------------------------------------------------------------
'                          CHECK RESET PROTECT FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   S09/S10: the cleanup Protect statement fails once.
'
' WHY THIS EXISTS
'   Covers a failure of the cleanup Protect statement, alone (S09) and after an
'   operation error (S10), so that the caller gets the right error either way
'   (#71).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S09_ProtectFault or S10_ProtectAfterOp); it names the
'     sheet and prefixes every check name
'
'   WithOperationFault
'     False: only the Protect statement fails (S09). True: an operation error
'     comes first (S10)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet, protects it with OPTIONS_A and xlUnlockedCells and reads
'     EnableSelection back
'   - With WithOperationFault, calls DEMO_Sheet_Reset through DEMO_CT_CallReset
'     with FAULT_BODY + FAULT_PROTECT and expects the body error carrying the
'     Protect failure in one cleanup diagnostic
'   - Without it, calls with FAULT_PROTECT and expects the Protect failure
'     itself
'   - Checks the probe counters of that branch, the number of cleanup
'     diagnostics, that the body ran, that the sheet is unprotected and that
'     EnableSelection is restored
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - Worksheet.EnableSelection
'   - Harness helpers: DEMO_CT_BodyRan, DEMO_CT_CallReset, DEMO_CT_Check,
'     DEMO_CT_CheckError, DEMO_CT_CheckLong, DEMO_CT_CheckProbe,
'     DEMO_CT_CountText, DEMO_CT_IsProtected, DEMO_CT_NewSheet, DEMO_CT_Protect
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' CHECKS
'   - without an operation error, the Protect failure itself reaches the
'     caller unchanged and without the cleanup prefix
'   - after an operation error, that error keeps its number and source and
'     carries the Protect failure in exactly one cleanup diagnostic
'   - Protect is attempted once, EnableSelection is still restored, the sheet
'     stays unprotected and the cleanup pass runs once
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetProtectFault"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim EntrySelection      As Long         'EnableSelection read back on entry
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        DEMO_CT_Protect WS, OPTIONS_A, xlUnlockedCells

        EntrySelection = WS.EnableSelection

'------------------------------------------------------------------------------
' ACT AND ASSERT
'------------------------------------------------------------------------------
        If WithOperationFault Then
            DEMO_CT_CallReset WS, FAULT_BODY + FAULT_PROTECT, PROTECT_PASSWORD, True, _
                              RaisedNumber, RaisedSource, RaisedDescription

            DEMO_CT_CheckError Scenario & ".Error", ERR_BODY, SRC_BODY, _
                               DESC_BODY & vbCrLf & CLEANUP_MARKER & _
                               DEMO_CT_ErrText(ERR_PROTECT, SRC_PROTECT, DESC_PROTECT), _
                               RaisedNumber, RaisedSource, RaisedDescription
            DEMO_CT_CheckProbe Scenario & ".Probe", 1, 1, 1, 1, 0, 0
        Else
            DEMO_CT_CallReset WS, FAULT_PROTECT, PROTECT_PASSWORD, True, _
                              RaisedNumber, RaisedSource, RaisedDescription

            DEMO_CT_CheckError Scenario & ".Error", ERR_PROTECT, SRC_PROTECT, DESC_PROTECT, _
                               RaisedNumber, RaisedSource, RaisedDescription
            DEMO_CT_CheckProbe Scenario & ".Probe", 0, 1, 1, 1, 0, 0
        End If

        DEMO_CT_CheckLong Scenario & ".SingleCleanupDiagnostic", IIf(WithOperationFault, 1, 0), _
                          DEMO_CT_CountText(RaisedDescription, CLEANUP_MARKER)
        DEMO_CT_Check DEMO_CT_BodyRan(WS), Scenario & ".BodyRan", "the reset body did not clear A1"
        DEMO_CT_Check Not DEMO_CT_IsProtected(WS), Scenario & ".Unprotected", _
                      "the sheet is protected although the only Protect attempt failed"
        DEMO_CT_CheckLong Scenario & ".EnableSelectionRestored", EntrySelection, WS.EnableSelection

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_ResetSelectionFault( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                         CHECK RESET SELECTION FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   S11: Protect succeeds and the EnableSelection restoration fails; that
'   failure reaches the caller directly, once, and the fifteen options are
'   still restored with the supplied password.
'
' WHY THIS EXISTS
'   Covers a failure of the EnableSelection restoration after a successful
'   Protect (#71).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S11_SelectionFault); it names the sheet and prefixes every
'     check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet, protects it with OPTIONS_A and xlUnlockedCells and reads
'     the options back
'   - Calls DEMO_Sheet_Reset through DEMO_CT_CallReset with FAULT_SELECTION,
'     PROTECT_PASSWORD and ReProtectAtEnd=True
'   - Checks the injected selection error (ERR_SELECTION, SRC_SELECTION,
'     DESC_SELECTION), no handler entry, one cleanup pass, one Protect and one
'     EnableSelection attempt
'   - Checks the options read back as on entry and that the password protects
'     the sheet again
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - Harness helpers: DEMO_CT_CallReset, DEMO_CT_CheckError,
'     DEMO_CT_CheckOptions, DEMO_CT_CheckPasswordReapplied, DEMO_CT_CheckProbe,
'     DEMO_CT_NewSheet, DEMO_CT_Protect, DEMO_CT_ReadOptions
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetSelectionFault"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim EntryOptions        As String       'Options read back on entry
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        DEMO_CT_Protect WS, OPTIONS_A, xlUnlockedCells

        EntryOptions = DEMO_CT_ReadOptions(WS)

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallReset WS, FAULT_SELECTION, PROTECT_PASSWORD, True, _
                          RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_SELECTION, SRC_SELECTION, DESC_SELECTION, _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 1, 1, 1, 0, 0
        DEMO_CT_CheckOptions Scenario & ".Readback.Options", EntryOptions, DEMO_CT_ReadOptions(WS)
        DEMO_CT_CheckPasswordReapplied Scenario & ".Readback.Password", WS

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_ResetAllCleanupFaults( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                     CHECK RESET WITH ALL CLEANUP FAULTS
'------------------------------------------------------------------------------
' PURPOSE
'   S12: an operation error followed by Protect and EnableSelection failures.
'   The operation error keeps its number and source; one cleanup diagnostic
'   carries the Protect failure and then the EnableSelection failure.
'
' WHY THIS EXISTS
'   Covers an operation error followed by both cleanup failures, to show that
'   one diagnostic carries both and that the operation error keeps its number
'   and source (#71).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S12_AllFaults); it names the sheet and prefixes every
'     check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet and protects it with OPTIONS_A and xlUnlockedCells
'   - Calls DEMO_Sheet_Reset through DEMO_CT_CallReset with FAULT_BODY +
'     FAULT_PROTECT + FAULT_SELECTION
'   - Checks the description is the body error, then CLEANUP_MARKER and the
'     Protect failure, then SELECTION_MARKER and the EnableSelection failure,
'     with exactly one cleanup diagnostic
'   - Checks one handler entry, one cleanup pass, one Protect and one
'     EnableSelection attempt, and that the sheet is unprotected
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - Harness helpers: DEMO_CT_CallReset, DEMO_CT_Check, DEMO_CT_CheckError,
'     DEMO_CT_CheckLong, DEMO_CT_CheckProbe, DEMO_CT_CountText,
'     DEMO_CT_IsProtected, DEMO_CT_NewSheet, DEMO_CT_Protect
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetAllCleanupFaults"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        DEMO_CT_Protect WS, OPTIONS_A, xlUnlockedCells

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallReset WS, FAULT_BODY + FAULT_PROTECT + FAULT_SELECTION, PROTECT_PASSWORD, True, _
                          RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_BODY, SRC_BODY, _
                           DESC_BODY & vbCrLf & CLEANUP_MARKER & _
                           DEMO_CT_ErrText(ERR_PROTECT, SRC_PROTECT, DESC_PROTECT) & _
                           SELECTION_MARKER & _
                           DEMO_CT_ErrText(ERR_SELECTION, SRC_SELECTION, DESC_SELECTION), _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckLong Scenario & ".SingleCleanupDiagnostic", 1, _
                          DEMO_CT_CountText(RaisedDescription, CLEANUP_MARKER)
        DEMO_CT_CheckProbe Scenario & ".Probe", 1, 1, 1, 1, 0, 0
        DEMO_CT_Check Not DEMO_CT_IsProtected(WS), Scenario & ".Unprotected", _
                      "the sheet is protected although the only Protect attempt failed"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_BuildOrdinaryError( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                   CHECK BUILD ERROR REMOVES THE NEW SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   S13: DEMO_Sheet_BuildTemplate creates a worksheet, resets it, and then
'   fails inside its guarded body at the injected DisplayFormulaBar fault.
'   The error reaches the caller once and unchanged after one handler entry
'   and one cleanup pass, the worksheet this call created is gone, and the
'   sheet that was active before the call is active again.
'
' WHY THIS EXISTS
'   Covers an error inside the guarded body of DEMO_Sheet_BuildTemplate after
'   it created a worksheet: the error must reach the caller once and unchanged,
'   and the sheet the call created must be removed (#71, #74).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; it must be the
'     active workbook
'
'   Scenario
'     Scenario name (S13_BuildError); it is the name of the worksheet the
'     template creates and removes, and prefixes every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Records the sheet count and checks that WB is the active workbook and has
'     no sheet named Scenario
'   - Activates the first worksheet, which is not the one Excel picks when the
'     created last worksheet is deleted, and records its name
'   - Calls DEMO_Sheet_BuildTemplate through DEMO_CT_CallBuild with
'     VALID_CONTENT, VALID_HIDE_ROWS, the current DisplayFormulaBar and
'     FAULT_FORMULABAR
'   - Checks the injected formula-bar error, the probe counters (one cleanup
'     pass of the nested reset, one handler entry and one cleanup pass of the
'     template), that the created sheet is gone, that the sheet count is
'     unchanged and that the first worksheet is active again
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_BuildTemplate, through DEMO_CT_CallBuild
'   - Application.DisplayFormulaBar, Workbook.Sheets, Workbook.ActiveSheet
'   - Harness helpers: DEMO_CT_CallBuild, DEMO_CT_Check, DEMO_CT_CheckError,
'     DEMO_CT_CheckLong, DEMO_CT_CheckProbe, DEMO_CT_CheckText,
'     DEMO_CT_SheetExists
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   Every deterministic layout check now runs before the reset, so an
'   injected fault stands in for an error inside the guarded body. The
'   template applies view settings only to the active workbook, so this
'   scenario requires the temporary workbook to be active.
'
' HISTORY
'   2026-12-08 - Checks that the entry sheet is active again (#225).
'   2026-11-14 - Injected body fault on a created sheet; owned-sheet removal
'                (#74).
'   2026-11-06
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_BuildOrdinaryError"

    Dim SheetsBefore        As Long     'Sheet count before the call
    Dim EntryName           As String   'Name of the sheet active before the call
    Dim FailuresBefore      As Long     'Failure count at scenario start
    Dim RaisedNumber        As Long     'Error reaching the caller
    Dim RaisedSource        As String   'Its source
    Dim RaisedDescription   As String   'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        SheetsBefore = WB.Sheets.Count
        DEMO_CT_Check WB Is ActiveWorkbook, Scenario & ".Setup.Active", _
                      "the temporary workbook is not active, so the template skips its view settings"
        DEMO_CT_Check Not DEMO_CT_SheetExists(WB, Scenario), Scenario & ".Setup.NoSheet", _
                      "a sheet with the scenario name already exists"
        DEMO_CT_Check WB.Worksheets.Count >= 2, Scenario & ".Setup.EntryNotLast", _
                      "the entry sheet must differ from the one Excel activates after a deletion"
        WB.Worksheets(1).Activate
        EntryName = WB.ActiveSheet.Name

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallBuild WB, Scenario, VALID_CONTENT, VALID_HIDE_ROWS, Application.DisplayFormulaBar, _
                          FAULT_FORMULABAR, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_FORMULABAR, SRC_FORMULABAR, DESC_FORMULABAR, _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 1, 0, 0, 1, 1
        DEMO_CT_Check Not DEMO_CT_SheetExists(WB, Scenario), Scenario & ".CreatedSheetRemoved", _
                      "the worksheet this call created is still there"
        DEMO_CT_CheckLong Scenario & ".SheetCount", SheetsBefore, WB.Sheets.Count
        DEMO_CT_CheckText Scenario & ".EntrySheetActive", EntryName, WB.ActiveSheet.Name

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_BuildNestedResetError( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                   CHECK BUILD PASSES A NESTED RESET ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   S14: BuildTemplate on a password-protected sheet. Its nested reset has no
'   password and raises; both procedures pass the error on once, unchanged,
'   and the sheet keeps its entry protection. The sheet existed before the
'   call, so the failed call does not delete it.
'
' WHY THIS EXISTS
'   Covers the propagation of a nested DEMO_Sheet_Reset failure through
'   DEMO_Sheet_BuildTemplate: both pass the error on once, and a sheet that
'   existed before the call is kept (#71).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S14_BuildNested); it names the sheet and prefixes every
'     check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet, protects it with OPTIONS_A and xlUnlockedCells and reads
'     the options back
'   - Calls DEMO_Sheet_BuildTemplate through DEMO_CT_CallBuild for that sheet
'     with a valid layout and no password, so its nested reset raises
'   - Checks ERR_NO_PASSWORD from SRC_RESET, the probe counters (one handler
'     entry and one cleanup pass in the reset and in the template), that the
'     reset body did not run, that the options are unchanged and that the sheet
'     still exists
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_BuildTemplate, through DEMO_CT_CallBuild
'   - Harness helpers: DEMO_CT_BodyRan, DEMO_CT_CallBuild, DEMO_CT_Check,
'     DEMO_CT_CheckError, DEMO_CT_CheckOptions, DEMO_CT_CheckProbe,
'     DEMO_CT_NewSheet, DEMO_CT_Protect, DEMO_CT_ReadOptions,
'     DEMO_CT_SheetExists
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-11-14 - Valid layout, so the nested reset is reached (#74).
'   2026-11-06
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_BuildNestedResetError"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim EntryOptions        As String       'Options read back on entry
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        DEMO_CT_Protect WS, OPTIONS_A, xlUnlockedCells

        EntryOptions = DEMO_CT_ReadOptions(WS)

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallBuild WB, Scenario, VALID_CONTENT, VALID_HIDE_ROWS, Application.DisplayFormulaBar, _
                          FAULT_NONE, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_NO_PASSWORD, SRC_RESET, DESC_NO_PASSWORD, _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 1, 1, 0, 0, 1, 1
        DEMO_CT_Check Not DEMO_CT_BodyRan(WS), Scenario & ".BodyNotRun", _
                      "the nested reset body ran although the sheet stayed protected"
        DEMO_CT_CheckOptions Scenario & ".Readback.Options", EntryOptions, DEMO_CT_ReadOptions(WS)
        DEMO_CT_Check DEMO_CT_SheetExists(WB, Scenario), Scenario & ".SheetKept", _
                      "the failed call deleted a sheet it did not create"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_FastModeSuccess( _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                        CHECK FAST MODE ENTRY AND EXIT
'------------------------------------------------------------------------------
' PURPOSE
'   S15: Begin applies the five fast-mode values and End restores the entry
'   values, the entry cursor included, writing each setting once each way.
'
' WHY THIS EXISTS
'   Covers the normal round trip of the M_DEMO_BUILDER fast-mode scope in
'   Excel: the five settings change on entry and return to their entry values
'   on exit (#70).
'
' INPUTS
'   Scenario
'     Scenario name (S15_FastModeSuccess); it prefixes every check name and no
'     sheet is added
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies the baseline, reads the entry state and arms the probe with
'     FAULT_NONE
'   - Calls DEMO_FastMode_Begin through DEMO_CT_CallBegin and checks the state
'     is FM_ALL at its fast-mode values, State.Captured is set and
'     State.Applied is FM_ALL
'   - Calls DEMO_FastMode_End through DEMO_CT_CallEnd and checks the entry
'     state is back, State.Applied is 0 and five entry and five restoration
'     writes were reached
'   - Prints one INFO line with the entry, fast-mode and exit values
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_FastMode_Begin and DEMO_FastMode_End, through DEMO_CT_CallBegin and
'     DEMO_CT_CallEnd
'   - DEMO_InternalCleanupProbeBegin, tDEMOFastModeState
'   - Application settings ScreenUpdating, EnableEvents, DisplayAlerts,
'     Calculation and Cursor, read through DEMO_CT_AppStateText
'   - Harness helpers: DEMO_CT_AppStateText, DEMO_CT_ApplyBaseline,
'     DEMO_CT_CallBegin, DEMO_CT_CallEnd, DEMO_CT_Check,
'     DEMO_CT_CheckFastModeProbe, DEMO_CT_CheckLong, DEMO_CT_CheckNoError,
'     DEMO_CT_CheckText, DEMO_CT_ExpectedState, DEMO_CT_Print
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' EVIDENCE
'   Prints the entry, fast-mode and exit values on one INFO line.
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_FastModeSuccess"

    Dim State               As tDEMOFastModeState   'Fast-mode scope under test
    Dim EntryText           As String               'Application state on entry
    Dim FastText            As String               'Application state inside fast mode
    Dim ExitText            As String               'Application state after End
    Dim FailuresBefore      As Long                 'Failure count at scenario start
    Dim RaisedNumber        As Long                 'Error reaching the caller
    Dim RaisedSource        As String               'Its source
    Dim RaisedDescription   As String               'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        DEMO_CT_ApplyBaseline
        EntryText = DEMO_CT_AppStateText()
        DEMO_CT_CheckText Scenario & ".Setup.Baseline", DEMO_CT_ExpectedState(0), EntryText

        DEMO_InternalCleanupProbeBegin FAULT_NONE

'------------------------------------------------------------------------------
' ACT AND ASSERT
'------------------------------------------------------------------------------
    'Enter fast mode
        DEMO_CT_CallBegin State, RaisedNumber, RaisedSource, RaisedDescription
        FastText = DEMO_CT_AppStateText()

        DEMO_CT_CheckNoError Scenario & ".Begin.NoError", RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckText Scenario & ".Begin.State", DEMO_CT_ExpectedState(FM_ALL), FastText
        DEMO_CT_Check State.Captured, Scenario & ".Begin.Captured", "the entry values are not marked as captured"
        DEMO_CT_CheckLong Scenario & ".Begin.Applied", FM_ALL, State.Applied

    'Leave fast mode
        DEMO_CT_CallEnd State, RaisedNumber, RaisedSource, RaisedDescription
        ExitText = DEMO_CT_AppStateText()

        DEMO_CT_CheckNoError Scenario & ".End.NoError", RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckText Scenario & ".End.State", EntryText, ExitText
        DEMO_CT_CheckLong Scenario & ".End.Applied", 0, State.Applied
        DEMO_CT_CheckFastModeProbe Scenario & ".Probe", 5, 5

        DEMO_CT_Print "    INFO " & Scenario & ": entry [" & EntryText & "] fast [" & FastText & _
                      "] exit [" & ExitText & "]"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_FastModeEntryFault( _
    ByVal Scenario As String, _
    ByVal Setting As Long, _
    ByVal WriteIndex As Long)
'
'------------------------------------------------------------------------------
'                         CHECK FAST MODE ENTRY FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   S16-S20: the entry write of one setting fails. Begin rolls back every
'   setting it had marked, the failed one included, raises the entry error
'   unchanged and leaves nothing owned.
'
' WHY THIS EXISTS
'   Covers the rollback of DEMO_FastMode_Begin when one of its five entry
'   writes fails; S16 to S20 differ only in which setting fails (#70).
'
' INPUTS
'   Scenario
'     Scenario name (S16 to S20); it prefixes every check name and no sheet is
'     added
'
'   Setting
'     The FM_* bit whose entry write fails
'
'   WriteIndex
'     Its position in the entry order, 1 to 5; also the number of writes Begin
'     reaches and the number of restorations its rollback attempts
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies the baseline, reads the entry state and arms the probe with
'     Setting * FAULT_FM_ENTRY_UNIT
'   - Calls DEMO_FastMode_Begin through DEMO_CT_CallBegin
'   - Checks the injected entry error naming the setting (ERR_FM_ENTRY,
'     SRC_FM_ENTRY, DESC_FM_ENTRY), that the state is the entry state again,
'     that State.Captured is set and State.Applied is 0, and that WriteIndex
'     entry and restoration writes were reached
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_FastMode_Begin, through DEMO_CT_CallBegin
'   - DEMO_InternalCleanupProbeBegin, tDEMOFastModeState
'   - Harness helpers: DEMO_CT_AppStateText, DEMO_CT_ApplyBaseline,
'     DEMO_CT_CallBegin, DEMO_CT_Check, DEMO_CT_CheckError,
'     DEMO_CT_CheckFastModeProbe, DEMO_CT_CheckLong, DEMO_CT_CheckText,
'     DEMO_CT_SettingName
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_FastModeEntryFault"

    Dim State               As tDEMOFastModeState   'Fast-mode scope under test
    Dim EntryText           As String               'Application state on entry
    Dim FailuresBefore      As Long                 'Failure count at scenario start
    Dim RaisedNumber        As Long                 'Error reaching the caller
    Dim RaisedSource        As String               'Its source
    Dim RaisedDescription   As String               'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        DEMO_CT_ApplyBaseline
        EntryText = DEMO_CT_AppStateText()

        DEMO_InternalCleanupProbeBegin Setting * FAULT_FM_ENTRY_UNIT

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallBegin State, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_FM_ENTRY, SRC_FM_ENTRY, _
                           DESC_FM_ENTRY & DEMO_CT_SettingName(Setting) & ".", _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckText Scenario & ".Rollback.State", EntryText, DEMO_CT_AppStateText()
        DEMO_CT_Check State.Captured, Scenario & ".Captured", "the entry values are not marked as captured"
        DEMO_CT_CheckLong Scenario & ".Applied", 0, State.Applied
        DEMO_CT_CheckFastModeProbe Scenario & ".Probe", WriteIndex, WriteIndex

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_FastModeRestoreFault( _
    ByVal Scenario As String, _
    ByVal Setting As Long)
'
'------------------------------------------------------------------------------
'                        CHECK FAST MODE RESTORE FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   S21-S25: the restoration of one setting fails. End still attempts all
'   five, restores the other four, and raises one error that names the
'   failed setting and its error.
'
' WHY THIS EXISTS
'   Covers DEMO_FastMode_End when the restoration of one setting fails: it must
'   still attempt all five and report the failure (#70).
'
' INPUTS
'   Scenario
'     Scenario name (S21 to S25); it prefixes every check name and no sheet is
'     added
'
'   Setting
'     The FM_* bit whose restoration write fails
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies the baseline and arms the probe with Setting *
'     FAULT_FM_RESTORE_UNIT
'   - Calls DEMO_FastMode_Begin through DEMO_CT_CallBegin and checks that it
'     raised nothing
'   - Calls DEMO_FastMode_End through DEMO_CT_CallEnd and checks the error
'     (ERR_FM_END, SRC_FM_END, DESC_FM_END plus the entry for that setting)
'   - Checks that only Setting still holds its fast-mode value, that
'     State.Applied is 0 and that five entry and five restoration writes were
'     reached
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_FastMode_Begin and DEMO_FastMode_End, through DEMO_CT_CallBegin and
'     DEMO_CT_CallEnd
'   - DEMO_InternalCleanupProbeBegin, tDEMOFastModeState
'   - Harness helpers: DEMO_CT_AppStateText, DEMO_CT_ApplyBaseline,
'     DEMO_CT_CallBegin, DEMO_CT_CallEnd, DEMO_CT_CheckError,
'     DEMO_CT_CheckFastModeProbe, DEMO_CT_CheckLong, DEMO_CT_CheckNoError,
'     DEMO_CT_CheckText, DEMO_CT_ExpectedState, DEMO_CT_RestoreFailureText
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_FastModeRestoreFault"

    Dim State               As tDEMOFastModeState   'Fast-mode scope under test
    Dim FailuresBefore      As Long                 'Failure count at scenario start
    Dim RaisedNumber        As Long                 'Error reaching the caller
    Dim RaisedSource        As String               'Its source
    Dim RaisedDescription   As String               'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        DEMO_CT_ApplyBaseline
        DEMO_InternalCleanupProbeBegin Setting * FAULT_FM_RESTORE_UNIT

        DEMO_CT_CallBegin State, RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckNoError Scenario & ".Begin.NoError", RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallEnd State, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_FM_END, SRC_FM_END, _
                           DESC_FM_END & DEMO_CT_RestoreFailureText(Setting), _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckText Scenario & ".State", DEMO_CT_ExpectedState(Setting), DEMO_CT_AppStateText()
        DEMO_CT_CheckLong Scenario & ".Applied", 0, State.Applied
        DEMO_CT_CheckFastModeProbe Scenario & ".Probe", 5, 5

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_FastModeRollbackFault( _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                        CHECK FAST MODE ROLLBACK FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   S26: the Cursor entry write fails and the rollback of ScreenUpdating
'   fails too. Begin keeps the entry error's number and source, appends one
'   rollback diagnostic, and still restores the other four settings.
'
' WHY THIS EXISTS
'   Covers an entry failure whose rollback fails too: the entry error must keep
'   its identity and carry the rollback failure in one diagnostic (#70).
'
' INPUTS
'   Scenario
'     Scenario name (S26_RollbackFault); it prefixes every check name and no
'     sheet is added
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies the baseline and arms the probe with a Cursor entry fault and a
'     ScreenUpdating restoration fault
'   - Calls DEMO_FastMode_Begin through DEMO_CT_CallBegin
'   - Checks the Cursor entry error (ERR_FM_ENTRY, SRC_FM_ENTRY) followed by
'     ROLLBACK_MARKER and the ScreenUpdating restoration failure
'   - Checks that only ScreenUpdating still holds its fast-mode value, that
'     State.Applied is 0 and that five entry and five restoration writes were
'     reached
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_FastMode_Begin, through DEMO_CT_CallBegin
'   - DEMO_InternalCleanupProbeBegin, tDEMOFastModeState
'   - Harness helpers: DEMO_CT_AppStateText, DEMO_CT_ApplyBaseline,
'     DEMO_CT_CallBegin, DEMO_CT_CheckError, DEMO_CT_CheckFastModeProbe,
'     DEMO_CT_CheckLong, DEMO_CT_CheckText, DEMO_CT_ExpectedState,
'     DEMO_CT_RestoreFailureText
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_FastModeRollbackFault"

    Dim State               As tDEMOFastModeState   'Fast-mode scope under test
    Dim FailuresBefore      As Long                 'Failure count at scenario start
    Dim RaisedNumber        As Long                 'Error reaching the caller
    Dim RaisedSource        As String               'Its source
    Dim RaisedDescription   As String               'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        DEMO_CT_ApplyBaseline
        DEMO_InternalCleanupProbeBegin FM_CURSOR * FAULT_FM_ENTRY_UNIT + _
                                       FM_SCREENUPDATING * FAULT_FM_RESTORE_UNIT

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallBegin State, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_FM_ENTRY, SRC_FM_ENTRY, _
                           DESC_FM_ENTRY & "Cursor." & vbCrLf & ROLLBACK_MARKER & _
                           DEMO_CT_RestoreFailureText(FM_SCREENUPDATING), _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckText Scenario & ".State", DEMO_CT_ExpectedState(FM_SCREENUPDATING), DEMO_CT_AppStateText()
        DEMO_CT_CheckLong Scenario & ".Applied", 0, State.Applied
        DEMO_CT_CheckFastModeProbe Scenario & ".Probe", 5, 5

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_FastModeCallerMerge( _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                         CHECK FAST MODE ERROR MERGE
'------------------------------------------------------------------------------
' PURPOSE
'   S27: a caller's cleanup path holds an operation error and the Calculation
'   restoration fails. DEMO_FastMode_EndPreservingError keeps the operation
'   error's number and source and appends the restoration failure once.
'
' WHY THIS EXISTS
'   Covers DEMO_FastMode_EndPreservingError for a caller whose cleanup path
'   already holds an operation error (#70).
'
' INPUTS
'   Scenario
'     Scenario name (S27_CallerMerge); it prefixes every check name and no
'     sheet is added
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies the baseline and arms the probe with a Calculation restoration
'     fault
'   - Calls DEMO_FastMode_Begin through DEMO_CT_CallBegin and checks that it
'     raised nothing
'   - Loads the simulated operation error (ERR_OPERATION, SRC_OPERATION,
'     DESC_OPERATION) into the error variables, as a caller's handler would
'     hold it
'   - Calls DEMO_FastMode_EndPreservingError and checks that the operation
'     error keeps its number and source and gains one cleanup diagnostic with
'     the Calculation restoration failure
'   - Checks that only Calculation still holds its fast-mode value, that
'     State.Applied is 0 and that five entry and five restoration writes were
'     reached
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_FastMode_Begin, through DEMO_CT_CallBegin
'   - DEMO_FastMode_EndPreservingError
'   - DEMO_InternalCleanupProbeBegin, tDEMOFastModeState
'   - Harness helpers: DEMO_CT_AppStateText, DEMO_CT_ApplyBaseline,
'     DEMO_CT_CallBegin, DEMO_CT_CheckError, DEMO_CT_CheckFastModeProbe,
'     DEMO_CT_CheckLong, DEMO_CT_CheckNoError, DEMO_CT_CheckText,
'     DEMO_CT_ExpectedState, DEMO_CT_RestoreFailureText
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_FastModeCallerMerge"

    Dim State               As tDEMOFastModeState   'Fast-mode scope under test
    Dim FailuresBefore      As Long                 'Failure count at scenario start
    Dim RaisedNumber        As Long                 'Error reaching the caller
    Dim RaisedSource        As String               'Its source
    Dim RaisedDescription   As String               'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        DEMO_CT_ApplyBaseline
        DEMO_InternalCleanupProbeBegin FM_CALCULATION * FAULT_FM_RESTORE_UNIT

        DEMO_CT_CallBegin State, RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckNoError Scenario & ".Begin.NoError", RaisedNumber, RaisedSource, RaisedDescription

    'The operation error a caller's handler would have saved
        RaisedNumber = ERR_OPERATION
        RaisedSource = SRC_OPERATION
        RaisedDescription = DESC_OPERATION

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_FastMode_EndPreservingError State, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_OPERATION, SRC_OPERATION, _
                           DESC_OPERATION & vbCrLf & CLEANUP_MARKER & _
                           DEMO_CT_ErrText(ERR_FM_END, SRC_FM_END, _
                                           DESC_FM_END & DEMO_CT_RestoreFailureText(FM_CALCULATION)), _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckText Scenario & ".State", DEMO_CT_ExpectedState(FM_CALCULATION), DEMO_CT_AppStateText()
        DEMO_CT_CheckLong Scenario & ".Applied", 0, State.Applied
        DEMO_CT_CheckFastModeProbe Scenario & ".Probe", 5, 5

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_FastModeCleanupOnly( _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                   CHECK FAST MODE CLEANUP WITHOUT AN ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   S28: without an operation error, a failed Cursor restoration becomes the
'   caller's error. A second End then restores nothing, because the first one
'   released ownership.
'
' WHY THIS EXISTS
'   Covers DEMO_FastMode_EndPreservingError for a caller with no operation
'   error, and the release of ownership by the first End (#70).
'
' INPUTS
'   Scenario
'     Scenario name (S28_CleanupOnly); it prefixes every check name and no
'     sheet is added
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies the baseline and arms the probe with a Cursor restoration fault
'   - Calls DEMO_FastMode_Begin through DEMO_CT_CallBegin and checks that it
'     raised nothing
'   - Clears the error variables and calls DEMO_FastMode_EndPreservingError;
'     checks that the restoration failure (ERR_FM_END, SRC_FM_END) becomes the
'     caller's error and that only Cursor still holds its fast-mode value
'   - Calls DEMO_FastMode_End through DEMO_CT_CallEnd again and checks that it
'     raises nothing and reaches no further write
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_FastMode_Begin and DEMO_FastMode_End, through DEMO_CT_CallBegin and
'     DEMO_CT_CallEnd
'   - DEMO_FastMode_EndPreservingError
'   - DEMO_InternalCleanupProbeBegin, tDEMOFastModeState
'   - Harness helpers: DEMO_CT_AppStateText, DEMO_CT_ApplyBaseline,
'     DEMO_CT_CallBegin, DEMO_CT_CallEnd, DEMO_CT_CheckError,
'     DEMO_CT_CheckFastModeProbe, DEMO_CT_CheckNoError, DEMO_CT_CheckText,
'     DEMO_CT_ExpectedState, DEMO_CT_RestoreFailureText
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_FastModeCleanupOnly"

    Dim State               As tDEMOFastModeState   'Fast-mode scope under test
    Dim FailuresBefore      As Long                 'Failure count at scenario start
    Dim RaisedNumber        As Long                 'Error reaching the caller
    Dim RaisedSource        As String               'Its source
    Dim RaisedDescription   As String               'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        DEMO_CT_ApplyBaseline
        DEMO_InternalCleanupProbeBegin FM_CURSOR * FAULT_FM_RESTORE_UNIT

        DEMO_CT_CallBegin State, RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckNoError Scenario & ".Begin.NoError", RaisedNumber, RaisedSource, RaisedDescription

        RaisedNumber = 0
        RaisedSource = vbNullString
        RaisedDescription = vbNullString

'------------------------------------------------------------------------------
' ACT AND ASSERT
'------------------------------------------------------------------------------
        DEMO_FastMode_EndPreservingError State, RaisedNumber, RaisedSource, RaisedDescription

        DEMO_CT_CheckError Scenario & ".Error", ERR_FM_END, SRC_FM_END, _
                           DESC_FM_END & DEMO_CT_RestoreFailureText(FM_CURSOR), _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckText Scenario & ".State", DEMO_CT_ExpectedState(FM_CURSOR), DEMO_CT_AppStateText()

    'A second End owns nothing and writes nothing
        DEMO_CT_CallEnd State, RaisedNumber, RaisedSource, RaisedDescription

        DEMO_CT_CheckNoError Scenario & ".SecondEnd.NoError", RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckFastModeProbe Scenario & ".Probe", 5, 5

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_FormulaBarPolicy( _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                        CHECK FORMULA BAR IS NOT OWNED
'------------------------------------------------------------------------------
' PURPOSE
'   S29: fast mode does not own DisplayFormulaBar. A change made inside a
'   fast-mode scope, as the template makes it, survives End, while the five
'   owned settings are restored.
'
' WHY THIS EXISTS
'   Covers the ownership rule of the fast-mode scope: DisplayFormulaBar is not
'   one of the five settings it restores, because the template changes it
'   inside the scope on purpose (#70).
'
' INPUTS
'   Scenario
'     Scenario name (S29_FormulaBarPolicy); it prefixes every check name and no
'     sheet is added
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies the baseline, reads the entry state and DisplayFormulaBar and
'     arms the probe with FAULT_NONE
'   - Calls DEMO_FastMode_Begin through DEMO_CT_CallBegin, then writes the
'     opposite DisplayFormulaBar value
'   - Calls DEMO_FastMode_End through DEMO_CT_CallEnd and checks that it raised
'     nothing, that DisplayFormulaBar kept the changed value and that the five
'     owned settings are back at their entry values
'   - On exit, writes DisplayFormulaBar back when it was changed
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario. The write-back of DisplayFormulaBar on exit runs under
'   On Error Resume Next.
'
' DEPENDENCIES
'   - DEMO_FastMode_Begin and DEMO_FastMode_End, through DEMO_CT_CallBegin and
'     DEMO_CT_CallEnd
'   - DEMO_InternalCleanupProbeBegin, tDEMOFastModeState
'   - Application.DisplayFormulaBar
'   - Harness helpers: DEMO_CT_AppStateText, DEMO_CT_ApplyBaseline,
'     DEMO_CT_CallBegin, DEMO_CT_CallEnd, DEMO_CT_Check, DEMO_CT_CheckNoError,
'     DEMO_CT_CheckText
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   The scenario toggles the formula bar of this Excel instance and puts it
'   back on every exit.
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_FormulaBarPolicy"

    Dim State               As tDEMOFastModeState   'Fast-mode scope under test
    Dim EntryText           As String               'Application state on entry
    Dim EntryFormulaBar     As Boolean              'DisplayFormulaBar on entry
    Dim Toggled             As Boolean              'TRUE once the formula bar was toggled
    Dim FailuresBefore      As Long                 'Failure count at scenario start
    Dim RaisedNumber        As Long                 'Error reaching the caller
    Dim RaisedSource        As String               'Its source
    Dim RaisedDescription   As String               'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        DEMO_CT_ApplyBaseline
        EntryText = DEMO_CT_AppStateText()
        EntryFormulaBar = Application.DisplayFormulaBar

        DEMO_InternalCleanupProbeBegin FAULT_NONE

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallBegin State, RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckNoError Scenario & ".Begin.NoError", RaisedNumber, RaisedSource, RaisedDescription

        Toggled = True
        Application.DisplayFormulaBar = Not EntryFormulaBar

        DEMO_CT_CallEnd State, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckNoError Scenario & ".End.NoError", RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_Check Application.DisplayFormulaBar <> EntryFormulaBar, _
                      Scenario & ".FormulaBarNotOwned", "End changed DisplayFormulaBar"
        DEMO_CT_CheckText Scenario & ".State", EntryText, DEMO_CT_AppStateText()

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        On Error GoTo 0
        If Toggled Then
            On Error Resume Next
            Application.DisplayFormulaBar = EntryFormulaBar
            On Error GoTo 0
        End If
        DEMO_CT_EndScenario Scenario, FailuresBefore
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        DEMO_CT_Fail Scenario & ".Unexpected", DEMO_CT_ErrText(Err.Number, Err.Source, Err.Description)
        Resume SafeExit

End Sub

Private Sub DEMO_CT_FormulaBarFault( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                        CHECK FORMULA BAR WRITE FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   S30: the DisplayFormulaBar write of the template fails inside its guarded
'   body, after its reset. The error reaches the caller once and unchanged,
'   and the formula bar keeps its entry value although the call asked for the
'   opposite one.
'
' WHY THIS EXISTS
'   Covers a failed DisplayFormulaBar write inside the guarded body of
'   DEMO_Sheet_BuildTemplate, after its reset (#70).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; it must be the
'     active workbook
'
'   Scenario
'     Scenario name (S30_FormulaBarFault); it names the sheet and prefixes
'     every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet, reads DisplayFormulaBar and checks that WB is the active
'     workbook
'   - Calls DEMO_Sheet_BuildTemplate through DEMO_CT_CallBuild with a valid
'     layout, ShowFormulaBar set to the opposite of the current value and
'     FAULT_FORMULABAR
'   - Checks the injected formula-bar error, the probe counters (one cleanup
'     pass of the nested reset, one handler entry and one cleanup pass of the
'     template), that the reset ran and that DisplayFormulaBar kept its entry
'     value
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_BuildTemplate, through DEMO_CT_CallBuild
'   - Application.DisplayFormulaBar
'   - Harness helpers: DEMO_CT_BodyRan, DEMO_CT_CallBuild, DEMO_CT_Check,
'     DEMO_CT_CheckError, DEMO_CT_CheckProbe, DEMO_CT_NewSheet
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   The template applies view settings only to the active workbook, so this
'   scenario requires the temporary workbook to be active.
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_FormulaBarFault"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim EntryFormulaBar     As Boolean      'DisplayFormulaBar on entry
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        EntryFormulaBar = Application.DisplayFormulaBar

        DEMO_CT_Check WB Is ActiveWorkbook, Scenario & ".Setup.Active", _
                      "the temporary workbook is not active, so the template skips its view settings"

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallBuild WB, Scenario, VALID_CONTENT, VALID_HIDE_ROWS, Not EntryFormulaBar, _
                          FAULT_FORMULABAR, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_FORMULABAR, SRC_FORMULABAR, DESC_FORMULABAR, _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 1, 0, 0, 1, 1
        DEMO_CT_Check DEMO_CT_BodyRan(WS), Scenario & ".ResetRan", "the template did not reset the sheet first"
        DEMO_CT_Check Application.DisplayFormulaBar = EntryFormulaBar, _
                      Scenario & ".FormulaBarUnchanged", "the failed write changed DisplayFormulaBar"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_CheckBoxForms( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                     CHECK FORMS CHECK BOX READ AND WRITE
'------------------------------------------------------------------------------
' PURPOSE
'   S31: DEMO_CB_TrySetState writes True and False to a Forms check box, and
'   DEMO_CB_TryGetState reads both states back. Each write is read back
'   through the Forms object model and each read follows a direct write, so
'   neither helper checks the other.
'
' WHY THIS EXISTS
'   Covers DEMO_CB_TrySetState and DEMO_CB_TryGetState on a real Forms check
'   box, each direction checked against the Forms object model rather than
'   against the other helper (#73).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S31_CheckBoxForms); it names the sheet and prefixes every
'     check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet with a Forms check box named CB_TARGET, set to xlOff
'   - Writes True and False through DEMO_CB_TrySetState and reads
'     ControlFormat.Value back after each
'   - Writes xlOn and xlOff through ControlFormat.Value and reads each through
'     DEMO_CB_TryGetState
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_CB_TrySetState and DEMO_CB_TryGetState, through DEMO_CT_CheckSet and
'     DEMO_CT_CheckGet
'   - Shape.ControlFormat.Value
'   - Harness helpers: DEMO_CT_AddFormsControl, DEMO_CT_CheckGet,
'     DEMO_CT_CheckLong, DEMO_CT_CheckSet, DEMO_CT_NewSheet
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-11-14 - Added for #73.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_CheckBoxForms"

    Dim WS              As Worksheet    'Scenario sheet
    Dim Shp             As Shape        'Forms check box
    Dim FailuresBefore  As Long         'Failure count at scenario start

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        Set Shp = DEMO_CT_AddFormsControl(WS, xlCheckBox, CB_TARGET, 10)
        Shp.ControlFormat.Value = xlOff

'------------------------------------------------------------------------------
' ACT AND ASSERT
'------------------------------------------------------------------------------
    'Write through the helper; read back through the object model
        DEMO_CT_CheckSet Scenario & ".Write.True", WS, CB_TARGET, True, True, vbNullString
        DEMO_CT_CheckLong Scenario & ".Write.True.Readback", xlOn, Shp.ControlFormat.Value
        DEMO_CT_CheckSet Scenario & ".Write.False", WS, CB_TARGET, False, True, vbNullString
        DEMO_CT_CheckLong Scenario & ".Write.False.Readback", xlOff, Shp.ControlFormat.Value

    'Write through the object model; read through the helper
        Shp.ControlFormat.Value = xlOn
        DEMO_CT_CheckGet Scenario & ".Read.True", WS, CB_TARGET, True, True, vbNullString
        Shp.ControlFormat.Value = xlOff
        DEMO_CT_CheckGet Scenario & ".Read.False", WS, CB_TARGET, True, False, vbNullString

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_CheckBoxActiveX( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                    CHECK ACTIVEX CHECK BOX READ AND WRITE
'------------------------------------------------------------------------------
' PURPOSE
'   S32: the same reads and writes on an ActiveX check box. Its worksheet
'   shape has the same name as its OLEObject; a lookup that refused every
'   non-Forms shape would never reach the OLEObject.
'
' WHY THIS EXISTS
'   Covers the ActiveX branch of the check-box helpers, whose OLEObject shares
'   its name with a worksheet shape that is not a Forms control (#73).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S32_CheckBoxActiveX); it names the sheet and prefixes
'     every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet with an ActiveX check box named CB_TARGET, set to False,
'     and checks that its worksheet shape is an OLE control object
'   - Writes True and False through DEMO_CB_TrySetState and reads the control's
'     Value back after each
'   - Writes True and False through the control and reads each through
'     DEMO_CB_TryGetState
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_CB_TrySetState and DEMO_CB_TryGetState, through DEMO_CT_CheckSet and
'     DEMO_CT_CheckGet
'   - OLEObject.Object.Value, Shape.Type
'   - Harness helpers: DEMO_CT_AddActiveX, DEMO_CT_CheckGet, DEMO_CT_CheckLong,
'     DEMO_CT_CheckSet, DEMO_CT_CheckText, DEMO_CT_NewSheet, DEMO_CT_ValueText
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   Creating the control needs ActiveX controls to be enabled in the Trust
'   Center; when they are not, the scenario fails and says so.
'
' HISTORY
'   2026-11-14 - Added for #73.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_CheckBoxActiveX"

    Dim WS              As Worksheet    'Scenario sheet
    Dim CheckBoxOle     As OLEObject    'ActiveX check box
    Dim FailuresBefore  As Long         'Failure count at scenario start

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        Set CheckBoxOle = DEMO_CT_AddActiveX(WS, PROGID_CHECKBOX, CB_TARGET, 10)
        CheckBoxOle.Object.Value = False

        DEMO_CT_CheckLong Scenario & ".Setup.SameNameShape", msoOLEControlObject, WS.Shapes(CB_TARGET).Type

'------------------------------------------------------------------------------
' ACT AND ASSERT
'------------------------------------------------------------------------------
    'Write through the helper; read back through the control
        DEMO_CT_CheckSet Scenario & ".Write.True", WS, CB_TARGET, True, True, vbNullString
        DEMO_CT_CheckText Scenario & ".Write.True.Readback", CStr(True), DEMO_CT_ValueText(CheckBoxOle.Object.Value)
        DEMO_CT_CheckSet Scenario & ".Write.False", WS, CB_TARGET, False, True, vbNullString
        DEMO_CT_CheckText Scenario & ".Write.False.Readback", CStr(False), DEMO_CT_ValueText(CheckBoxOle.Object.Value)

    'Write through the control; read through the helper
        CheckBoxOle.Object.Value = True
        DEMO_CT_CheckGet Scenario & ".Read.True", WS, CB_TARGET, True, True, vbNullString
        CheckBoxOle.Object.Value = False
        DEMO_CT_CheckGet Scenario & ".Read.False", WS, CB_TARGET, True, False, vbNullString

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_CheckBoxRefusals( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                CHECK CHECK BOX HELPERS REFUSE OTHER CONTROLS
'------------------------------------------------------------------------------
' PURPOSE
'   S33: both helpers refuse, with their diagnostic, a plain shape, a Forms
'   button, an ActiveX command button, a missing name and a blank name.
'
' WHY THIS EXISTS
'   Covers the refusals of the check-box helpers: each must return False with
'   its diagnostic for anything that is not a check box (#73).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S33_CheckBoxRefusals); it names the sheet and prefixes
'     every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet with a plain rectangle, a Forms button and an ActiveX
'     command button
'   - Calls DEMO_CB_TryGetState and DEMO_CB_TrySetState for each of them, for a
'     name that does not exist and for a blank name
'   - Checks that every call returns False with the expected message
'     (MSG_NOT_CONTROL, MSG_FORMS_NOT_CHECKBOX, MSG_ACTIVEX_NOT_CHECKBOX,
'     MSG_NOT_FOUND or MSG_BLANK_NAME)
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_CB_TrySetState and DEMO_CB_TryGetState, through DEMO_CT_CheckSet and
'     DEMO_CT_CheckGet
'   - Shapes.AddShape
'   - Harness helpers: DEMO_CT_AddActiveX, DEMO_CT_AddFormsControl,
'     DEMO_CT_CheckGet, DEMO_CT_CheckSet, DEMO_CT_NewSheet
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-11-14 - Added for #73.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_CheckBoxRefusals"

    Dim WS              As Worksheet    'Scenario sheet
    Dim Shp             As Shape        'Plain shape
    Dim FailuresBefore  As Long         'Failure count at scenario start

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        Set Shp = WS.Shapes.AddShape(msoShapeRectangle, 10, 10, 60, 18)
        Shp.Name = SHAPE_PLAIN
        DEMO_CT_AddFormsControl WS, xlButtonControl, BUTTON_FORMS, 40
        DEMO_CT_AddActiveX WS, PROGID_BUTTON, BUTTON_ACTIVEX, 70

'------------------------------------------------------------------------------
' ACT AND ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckGet Scenario & ".Shape.Get", WS, SHAPE_PLAIN, False, False, MSG_NOT_CONTROL
        DEMO_CT_CheckSet Scenario & ".Shape.Set", WS, SHAPE_PLAIN, True, False, MSG_NOT_CONTROL
        DEMO_CT_CheckGet Scenario & ".FormsButton.Get", WS, BUTTON_FORMS, False, False, MSG_FORMS_NOT_CHECKBOX
        DEMO_CT_CheckSet Scenario & ".FormsButton.Set", WS, BUTTON_FORMS, True, False, MSG_FORMS_NOT_CHECKBOX
        DEMO_CT_CheckGet Scenario & ".ActiveXButton.Get", WS, BUTTON_ACTIVEX, False, False, MSG_ACTIVEX_NOT_CHECKBOX
        DEMO_CT_CheckSet Scenario & ".ActiveXButton.Set", WS, BUTTON_ACTIVEX, True, False, MSG_ACTIVEX_NOT_CHECKBOX
        DEMO_CT_CheckGet Scenario & ".Missing.Get", WS, CB_MISSING, False, False, MSG_NOT_FOUND
        DEMO_CT_CheckSet Scenario & ".Missing.Set", WS, CB_MISSING, True, False, MSG_NOT_FOUND
        DEMO_CT_CheckGet Scenario & ".Blank.Get", WS, " ", False, False, MSG_BLANK_NAME
        DEMO_CT_CheckSet Scenario & ".Blank.Set", WS, " ", True, False, MSG_BLANK_NAME

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_CheckBoxMixed( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                         CHECK MIXED CHECK BOX STATE
'------------------------------------------------------------------------------
' PURPOSE
'   S34: a mixed Forms check box (xlMixed) and a mixed ActiveX check box
'   (Value Null) are refused on read with the mixed-state diagnostic, and a
'   write replaces the mixed state with a definite one.
'
' WHY THIS EXISTS
'   Covers the mixed state of both check-box kinds, which the helpers refuse to
'   read as checked or unchecked (#73).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S34_CheckBoxMixed); it names the sheet and prefixes every
'     check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet with a Forms check box set to xlMixed and an ActiveX check
'     box with TripleState on and Value Null, and checks both setups
'   - Reads both through DEMO_CB_TryGetState and checks that each is refused
'     with MSG_MIXED
'   - Writes False to the Forms box and True to the ActiveX box through
'     DEMO_CB_TrySetState and checks the readback of each
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_CB_TrySetState and DEMO_CB_TryGetState, through DEMO_CT_CheckSet and
'     DEMO_CT_CheckGet
'   - Shape.ControlFormat.Value, OLEObject.Object.Value and TripleState
'   - Harness helpers: DEMO_CT_AddActiveX, DEMO_CT_AddFormsControl,
'     DEMO_CT_CheckGet, DEMO_CT_CheckLong, DEMO_CT_CheckSet, DEMO_CT_CheckText,
'     DEMO_CT_NewSheet, DEMO_CT_ValueText
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-11-14 - Added for #73.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_CheckBoxMixed"

    Dim WS              As Worksheet    'Scenario sheet
    Dim Shp             As Shape        'Forms check box
    Dim CheckBoxOle     As OLEObject    'ActiveX check box
    Dim FailuresBefore  As Long         'Failure count at scenario start

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
        Set Shp = DEMO_CT_AddFormsControl(WS, xlCheckBox, CB_FORMS_MIXED, 10)
        Shp.ControlFormat.Value = xlMixed
        Set CheckBoxOle = DEMO_CT_AddActiveX(WS, PROGID_CHECKBOX, CB_ACTIVEX_MIXED, 40)
        CheckBoxOle.Object.TripleState = True
        CheckBoxOle.Object.Value = Null

        DEMO_CT_CheckLong Scenario & ".Setup.FormsMixed", xlMixed, Shp.ControlFormat.Value
        DEMO_CT_CheckText Scenario & ".Setup.ActiveXNull", "Null", DEMO_CT_ValueText(CheckBoxOle.Object.Value)

'------------------------------------------------------------------------------
' ACT AND ASSERT
'------------------------------------------------------------------------------
    'A mixed state is refused on read
        DEMO_CT_CheckGet Scenario & ".Forms.Get", WS, CB_FORMS_MIXED, False, False, MSG_MIXED
        DEMO_CT_CheckGet Scenario & ".ActiveX.Get", WS, CB_ACTIVEX_MIXED, False, False, MSG_MIXED

    'A write replaces it
        DEMO_CT_CheckSet Scenario & ".Forms.Set", WS, CB_FORMS_MIXED, False, True, vbNullString
        DEMO_CT_CheckLong Scenario & ".Forms.Readback", xlOff, Shp.ControlFormat.Value
        DEMO_CT_CheckSet Scenario & ".ActiveX.Set", WS, CB_ACTIVEX_MIXED, True, True, vbNullString
        DEMO_CT_CheckText Scenario & ".ActiveX.Readback", CStr(True), DEMO_CT_ValueText(CheckBoxOle.Object.Value)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_BuildInvalidLayout( _
    ByVal WB As Workbook, _
    ByVal Scenario As String, _
    ByVal ContentColumns As String, _
    ByVal HideRowsFrom As Long, _
    ByVal ExpectedNumber As Long, _
    ByVal ExpectedDescription As String, _
    ByVal NeedsGrid As Boolean)
'
'------------------------------------------------------------------------------
'                       CHECK INVALID LAYOUT IS REFUSED
'------------------------------------------------------------------------------
' PURPOSE
'   S35-S40: an invalid ContentColumns or HideRowsFrom is refused before the
'   template resets anything. The existing sheet keeps its cell contents,
'   shape, table, column width and hidden row, and the workbook keeps its
'   sheet count.
'
' WHY THIS EXISTS
'   Covers the layout validation of DEMO_Sheet_BuildTemplate: an invalid
'   ContentColumns or HideRowsFrom must be refused before the template resets
'   or creates anything (#74).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S35 to S40); it names the populated sheet the template is
'     pointed at and prefixes every check name
'
'   ContentColumns
'     The ContentColumns value under test
'
'   HideRowsFrom
'     The HideRowsFrom value under test
'
'   ExpectedNumber
'     The error number the template must raise
'
'   ExpectedDescription
'     The error description the template must raise
'
'   NeedsGrid
'     FALSE for a check that needs no workbook: it raises before the template's
'     handler is armed, so no probe site is reached. TRUE for a check against
'     the worksheet's last row or column: it raises inside the guarded body,
'     once, before the reset.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds a populated sheet (DEMO_CT_NewPopulatedSheet), and records its text
'     and the sheet count
'   - Calls DEMO_Sheet_BuildTemplate through DEMO_CT_CallBuild with
'     ContentColumns, HideRowsFrom and no fault armed
'   - Checks the error against ExpectedNumber, SRC_BUILD and
'     ExpectedDescription, and the probe: one handler entry and one cleanup
'     pass of the template when NeedsGrid, none otherwise
'   - Checks the sheet text and the sheet count are unchanged
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_BuildTemplate, through DEMO_CT_CallBuild
'   - Workbook.Sheets
'   - Harness helpers: DEMO_CT_CallBuild, DEMO_CT_CheckError,
'     DEMO_CT_CheckLong, DEMO_CT_CheckProbe, DEMO_CT_CheckText,
'     DEMO_CT_NewPopulatedSheet, DEMO_CT_SheetText
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_BuildInvalidLayout"

    Dim WS                  As Worksheet    'Existing populated sheet
    Dim EntryText           As String       'Sheet contents on entry
    Dim SheetsBefore        As Long         'Sheet count before the call
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewPopulatedSheet(WB, Scenario)
        EntryText = DEMO_CT_SheetText(WS)
        SheetsBefore = WB.Sheets.Count

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallBuild WB, Scenario, ContentColumns, HideRowsFrom, Application.DisplayFormulaBar, _
                          FAULT_NONE, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ExpectedNumber, SRC_BUILD, ExpectedDescription, _
                           RaisedNumber, RaisedSource, RaisedDescription
        If NeedsGrid Then
            DEMO_CT_CheckProbe Scenario & ".Probe", 0, 0, 0, 0, 1, 1
        Else
            DEMO_CT_CheckProbe Scenario & ".Probe", 0, 0, 0, 0, 0, 0
        End If
        DEMO_CT_CheckText Scenario & ".SheetUntouched", EntryText, DEMO_CT_SheetText(WS)
        DEMO_CT_CheckLong Scenario & ".SheetCount", SheetsBefore, WB.Sheets.Count

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_BuildInvalidName( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                     CHECK INVALID SHEET NAME IS REFUSED
'------------------------------------------------------------------------------
' PURPOSE
'   S41: a sheet name Excel would refuse is rejected before any sheet is
'   created, so the workbook keeps its sheet count.
'
' WHY THIS EXISTS
'   Covers the sheet-name check of DEMO_Sheet_BuildTemplate: a name Excel would
'   refuse must be rejected before any sheet is created (#74).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S41_InvalidName); it prefixes every check name. The sheet
'     name passed to the template is NAME_INVALID, and no sheet is added
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Records the sheet count
'   - Calls DEMO_Sheet_BuildTemplate through DEMO_CT_CallBuild with
'     NAME_INVALID as the sheet name, a valid layout and no fault armed
'   - Checks ERR_NAME_INVALID from SRC_BUILD with DESC_NAME_INVALID, that no
'     probe site was reached and that the sheet count is unchanged
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_BuildTemplate, through DEMO_CT_CallBuild
'   - Workbook.Sheets
'   - Harness helpers: DEMO_CT_CallBuild, DEMO_CT_CheckError,
'     DEMO_CT_CheckLong, DEMO_CT_CheckProbe
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_BuildInvalidName"

    Dim SheetsBefore        As Long     'Sheet count before the call
    Dim FailuresBefore      As Long     'Failure count at scenario start
    Dim RaisedNumber        As Long     'Error reaching the caller
    Dim RaisedSource        As String   'Its source
    Dim RaisedDescription   As String   'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        SheetsBefore = WB.Sheets.Count

        DEMO_CT_CallBuild WB, NAME_INVALID, VALID_CONTENT, VALID_HIDE_ROWS, Application.DisplayFormulaBar, _
                          FAULT_NONE, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_NAME_INVALID, SRC_BUILD, DESC_NAME_INVALID, _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 0, 0, 0, 0, 0
        DEMO_CT_CheckLong Scenario & ".SheetCount", SheetsBefore, WB.Sheets.Count

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_BuildNameFault( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                           CHECK SHEET RENAME FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   S42: the rename of a sheet DEMO_Sheet_GetOrCreate has just created fails.
'   The new sheet is deleted, the rename error reaches the caller unchanged,
'   the workbook keeps its sheet count, and the sheet that was active before
'   the call is active again.
'
' WHY THIS EXISTS
'   Covers a failed rename of a worksheet that DEMO_Sheet_GetOrCreate has just
'   created: the new sheet must not be left behind (#74), and the caller must
'   get back the sheet it had active (#225).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S42_NameFault); it is the sheet name the template is asked
'     for and prefixes every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Records the sheet count
'   - Activates the first worksheet, which is not the one Excel picks when the
'     new last worksheet is deleted, and records its name
'   - Calls DEMO_Sheet_BuildTemplate through DEMO_CT_CallBuild with Scenario as
'     the sheet name, a valid layout and FAULT_SHEET_NAME
'   - Checks the injected naming error (ERR_NAME_FAULT, SRC_NAME_FAULT,
'     DESC_NAME_FAULT), one handler entry and one cleanup pass of the template,
'     an unchanged sheet count, no sheet named Scenario and the first
'     worksheet active again
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_BuildTemplate, through DEMO_CT_CallBuild
'   - Workbook.Sheets, Workbook.ActiveSheet
'   - Harness helpers: DEMO_CT_CallBuild, DEMO_CT_Check, DEMO_CT_CheckError,
'     DEMO_CT_CheckLong, DEMO_CT_CheckProbe, DEMO_CT_CheckText,
'     DEMO_CT_SheetExists
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-12-08 - Checks that the entry sheet is active again (#225).
'   2026-11-14 - Added for #74.
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_BuildNameFault"

    Dim SheetsBefore        As Long     'Sheet count before the call
    Dim EntryName           As String   'Name of the sheet active before the call
    Dim FailuresBefore      As Long     'Failure count at scenario start
    Dim RaisedNumber        As Long     'Error reaching the caller
    Dim RaisedSource        As String   'Its source
    Dim RaisedDescription   As String   'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        SheetsBefore = WB.Sheets.Count
        DEMO_CT_Check WB.Worksheets.Count >= 2, Scenario & ".Setup.EntryNotLast", _
                      "the entry sheet must differ from the one Excel activates after a deletion"
        WB.Worksheets(1).Activate
        EntryName = WB.ActiveSheet.Name

        DEMO_CT_CallBuild WB, Scenario, VALID_CONTENT, VALID_HIDE_ROWS, Application.DisplayFormulaBar, _
                          FAULT_SHEET_NAME, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_NAME_FAULT, SRC_NAME_FAULT, DESC_NAME_FAULT, _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 0, 0, 0, 1, 1
        DEMO_CT_CheckLong Scenario & ".SheetCount", SheetsBefore, WB.Sheets.Count
        DEMO_CT_Check Not DEMO_CT_SheetExists(WB, Scenario), Scenario & ".NoNamedSheet", _
                      "a sheet with the requested name exists"
        DEMO_CT_CheckText Scenario & ".EntrySheetActive", EntryName, WB.ActiveSheet.Name

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_BuildChartCollision( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                       CHECK CHART SHEET NAME COLLISION
'------------------------------------------------------------------------------
' PURPOSE
'   S43: the requested name belongs to a chart sheet. The template refuses it
'   before creating or resetting anything; the chart sheet stays and the
'   workbook keeps its sheet count.
'
' WHY THIS EXISTS
'   Covers a requested name held by a chart sheet: the template must refuse it
'   without creating or resetting anything (#74).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S43_ChartCollision); it is the name of the chart sheet the
'     scenario adds and prefixes every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds a chart sheet named Scenario at the end of WB and records the sheet
'     count
'   - Calls DEMO_Sheet_BuildTemplate through DEMO_CT_CallBuild with Scenario as
'     the sheet name, a valid layout and no fault armed
'   - Checks ERR_NAME_TAKEN from SRC_BUILD with DESC_NAME_TAKEN and the name,
'     one handler entry and one cleanup pass of the template, an unchanged
'     sheet count and that the sheet is still the chart sheet
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_BuildTemplate, through DEMO_CT_CallBuild
'   - Workbook.Charts.Add, Workbook.Sheets
'   - Harness helpers: DEMO_CT_CallBuild, DEMO_CT_Check, DEMO_CT_CheckError,
'     DEMO_CT_CheckLong, DEMO_CT_CheckProbe
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_BuildChartCollision"

    Dim ChartSheet          As Chart    'Chart sheet holding the name
    Dim SheetsBefore        As Long     'Sheet count before the call
    Dim FailuresBefore      As Long     'Failure count at scenario start
    Dim RaisedNumber        As Long     'Error reaching the caller
    Dim RaisedSource        As String   'Its source
    Dim RaisedDescription   As String   'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set ChartSheet = WB.Charts.Add(After:=WB.Sheets(WB.Sheets.Count))
        ChartSheet.Name = Scenario
        SheetsBefore = WB.Sheets.Count

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallBuild WB, Scenario, VALID_CONTENT, VALID_HIDE_ROWS, Application.DisplayFormulaBar, _
                          FAULT_NONE, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckError Scenario & ".Error", ERR_NAME_TAKEN, SRC_BUILD, DESC_NAME_TAKEN & Scenario, _
                           RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 0, 0, 0, 1, 1
        DEMO_CT_CheckLong Scenario & ".SheetCount", SheetsBefore, WB.Sheets.Count
        DEMO_CT_Check TypeOf WB.Sheets(Scenario) Is Chart, Scenario & ".ChartKept", _
                      "the sheet with the requested name is no longer the chart sheet"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_BuildValidRebuild( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                         CHECK VALID TEMPLATE REBUILD
'------------------------------------------------------------------------------
' PURPOSE
'   S44: a valid request on the same kind of populated sheet rebuilds it:
'   the reset clears its cells, shape and table, the title band is written,
'   no error is raised and no sheet is added.
'
' WHY THIS EXISTS
'   Covers the success path of DEMO_Sheet_BuildTemplate on a sheet that already
'   holds content: a valid request rebuilds it in place (#74).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S44_ValidRebuild); it names the populated sheet and
'     prefixes every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds a populated sheet (DEMO_CT_NewPopulatedSheet) and records the sheet
'     count
'   - Calls DEMO_Sheet_BuildTemplate through DEMO_CT_CallBuild with a valid
'     layout and no fault armed
'   - Checks no error, one cleanup pass in the reset and in the template and no
'     handler entry, that the reset ran, that no shape or table is left, that
'     B1 holds BUILD_TITLE and that the sheet count is unchanged
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_Sheet_BuildTemplate, through DEMO_CT_CallBuild
'   - Worksheet.Shapes, ListObjects and Range
'   - Harness helpers: DEMO_CT_BodyRan, DEMO_CT_CallBuild, DEMO_CT_Check,
'     DEMO_CT_CheckLong, DEMO_CT_CheckNoError, DEMO_CT_CheckProbe,
'     DEMO_CT_CheckText, DEMO_CT_NewPopulatedSheet
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   DisplayFormulaBar is requested at its current value, so the run leaves
'   the formula bar as it found it.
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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_BuildValidRebuild"

    Dim WS                  As Worksheet    'Existing populated sheet
    Dim SheetsBefore        As Long         'Sheet count before the call
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewPopulatedSheet(WB, Scenario)
        SheetsBefore = WB.Sheets.Count

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallBuild WB, Scenario, VALID_CONTENT, VALID_HIDE_ROWS, Application.DisplayFormulaBar, _
                          FAULT_NONE, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckNoError Scenario & ".NoError", RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 1, 0, 0, 0, 1
        DEMO_CT_Check DEMO_CT_BodyRan(WS), Scenario & ".ResetRan", "the reset did not clear A1"
        DEMO_CT_CheckLong Scenario & ".Shapes", 0, WS.Shapes.Count
        DEMO_CT_CheckLong Scenario & ".Tables", 0, WS.ListObjects.Count
        DEMO_CT_CheckText Scenario & ".Title", BUILD_TITLE, CStr(WS.Range("B1").Value)
        DEMO_CT_CheckLong Scenario & ".SheetCount", SheetsBefore, WB.Sheets.Count

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_ResetManualBreaks( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                    CHECK RESET CLEARS MANUAL PAGE BREAKS
'------------------------------------------------------------------------------
' PURPOSE
'   S45: a default reset of a sheet with a manual row break and a manual
'   column break leaves neither, through one ResetAllPageBreaks call, and
'   leaves the page-break indicators hidden.
'
' WHY THIS EXISTS
'   Covers the page-break handling of DEMO_Sheet_Reset: a default reset must
'   remove manual breaks with one ResetAllPageBreaks call and keep the
'   indicators hidden (#187).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S45_ResetManualBreaks); it names the sheet and prefixes
'     every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet and arranges a manual row break at BREAK_ROW and a manual
'     column break at BREAK_COLUMN through DEMO_CT_ArrangeManualBreaks; a
'     page-layout error there skips the scenario
'   - Checks the host kept both breaks
'   - Calls DEMO_Sheet_Reset through DEMO_CT_CallReset with no password and
'     ReProtectAtEnd=False
'   - Checks no error, one cleanup pass and exactly one ResetAllPageBreaks call
'   - Checks the page-break indicators are hidden, then that both manual breaks
'     are gone
'
' ERROR POLICY
'   Does not raise. A page-layout error (1004) while arranging is recorded as a
'   skip, not a failure. Any other error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario. An error from DEMO_Sheet_Reset,
'   which is captured and checked, is still the failed check
'   "<Scenario>.NoError"
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - DEMO_InternalCleanupProbeCount
'   - Range.PageBreak, Worksheet.DisplayPageBreaks
'   - Harness helpers: DEMO_CT_ArrangeManualBreaks, DEMO_CT_CallReset,
'     DEMO_CT_Check, DEMO_CT_CheckLong, DEMO_CT_CheckNoError,
'     DEMO_CT_CheckProbe, DEMO_CT_NewSheet, DEMO_CT_SkipScenario
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   Setting and reading the breaks makes Excel lay this sheet out through the
'   default printer driver. On Excel 16.0 build 20430, 64-bit, the first
'   read of Range.PageBreak after ResetAllPageBreaks lays the sheet out again
'   and shows the indicators, so they are checked before the breaks are read.
'
' HISTORY
'   2026-11-27 - Reports a page-layout error while arranging as a skip (#199).
'   2026-11-15 - Added for #187.
'   2026-11-17 - Checks the indicators before reading the breaks.
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetManualBreaks"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim RowKept             As Boolean      'The host kept the manual row break
    Dim ColumnKept          As Boolean      'The host kept the manual column break
    Dim LayoutError         As String       'Page-layout error met while arranging
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
    'A page-layout error while arranging is the host's limit, so skip the scenario
        If Not DEMO_CT_ArrangeManualBreaks(WS, True, RowKept, ColumnKept, LayoutError) Then
            DEMO_CT_SkipScenario LayoutError
            GoTo SafeExit
        End If
        DEMO_CT_Check RowKept, Scenario & ".ArrangeRow", _
                      "the host did not keep the manual row break"
        DEMO_CT_Check ColumnKept, Scenario & ".ArrangeColumn", _
                      "the host did not keep the manual column break"

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallReset WS, FAULT_NONE, vbNullString, False, _
                          RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckNoError Scenario & ".NoError", RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 1, 0, 0, 0, 0
        DEMO_CT_CheckLong Scenario & ".ResetAllPageBreaks", 1, _
                          DEMO_InternalCleanupProbeCount(PROBE_PAGE_BREAKS)
    'Check the indicators before reading the breaks: the first PageBreak read
    'after ResetAllPageBreaks lays the sheet out again and shows them
        DEMO_CT_Check Not WS.DisplayPageBreaks, Scenario & ".Hidden", _
                      "the page-break indicators are shown after the reset"
        DEMO_CT_Check WS.Rows(BREAK_ROW).PageBreak <> xlPageBreakManual, Scenario & ".RowBreak", _
                      "the manual row break survived the reset"
        DEMO_CT_Check WS.Columns(BREAK_COLUMN).PageBreak <> xlPageBreakManual, Scenario & ".ColumnBreak", _
                      "the manual column break survived the reset"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_ResetBreakIndicators( _
    ByVal WB As Workbook, _
    ByVal Scenario As String, _
    ByVal Shown As Boolean)
'
'------------------------------------------------------------------------------
'                      CHECK RESET PAGE BREAK INDICATORS
'------------------------------------------------------------------------------
' PURPOSE
'   S46: a default reset of a sheet whose page-break indicators are hidden
'   leaves them hidden. ResetAllPageBreaks can show them (it does on Excel
'   16.0 build 20430, 64-bit), so the reset may write DisplayPageBreaks once;
'   S48 proves that hidden indicators are not written when nothing shows them.
'   S47: when they are shown, the reset writes DisplayPageBreaks once and
'   hides them.
'
' WHY THIS EXISTS
'   Covers the DisplayPageBreaks handling of DEMO_Sheet_Reset: hidden
'   indicators stay hidden, and shown ones are hidden with one write (#187).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S46_BreaksHidden or S47_BreaksShown); it names the sheet
'     and prefixes every check name
'
'   Shown
'     Whether the indicators are shown before the reset
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet; when Shown, sets DisplayPageBreaks to True through
'     DEMO_CT_ArrangeIndicators and expects one write; a page-layout error
'     there skips the scenario
'   - Checks the host kept the setting
'   - Calls DEMO_Sheet_Reset through DEMO_CT_CallReset with no password and
'     ReProtectAtEnd=False
'   - Checks no error, one cleanup pass and the number of DisplayPageBreaks
'     writes: exactly one when Shown, at most one otherwise
'   - Checks the indicators are hidden afterwards
'
' ERROR POLICY
'   Does not raise. A page-layout error (1004) while arranging is recorded as a
'   skip, not a failure. Any other error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario. An error from DEMO_Sheet_Reset,
'   which is captured and checked, is still the failed check
'   "<Scenario>.NoError"
'
' DEPENDENCIES
'   - DEMO_Sheet_Reset, through DEMO_CT_CallReset
'   - DEMO_InternalCleanupProbeCount
'   - Worksheet.DisplayPageBreaks
'   - Harness helpers: DEMO_CT_ArrangeIndicators, DEMO_CT_CallReset,
'     DEMO_CT_Check, DEMO_CT_CheckLong, DEMO_CT_CheckNoError,
'     DEMO_CT_CheckProbe, DEMO_CT_NewSheet, DEMO_CT_SkipScenario
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   None
'
' HISTORY
'   2026-11-27 - Reports a page-layout error while arranging as a skip (#199).
'   2026-11-15 - Added for #187.
'   2026-11-17 - Allows the write that ResetAllPageBreaks makes necessary.
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ResetBreakIndicators"

    Dim WS                  As Worksheet    'Scenario sheet
    Dim Writes              As Long         'DisplayPageBreaks writes expected
    Dim Kept                As Boolean      'The host kept DisplayPageBreaks
    Dim LayoutError         As String       'Page-layout error met while arranging
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
    'A page-layout error while arranging is the host's limit, so skip the scenario
        If Not DEMO_CT_ArrangeIndicators(WS, Shown, Shown, Kept, LayoutError) Then
            DEMO_CT_SkipScenario LayoutError
            GoTo SafeExit
        End If
        If Shown Then
            Writes = 1
        End If
        DEMO_CT_Check Kept, Scenario & ".Arrange", _
                      "the host did not keep DisplayPageBreaks=" & CStr(Shown)

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallReset WS, FAULT_NONE, vbNullString, False, _
                          RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckNoError Scenario & ".NoError", RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 1, 0, 0, 0, 0
        If Shown Then
            DEMO_CT_CheckLong Scenario & ".DisplayWrites", Writes, _
                              DEMO_InternalCleanupProbeCount(PROBE_DISPLAY_BREAKS)
        Else
            DEMO_CT_Check DEMO_InternalCleanupProbeCount(PROBE_DISPLAY_BREAKS) <= 1, _
                          Scenario & ".DisplayWrites", "expected at most 1 write but read " & _
                          CStr(DEMO_InternalCleanupProbeCount(PROBE_DISPLAY_BREAKS))
        End If
        DEMO_CT_Check Not WS.DisplayPageBreaks, Scenario & ".Hidden", _
                      "the page-break indicators are shown after the reset"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_BuildKeepsPageBreaks( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                        CHECK BUILD KEEPS PAGE BREAKS
'------------------------------------------------------------------------------
' PURPOSE
'   S48: a valid rebuild of a sheet with a manual row break and hidden
'   indicators neither calls ResetAllPageBreaks nor writes
'   DisplayPageBreaks, keeps the break and leaves the indicators hidden.
'
' WHY THIS EXISTS
'   Covers the page-break handling of DEMO_Sheet_BuildTemplate: a rebuild must
'   neither call ResetAllPageBreaks nor write DisplayPageBreaks (#187).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the scenario
'     adds its sheet to it
'
'   Scenario
'     Scenario name (S48_BuildKeepsBreaks); it names the sheet and prefixes
'     every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the sheet and arranges a manual row break at BREAK_ROW and hidden
'     page-break indicators through DEMO_CT_ArrangeManualBreaks and
'     DEMO_CT_ArrangeIndicators, and checks the host kept both; a page-layout
'     error there skips the scenario
'   - Calls DEMO_Sheet_BuildTemplate through DEMO_CT_CallBuild with a valid
'     layout and no fault armed
'   - Checks no error, one cleanup pass in the reset and in the template and no
'     handler entry, no ResetAllPageBreaks call and no DisplayPageBreaks write
'   - Checks the reset ran, the indicators are hidden and the manual row break
'     is still there
'
' ERROR POLICY
'   Does not raise. A page-layout error (1004) while arranging is recorded as a
'   skip, not a failure. Any other error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario. An error from DEMO_Sheet_BuildTemplate,
'   which is captured and checked, is still the failed check
'   "<Scenario>.NoError"
'
' DEPENDENCIES
'   - DEMO_Sheet_BuildTemplate, through DEMO_CT_CallBuild
'   - DEMO_InternalCleanupProbeCount
'   - Range.PageBreak, Worksheet.DisplayPageBreaks
'   - Harness helpers: DEMO_CT_ArrangeIndicators, DEMO_CT_ArrangeManualBreaks,
'     DEMO_CT_BodyRan, DEMO_CT_CallBuild, DEMO_CT_Check, DEMO_CT_CheckLong,
'     DEMO_CT_CheckNoError, DEMO_CT_CheckProbe, DEMO_CT_NewSheet,
'     DEMO_CT_SkipScenario
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   Setting and reading the break makes Excel lay this sheet out through the
'   default printer driver; the template itself must not. DisplayFormulaBar
'   is requested at its current value, as in S44.
'
' HISTORY
'   2026-11-27 - Reports a page-layout error while arranging as a skip (#199).
'   2026-11-15 - Added for #187.
'   2026-11-17 - Reads the break before hiding the indicators and checks them
'                before reading the break again, as S45 does.
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_BuildKeepsPageBreaks"

    Dim WS                  As Worksheet    'Existing sheet
    Dim RowKept             As Boolean      'The host kept the manual row break
    Dim ColumnKept          As Boolean      'Not set here; DEMO_CT_ArrangeManualBreaks needs it
    Dim Kept                As Boolean      'The host kept DisplayPageBreaks=False
    Dim LayoutError         As String       'Page-layout error met while arranging
    Dim FailuresBefore      As Long         'Failure count at scenario start
    Dim RaisedNumber        As Long         'Error reaching the caller
    Dim RaisedSource        As String       'Its source
    Dim RaisedDescription   As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

        Set WS = DEMO_CT_NewSheet(WB, Scenario)
    'A page-layout error while arranging is the host's limit, so skip the scenario
        If Not DEMO_CT_ArrangeManualBreaks(WS, False, RowKept, ColumnKept, LayoutError) Then
            DEMO_CT_SkipScenario LayoutError
            GoTo SafeExit
        End If
        DEMO_CT_Check RowKept, Scenario & ".ArrangeRow", _
                      "the host did not keep the manual row break"
        If Not DEMO_CT_ArrangeIndicators(WS, False, True, Kept, LayoutError) Then
            DEMO_CT_SkipScenario LayoutError
            GoTo SafeExit
        End If
        DEMO_CT_Check Kept, Scenario & ".ArrangeHidden", _
                      "the host did not keep DisplayPageBreaks=False"

'------------------------------------------------------------------------------
' ACT
'------------------------------------------------------------------------------
        DEMO_CT_CallBuild WB, Scenario, VALID_CONTENT, VALID_HIDE_ROWS, Application.DisplayFormulaBar, _
                          FAULT_NONE, RaisedNumber, RaisedSource, RaisedDescription

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
        DEMO_CT_CheckNoError Scenario & ".NoError", RaisedNumber, RaisedSource, RaisedDescription
        DEMO_CT_CheckProbe Scenario & ".Probe", 0, 1, 0, 0, 0, 1
        DEMO_CT_CheckLong Scenario & ".ResetAllPageBreaks", 0, _
                          DEMO_InternalCleanupProbeCount(PROBE_PAGE_BREAKS)
        DEMO_CT_CheckLong Scenario & ".DisplayWrites", 0, _
                          DEMO_InternalCleanupProbeCount(PROBE_DISPLAY_BREAKS)
        DEMO_CT_Check DEMO_CT_BodyRan(WS), Scenario & ".ResetRan", "the reset did not clear A1"
        DEMO_CT_Check Not WS.DisplayPageBreaks, Scenario & ".Hidden", _
                      "the page-break indicators are shown after the rebuild"
        DEMO_CT_Check WS.Rows(BREAK_ROW).PageBreak = xlPageBreakManual, Scenario & ".RowBreak", _
                      "the template removed a manual page break"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_LayoutSkipPath( _
    ByVal WB As Workbook, _
    ByVal Scenario As String)
'
'------------------------------------------------------------------------------
'                       CHECK THE PAGE-LAYOUT SKIP PATH
'------------------------------------------------------------------------------
' PURPOSE
'   S49: with a page-layout error (1004) injected where S45 arranges its
'   sheet, S45 is reported as one skip and no failure; with an error of any
'   other number injected there, it is reported as one failure and no skip.
'
' WHY THIS EXISTS
'   A host whose default printer lays sheets out never meets error 1004 in
'   S45-S48, so the skip path would never run there. This scenario runs it on
'   any host, so the report of a host that cannot lay a sheet out can be
'   checked without one (#199).
'
' INPUTS
'   WB
'     The temporary workbook Demo_Test_RunCleanupChecks created; the injected
'     runs add their sheets to it
'
'   Scenario
'     Scenario name (S49_LayoutSkipPath); it prefixes every check name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Runs S45 under DEMO_CT_RunInjected with error 1004 and checks one skip,
'     no failure, and a reason that names the printer driver and the error
'   - Runs S45 under DEMO_CT_RunInjected with error 5 and checks no skip, one
'     failure and no reason
'   - The injected runs print nothing and leave the run's totals as they were
'
' ERROR POLICY
'   Does not raise. An unexpected error is recorded as the failed check
'   "<Scenario>.Unexpected", and the scenario still ends through
'   DEMO_CT_EndScenario
'
' DEPENDENCIES
'   - DEMO_CT_ResetManualBreaks, through DEMO_CT_RunInjected
'   - Harness helpers: DEMO_CT_Check, DEMO_CT_CheckLong, DEMO_CT_CheckText,
'     DEMO_CT_RunInjected
'   - Scenario bookkeeping: DEMO_CT_BeginScenario, DEMO_CT_EndScenario,
'     DEMO_CT_Fail and DEMO_CT_ErrText
'
' NOTES
'   Touches no printer: the error is raised by the arrange helper itself.
'
' HISTORY
'   2026-11-27 - Added for #199.
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_LayoutSkipPath"

    Dim FailuresBefore  As Long     'Failure count at scenario start
    Dim SkipsAdded      As Long     'Skips the injected run added
    Dim FailuresAdded   As Long     'Failures the injected run added
    Dim SkipReason      As String   'Reason the injected run gave for its skip

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ARRANGE
'------------------------------------------------------------------------------
        FailuresBefore = DEMO_CT_BeginScenario()

'------------------------------------------------------------------------------
' ACT AND ASSERT: PAGE-LAYOUT ERROR
'------------------------------------------------------------------------------
        DEMO_CT_RunInjected WB, "S49_InjectedLayout", ERR_PAGE_LAYOUT, _
                            SkipsAdded, FailuresAdded, SkipReason
        DEMO_CT_CheckLong Scenario & ".LayoutSkips", 1, SkipsAdded
        DEMO_CT_CheckLong Scenario & ".LayoutFailures", 0, FailuresAdded
        DEMO_CT_Check InStr(1, SkipReason, MSG_LAYOUT_SKIP, vbBinaryCompare) = 1, _
                      Scenario & ".LayoutReason", "the skip reason is [" & SkipReason & "]"
        DEMO_CT_Check InStr(1, SkipReason, CStr(ERR_PAGE_LAYOUT), vbBinaryCompare) > 0, _
                      Scenario & ".LayoutNumber", "the skip reason does not name error " & _
                      CStr(ERR_PAGE_LAYOUT) & ": [" & SkipReason & "]"

'------------------------------------------------------------------------------
' ACT AND ASSERT: ANY OTHER ERROR
'------------------------------------------------------------------------------
        DEMO_CT_RunInjected WB, "S49_InjectedOther", ERR_LAYOUT_OTHER, _
                            SkipsAdded, FailuresAdded, SkipReason
        DEMO_CT_CheckLong Scenario & ".OtherSkips", 0, SkipsAdded
        DEMO_CT_CheckLong Scenario & ".OtherFailures", 1, FailuresAdded
        DEMO_CT_CheckText Scenario & ".OtherReason", vbNullString, SkipReason

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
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

Private Sub DEMO_CT_RunInjected( _
    ByVal WB As Workbook, _
    ByVal Scenario As String, _
    ByVal FaultNumber As Long, _
    ByRef SkipsAdded As Long, _
    ByRef FailuresAdded As Long, _
    ByRef SkipReason As String)
'
'------------------------------------------------------------------------------
'                    RUN S45 WITH AN INJECTED ARRANGE ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   Runs S45 once with an error injected where it arranges its sheet, reports
'   what that run added to the totals and gives the totals back as they were.
'
' WHY THIS EXISTS
'   S49 must see how a run counts a skip and a failure without those counts,
'   or the lines S45 prints, reaching the report of the real run (#199).
'
' INPUTS
'   WB
'     The temporary workbook; S45 adds its sheet to it
'
'   Scenario
'     Name of the injected run; it names the sheet
'
'   FaultNumber
'     The error number the arrange helpers raise
'
'   SkipsAdded
'     Receives the number of skips the run counted
'
'   FailuresAdded
'     Receives the number of failed checks the run recorded
'
'   SkipReason
'     Receives the reason the run gave for its skip; empty when it did not skip
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Saves the check, failure, scenario and skip totals and the skipped names
'   - Sets the injected error and silences DEMO_CT_Print, runs S45 and clears
'     both on every exit
'   - Reads what the run added, then writes the saved totals back
'
' ERROR POLICY
'   Raises again, after the totals are back, an error that stopped the run;
'   S45 itself does not raise
'
' DEPENDENCIES
'   - DEMO_CT_ResetManualBreaks
'   - The mChecks, mFailures, mScenarios, mScenarioFailures, mSkipped,
'     mSkippedNames, mLastSkipReason, mLayoutFault and mPrintMuted state
'
' NOTES
'   The injected run is a real S45 run on a sheet of its own, with a fault
'   instead of a printer driver; no printer is queried.
'
' HISTORY
'   2026-11-27 - Added for #199.
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_RunInjected"

    Dim SavedChecks             As Long     'Saved mChecks
    Dim SavedFailures           As Long     'Saved mFailures
    Dim SavedScenarios          As Long     'Saved mScenarios
    Dim SavedScenarioFailures   As Long     'Saved mScenarioFailures
    Dim SavedSkipped            As Long     'Saved mSkipped
    Dim SavedSkippedNames       As String   'Saved mSkippedNames
    Dim RaisedNumber            As Long     'Error that stopped the run
    Dim RaisedSource            As String   'Its source
    Dim RaisedDescription       As String   'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        SkipsAdded = 0
        FailuresAdded = 0
        SkipReason = vbNullString

        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' SAVE THE TOTALS
'------------------------------------------------------------------------------
        SavedChecks = mChecks
        SavedFailures = mFailures
        SavedScenarios = mScenarios
        SavedScenarioFailures = mScenarioFailures
        SavedSkipped = mSkipped
        SavedSkippedNames = mSkippedNames
        mLastSkipReason = vbNullString

'------------------------------------------------------------------------------
' RUN WITH THE ERROR INJECTED
'------------------------------------------------------------------------------
        mLayoutFault = FaultNumber
        mPrintMuted = True
        DEMO_CT_ResetManualBreaks WB, Scenario

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        On Error GoTo 0

    'Disarm the injection and the silence whatever happened
        mLayoutFault = 0
        mPrintMuted = False

    'Read what the run added, then give the totals back
        SkipsAdded = mSkipped - SavedSkipped
        FailuresAdded = mFailures - SavedFailures
        SkipReason = mLastSkipReason
        mChecks = SavedChecks
        mFailures = SavedFailures
        mScenarios = SavedScenarios
        mScenarioFailures = SavedScenarioFailures
        mSkipped = SavedSkipped
        mSkippedNames = SavedSkippedNames
        mSkipReason = vbNullString
        mLastSkipReason = vbNullString

    'Report an error that stopped the run itself
        If RaisedNumber <> 0 Then
            Err.Raise RaisedNumber, RaisedSource, RaisedDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error before anything else touches Err
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Resume SafeExit

End Sub

Private Function DEMO_CT_ArrangeManualBreaks( _
    ByVal WS As Worksheet, _
    ByVal WithColumn As Boolean, _
    ByRef RowKept As Boolean, _
    ByRef ColumnKept As Boolean, _
    ByRef LayoutError As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                          ARRANGE MANUAL PAGE BREAKS
'------------------------------------------------------------------------------
' PURPOSE
'   Sets the manual row break at BREAK_ROW and, when asked, the manual column
'   break at BREAK_COLUMN on a scenario sheet, and reads each back. Returns
'   False, with the error text in LayoutError, when Excel could not lay the
'   sheet out for them.
'
' WHY THIS EXISTS
'   Setting and reading a page break makes Excel lay the sheet out through the
'   default printer driver. A driver that cannot do that makes the host raise
'   error 1004. That is a limit of the host, not a defect of the code under
'   test, so S45 and S48 report it as a skip (#199). Only these statements are
'   guarded: an error from the reset or the template stays a failure.
'
' INPUTS
'   WS
'     The scenario sheet
'
'   WithColumn
'     True to set the manual column break as well
'
'   RowKept
'     Receives True when the host read the manual row break back
'
'   ColumnKept
'     Receives True when the host read the manual column break back; it stays
'     False when WithColumn is False
'
'   LayoutError
'     Receives "number | source | description" of the page-layout error, and
'     is empty otherwise
'
' RETURNS
'   Boolean: True when the breaks were set and read, whether or not the host
'   kept them; False when error 1004 stopped the arrangement
'
' BEHAVIOR
'   - Raises the injected error first when mLayoutFault is set (S49)
'   - Sets the manual row break, and the manual column break when WithColumn
'   - Reads each break back into RowKept and ColumnKept
'   - Maps error 1004 to a False result and its text in LayoutError
'
' ERROR POLICY
'   Raises an error of any other number again, after the handler is released,
'   so that the caller records it as an unexpected error
'
' DEPENDENCIES
'   - Range.PageBreak
'   - DEMO_CT_ErrText and the mLayoutFault state
'
' NOTES
'   None
'
' HISTORY
'   2026-11-27 - Added for #199.
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ArrangeManualBreaks"

    Dim RaisedNumber        As Long     'Error that stopped the arrangement
    Dim RaisedSource        As String   'Its source
    Dim RaisedDescription   As String   'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start from the answer for a sheet the host could not arrange
        DEMO_CT_ArrangeManualBreaks = False
        RowKept = False
        ColumnKept = False
        LayoutError = vbNullString

        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' SET THE BREAKS
'------------------------------------------------------------------------------
    'Fail as the host does when S49 injects an error
        If mLayoutFault <> 0 Then
            Err.Raise mLayoutFault, SRC_LAYOUT_FAULT, DESC_LAYOUT_FAULT
        End If

    'Set the manual breaks; each write lays the sheet out through the printer driver
        WS.Rows(BREAK_ROW).PageBreak = xlPageBreakManual
        If WithColumn Then
            WS.Columns(BREAK_COLUMN).PageBreak = xlPageBreakManual
        End If

'------------------------------------------------------------------------------
' READ THE BREAKS BACK
'------------------------------------------------------------------------------
    'Read each break back
        RowKept = (WS.Rows(BREAK_ROW).PageBreak = xlPageBreakManual)
        If WithColumn Then
            ColumnKept = (WS.Columns(BREAK_COLUMN).PageBreak = xlPageBreakManual)
        End If

    'Report a completed arrangement
        DEMO_CT_ArrangeManualBreaks = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'The handler is released before anything is raised again
        On Error GoTo 0

    'A page-layout error is the host's limit; any other error is raised again
        If RaisedNumber = ERR_PAGE_LAYOUT Then
            LayoutError = DEMO_CT_ErrText(RaisedNumber, RaisedSource, RaisedDescription)
        ElseIf RaisedNumber <> 0 Then
            Err.Raise RaisedNumber, RaisedSource, RaisedDescription
        End If

        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error before anything else touches Err
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Resume SafeExit

End Function

Private Function DEMO_CT_ArrangeIndicators( _
    ByVal WS As Worksheet, _
    ByVal Shown As Boolean, _
    ByVal WriteIt As Boolean, _
    ByRef Kept As Boolean, _
    ByRef LayoutError As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                        ARRANGE PAGE-BREAK INDICATORS
'------------------------------------------------------------------------------
' PURPOSE
'   Sets DisplayPageBreaks on a scenario sheet to Shown when asked, and reads
'   it back. Returns False, with the error text in LayoutError, when Excel
'   could not lay the sheet out for it.
'
' WHY THIS EXISTS
'   Writing DisplayPageBreaks makes Excel lay the sheet out through the
'   default printer driver, and a driver that cannot do that makes the host
'   raise error 1004. That is a limit of the host, not a defect of the code
'   under test, so S46-S48 report it as a skip (#199). Only these statements
'   are guarded: an error from the reset or the template stays a failure.
'
' INPUTS
'   WS
'     The scenario sheet
'
'   Shown
'     The value the indicators are expected to hold
'
'   WriteIt
'     True to write Shown first; False to read the sheet as it is
'
'   Kept
'     Receives True when DisplayPageBreaks reads Shown
'
'   LayoutError
'     Receives "number | source | description" of the page-layout error, and
'     is empty otherwise
'
' RETURNS
'   Boolean: True when the setting was written (when asked) and read, whether
'   or not the host kept it; False when error 1004 stopped the arrangement
'
' BEHAVIOR
'   - Raises the injected error first when mLayoutFault is set (S49)
'   - Writes DisplayPageBreaks when WriteIt, then reads it back into Kept
'   - Maps error 1004 to a False result and its text in LayoutError
'
' ERROR POLICY
'   Raises an error of any other number again, after the handler is released,
'   so that the caller records it as an unexpected error
'
' DEPENDENCIES
'   - Worksheet.DisplayPageBreaks
'   - DEMO_CT_ErrText and the mLayoutFault state
'
' NOTES
'   None
'
' HISTORY
'   2026-11-27 - Added for #199.
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ArrangeIndicators"

    Dim RaisedNumber        As Long     'Error that stopped the arrangement
    Dim RaisedSource        As String   'Its source
    Dim RaisedDescription   As String   'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start from the answer for a sheet the host could not arrange
        DEMO_CT_ArrangeIndicators = False
        Kept = False
        LayoutError = vbNullString

        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' SET AND READ THE INDICATORS
'------------------------------------------------------------------------------
    'Fail as the host does when S49 injects an error
        If mLayoutFault <> 0 Then
            Err.Raise mLayoutFault, SRC_LAYOUT_FAULT, DESC_LAYOUT_FAULT
        End If

    'Write the setting when asked, then read it back
        If WriteIt Then
            WS.DisplayPageBreaks = Shown
        End If
        Kept = (WS.DisplayPageBreaks = Shown)

    'Report a completed arrangement
        DEMO_CT_ArrangeIndicators = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'The handler is released before anything is raised again
        On Error GoTo 0

    'A page-layout error is the host's limit; any other error is raised again
        If RaisedNumber = ERR_PAGE_LAYOUT Then
            LayoutError = DEMO_CT_ErrText(RaisedNumber, RaisedSource, RaisedDescription)
        ElseIf RaisedNumber <> 0 Then
            Err.Raise RaisedNumber, RaisedSource, RaisedDescription
        End If

        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error before anything else touches Err
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Resume SafeExit

End Function

Private Sub DEMO_CT_CallReset( _
    ByVal Target As Variant, _
    ByVal FaultMask As Long, _
    ByVal Password As String, _
    ByVal ReProtect As Boolean, _
    ByRef RaisedNumber As Long, _
    ByRef RaisedSource As String, _
    ByRef RaisedDescription As String)
'
'------------------------------------------------------------------------------
'                       CALL RESET WITH THE PROBE ARMED
'------------------------------------------------------------------------------
' PURPOSE
'   Calls DEMO_Sheet_Reset once with the probe armed and returns the error
'   that reached the caller, if any.
'
' BEHAVIOR
'   - Arms the probe with FaultMask, makes one call, captures Err immediately
'     and disarms the probe whatever happened
'   - Every other reset option keeps its default
'
' ERROR POLICY
'   Does not raise
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CALL
'------------------------------------------------------------------------------
        DEMO_InternalCleanupProbeBegin FaultMask

        On Error Resume Next
        DEMO_Sheet_Reset WS_In:=Target, ProtectPassword:=Password, ReProtectAtEnd:=ReProtect
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description
        Err.Clear
        On Error GoTo 0

        DEMO_InternalCleanupProbeEnd

End Sub

Private Sub DEMO_CT_CallBuild( _
    ByVal WB As Workbook, _
    ByVal SheetName As String, _
    ByVal ContentColumns As String, _
    ByVal HideRowsFrom As Long, _
    ByVal ShowFormulaBar As Boolean, _
    ByVal FaultMask As Long, _
    ByRef RaisedNumber As Long, _
    ByRef RaisedSource As String, _
    ByRef RaisedDescription As String)
'
'------------------------------------------------------------------------------
'                   CALL BUILD TEMPLATE WITH THE PROBE ARMED
'------------------------------------------------------------------------------
' PURPOSE
'   Calls DEMO_Sheet_BuildTemplate once for SheetName in WB with the probe
'   armed, and returns the error that reached the caller.
'
' INPUTS
'   ContentColumns / HideRowsFrom / ShowFormulaBar
'     Passed to the template; every other argument keeps its default, and
'     the title is BUILD_TITLE
'
'   FaultMask
'     The one-shot faults to arm for this call
'
' ERROR POLICY
'   Does not raise
'
' HISTORY
'   2026-11-14 - Layout, formula-bar and fault arguments (#70).
'   2026-11-06
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CALL
'------------------------------------------------------------------------------
        DEMO_InternalCleanupProbeBegin FaultMask

        On Error Resume Next
        DEMO_Sheet_BuildTemplate WS_Name:=SheetName, Title:=BUILD_TITLE, TargetWorkbook:=WB, _
            ContentColumns:=ContentColumns, HideRowsFrom:=HideRowsFrom, ShowFormulaBar:=ShowFormulaBar
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description
        Err.Clear
        On Error GoTo 0

        DEMO_InternalCleanupProbeEnd

End Sub

Private Sub DEMO_CT_CallBegin( _
    ByRef State As tDEMOFastModeState, _
    ByRef RaisedNumber As Long, _
    ByRef RaisedSource As String, _
    ByRef RaisedDescription As String)
'
'------------------------------------------------------------------------------
'                             CALL FAST MODE BEGIN
'------------------------------------------------------------------------------
' PURPOSE
'   Calls DEMO_FastMode_Begin once and returns the error that reached the
'   caller, if any. The probe is armed by the scenario, not here, so that its
'   counters cover Begin and End together.
'
' ERROR POLICY
'   Does not raise
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        On Error Resume Next
            DEMO_FastMode_Begin State
            RaisedNumber = Err.Number
            RaisedSource = Err.Source
            RaisedDescription = Err.Description
            Err.Clear
        On Error GoTo 0

End Sub

Private Sub DEMO_CT_CallEnd( _
    ByRef State As tDEMOFastModeState, _
    ByRef RaisedNumber As Long, _
    ByRef RaisedSource As String, _
    ByRef RaisedDescription As String)
'
'------------------------------------------------------------------------------
'                              CALL FAST MODE END
'------------------------------------------------------------------------------
' PURPOSE
'   Calls DEMO_FastMode_End once and returns the error that reached the
'   caller, if any.
'
' ERROR POLICY
'   Does not raise
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        On Error Resume Next
            DEMO_FastMode_End State
            RaisedNumber = Err.Number
            RaisedSource = Err.Source
            RaisedDescription = Err.Description
            Err.Clear
        On Error GoTo 0

End Sub

Private Sub DEMO_CT_CaptureSession()

'
'------------------------------------------------------------------------------
'                           CAPTURE SESSION SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Records the Application settings the fast-mode scenarios change, so the
'   runner can put them back on every exit, and chooses the baseline
'   calculation mode.
'
' BEHAVIOR
'   The baseline keeps the session's calculation mode unless it is manual,
'   the fast-mode value; then it uses automatic calculation, so that a
'   restoration is observable.
'
' ERROR POLICY
'   Raises errors normally
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        mSessionScreenUpdating = Application.ScreenUpdating
        mSessionEnableEvents = Application.EnableEvents
        mSessionDisplayAlerts = Application.DisplayAlerts
        mSessionCalculation = Application.Calculation
        mSessionCursor = Application.Cursor
        mSessionFormulaBar = Application.DisplayFormulaBar

        If mSessionCalculation = xlCalculationManual Then
            mBaselineCalculation = xlCalculationAutomatic
        Else
            mBaselineCalculation = mSessionCalculation
        End If

        mSessionCaptured = True

End Sub

Private Function DEMO_CT_RestoreSession() As String

'
'------------------------------------------------------------------------------
'                           RESTORE SESSION SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Writes back the Application settings DEMO_CT_CaptureSession recorded,
'   each in its own guarded attempt.
'
' WHY THIS EXISTS
'   The runner must put the Application settings back on every exit, and one
'   failed write must not stop the others. The returned text lets
'   Demo_Test_RunCleanupChecks report the failure as a failed check (#70).
'
' INPUTS
'   None
'
' RETURNS
'   String
'     Empty when every write succeeded or nothing was captured; otherwise
'     one "<Setting>: <number> | <source> | <description>" entry per failure
'
' BEHAVIOR
'   - Returns at once with an empty string when nothing was captured
'   - Writes Cursor, Calculation, DisplayAlerts, EnableEvents,
'     DisplayFormulaBar and ScreenUpdating back, in that order, each under On
'     Error Resume Next
'   - Appends each failed write to the result through DEMO_CT_AddFailure
'   - Marks the session as not captured
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   - Application.Cursor, Calculation, DisplayAlerts, EnableEvents,
'     DisplayFormulaBar and ScreenUpdating
'   - DEMO_CT_AddFailure, and the mSession* values that DEMO_CT_CaptureSession
'     recorded
'
' NOTES
'   The Resume Next scope opened for the writes runs to the end of the
'   function.
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_RestoreSession"

    Dim Failures        As String   'Collected failures
    Dim FailNumber      As Long     'Error number of one write
    Dim FailSource      As String   'Error source of one write
    Dim FailDescription As String   'Error description of one write

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
        If Not mSessionCaptured Then Exit Function

        On Error Resume Next

        Err.Clear
        Application.Cursor = mSessionCursor
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        Failures = DEMO_CT_AddFailure(Failures, "Cursor", FailNumber, FailSource, FailDescription)

        Err.Clear
        Application.Calculation = mSessionCalculation
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        Failures = DEMO_CT_AddFailure(Failures, "Calculation", FailNumber, FailSource, FailDescription)

        Err.Clear
        Application.DisplayAlerts = mSessionDisplayAlerts
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        Failures = DEMO_CT_AddFailure(Failures, "DisplayAlerts", FailNumber, FailSource, FailDescription)

        Err.Clear
        Application.EnableEvents = mSessionEnableEvents
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        Failures = DEMO_CT_AddFailure(Failures, "EnableEvents", FailNumber, FailSource, FailDescription)

        Err.Clear
        Application.DisplayFormulaBar = mSessionFormulaBar
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        Failures = DEMO_CT_AddFailure(Failures, "DisplayFormulaBar", FailNumber, FailSource, FailDescription)

        Err.Clear
        Application.ScreenUpdating = mSessionScreenUpdating
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        Failures = DEMO_CT_AddFailure(Failures, "ScreenUpdating", FailNumber, FailSource, FailDescription)

        Err.Clear
        On Error GoTo 0

        mSessionCaptured = False
        DEMO_CT_RestoreSession = Failures

End Function

Private Function DEMO_CT_AddFailure( _
    ByVal Failures As String, _
    ByVal Setting As String, _
    ByVal FailNumber As Long, _
    ByVal FailSource As String, _
    ByVal FailDescription As String) _
    As String
'
'------------------------------------------------------------------------------
'                           APPEND ONE FAILED WRITE
'------------------------------------------------------------------------------
' PURPOSE
'   Appends one failed write to a failure list; returns the list unchanged
'   when FailNumber is 0.
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        If FailNumber = 0 Then
            DEMO_CT_AddFailure = Failures
        Else
            If Len(Failures) > 0 Then
                Failures = Failures & " || "
            End If
            DEMO_CT_AddFailure = Failures & Setting & ": " & _
                DEMO_CT_ErrText(FailNumber, FailSource, FailDescription)
        End If

End Function

Private Sub DEMO_CT_ApplyBaseline()

'
'------------------------------------------------------------------------------
'                         APPLY THE FAST MODE BASELINE
'------------------------------------------------------------------------------
' PURPOSE
'   Sets the five fast-mode settings to the baseline every fast-mode scenario
'   starts from. Each baseline value differs from the fast-mode value, and
'   the cursor differs from xlDefault too, so a restoration to a fixed value
'   instead of the entry value is detected.
'
' ERROR POLICY
'   Raises errors normally
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.DisplayAlerts = True
        Application.Calculation = mBaselineCalculation
        Application.Cursor = BASELINE_CURSOR

End Sub

Private Function DEMO_CT_AppStateText() As String

'
'------------------------------------------------------------------------------
'                          READ THE APPLICATION STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the five fast-mode settings back from Excel as one text.
'
' ERROR POLICY
'   Raises errors normally
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        DEMO_CT_AppStateText = DEMO_CT_StateText(Application.ScreenUpdating, _
                                                 Application.EnableEvents, _
                                                 Application.DisplayAlerts, _
                                                 Application.Calculation, _
                                                 Application.Cursor)

End Function

Private Function DEMO_CT_ExpectedState( _
    ByVal FastSettings As Long) _
    As String
'
'------------------------------------------------------------------------------
'                        BUILD THE EXPECTED STATE TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the expected state text: the settings in FastSettings hold their
'   fast-mode value, every other setting its baseline value.
'
' WHY THIS EXISTS
'   A scenario compares the state read from Excel with the state it expects.
'   Building the expectation from FM_* bits lets each scenario name only the
'   settings that hold their fast-mode value (#70).
'
' INPUTS
'   FastSettings
'     FM_* bits of the settings expected at their fast-mode value; 0 for none
'     and FM_ALL for all five
'
' RETURNS
'   String in the DEMO_CT_StateText format.
'
' BEHAVIOR
'   - For a setting whose bit is set, takes its fast-mode value: False for
'     ScreenUpdating, EnableEvents and DisplayAlerts, xlCalculationManual for
'     Calculation and xlWait for Cursor
'   - For a setting whose bit is clear, takes the baseline value: True,
'     mBaselineCalculation and BASELINE_CURSOR
'   - Formats the five values through DEMO_CT_StateText
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   DEMO_CT_StateText; mBaselineCalculation and the FM_* and BASELINE_CURSOR
'   constants
'
' NOTES
'   None
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ExpectedState"

    Dim WantScreenUpdating  As Boolean  'Expected ScreenUpdating
    Dim WantEnableEvents    As Boolean  'Expected EnableEvents
    Dim WantDisplayAlerts   As Boolean  'Expected DisplayAlerts
    Dim WantCalculation     As Long     'Expected Calculation
    Dim WantCursor          As Long     'Expected Cursor

'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
        WantScreenUpdating = ((FastSettings And FM_SCREENUPDATING) = 0)
        WantEnableEvents = ((FastSettings And FM_ENABLEEVENTS) = 0)
        WantDisplayAlerts = ((FastSettings And FM_DISPLAYALERTS) = 0)

        If (FastSettings And FM_CALCULATION) <> 0 Then
            WantCalculation = xlCalculationManual
        Else
            WantCalculation = mBaselineCalculation
        End If

        If (FastSettings And FM_CURSOR) <> 0 Then
            WantCursor = xlWait
        Else
            WantCursor = BASELINE_CURSOR
        End If

        DEMO_CT_ExpectedState = DEMO_CT_StateText(WantScreenUpdating, WantEnableEvents, WantDisplayAlerts, _
                                                  WantCalculation, WantCursor)

End Function

Private Function DEMO_CT_StateText( _
    ByVal ScreenUpdatingValue As Boolean, _
    ByVal EnableEventsValue As Boolean, _
    ByVal DisplayAlertsValue As Boolean, _
    ByVal CalculationValue As Long, _
    ByVal CursorValue As Long) _
    As String
'
'------------------------------------------------------------------------------
'                       FORMAT THE FIVE SETTINGS AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Formats the five fast-mode settings for comparison and evidence lines.
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        DEMO_CT_StateText = "ScreenUpdating=" & CStr(ScreenUpdatingValue) & _
                            " EnableEvents=" & CStr(EnableEventsValue) & _
                            " DisplayAlerts=" & CStr(DisplayAlertsValue) & _
                            " Calculation=" & CStr(CalculationValue) & _
                            " Cursor=" & CStr(CursorValue)

End Function

Private Function DEMO_CT_SettingName( _
    ByVal Setting As Long) _
    As String
'
'------------------------------------------------------------------------------
'                          NAME ONE FAST MODE SETTING
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Application property name of one FM_* bit, as M_DEMO_BUILDER
'   writes it into its diagnostics.
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        Select Case Setting
            Case FM_SCREENUPDATING
                DEMO_CT_SettingName = "ScreenUpdating"
            Case FM_ENABLEEVENTS
                DEMO_CT_SettingName = "EnableEvents"
            Case FM_DISPLAYALERTS
                DEMO_CT_SettingName = "DisplayAlerts"
            Case FM_CALCULATION
                DEMO_CT_SettingName = "Calculation"
            Case FM_CURSOR
                DEMO_CT_SettingName = "Cursor"
            Case Else
                DEMO_CT_SettingName = "Setting " & CStr(Setting)
        End Select

End Function

Private Function DEMO_CT_RestoreFailureText( _
    ByVal Setting As Long) _
    As String
'
'------------------------------------------------------------------------------
'                       FORMAT ONE RESTORE FAILURE ENTRY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the failure entry M_DEMO_BUILDER writes for an injected
'   restoration fault of one setting.
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        DEMO_CT_RestoreFailureText = DEMO_CT_SettingName(Setting) & ": " & _
            DEMO_CT_ErrText(ERR_FM_RESTORE, SRC_FM_RESTORE, _
                            DESC_FM_RESTORE & DEMO_CT_SettingName(Setting) & ".")

End Function

Private Sub DEMO_CT_CheckFastModeProbe( _
    ByVal CheckName As String, _
    ByVal EntryWrites As Long, _
    ByVal RestoreWrites As Long)
'
'------------------------------------------------------------------------------
'                       CHECK THE FAST MODE WRITE COUNTS
'------------------------------------------------------------------------------
' PURPOSE
'   Checks how many fast-mode entry and restoration writes were reached since
'   the probe was armed, failed ones included.
'
' HISTORY
'   2026-11-14 - Added for #70.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        DEMO_CT_CheckText CheckName, _
            "entry=" & CStr(EntryWrites) & " restore=" & CStr(RestoreWrites), _
            "entry=" & CStr(DEMO_InternalCleanupProbeCount(PROBE_FM_ENTRY)) & _
            " restore=" & CStr(DEMO_InternalCleanupProbeCount(PROBE_FM_RESTORE))

End Sub

Private Function DEMO_CT_AddFormsControl( _
    ByVal WS As Worksheet, _
    ByVal ControlType As XlFormControl, _
    ByVal ControlName As String, _
    ByVal TopPos As Double) _
    As Shape
'
'------------------------------------------------------------------------------
'                             ADD A FORMS CONTROL
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a named Forms control to a scenario sheet.
'
' ERROR POLICY
'   Raises errors normally
'
' HISTORY
'   2026-11-14 - Added for #73.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_AddFormsControl"

    Dim Shp As Shape    'New control

'------------------------------------------------------------------------------
' CREATE
'------------------------------------------------------------------------------
        Set Shp = WS.Shapes.AddFormControl(ControlType, 200, TopPos, 80, 18)
        Shp.Name = ControlName

        Set DEMO_CT_AddFormsControl = Shp

End Function

Private Function DEMO_CT_AddActiveX( _
    ByVal WS As Worksheet, _
    ByVal ClassName As String, _
    ByVal ControlName As String, _
    ByVal TopPos As Double) _
    As OLEObject
'
'------------------------------------------------------------------------------
'                            ADD AN ACTIVEX CONTROL
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a named ActiveX control to a scenario sheet of the temporary
'   workbook. The control lives in that workbook, not in this VBA project.
'
' WHY THIS EXISTS
'   The ActiveX scenarios S32 to S34 need controls in the temporary workbook.
'   This gives them one creation path whose failure message names the Trust
'   Center as the likely cause (#73).
'
' INPUTS
'   WS
'     The scenario sheet that receives the control
'
'   ClassName
'     ProgID of the control, such as PROGID_CHECKBOX or PROGID_BUTTON
'
'   ControlName
'     Name given to the control and to its worksheet shape
'
'   TopPos
'     Top position in points; Left is 300 and the size is 80 by 18
'
' RETURNS
'   OLEObject: the new control, named ControlName.
'
' BEHAVIOR
'   - Adds the OLE object under On Error Resume Next and keeps the error number
'     and description of the Add call
'   - Raises ERR_ACTIVEX_SETUP with PROC_ACTIVEX_SETUP as the source when the
'     Add call failed or returned nothing
'   - Names the control and returns it
'
' ERROR POLICY
'   Raises vbObjectError + 2197 with Excel's error when the control cannot be
'   created, for example because ActiveX controls are disabled in the Trust
'   Center
'
' DEPENDENCIES
'   - Worksheet.OLEObjects.Add, OLEObject.Name
'   - ERR_ACTIVEX_SETUP and PROC_ACTIVEX_SETUP
'
' NOTES
'   The Resume Next scope covers only the Add call and the capture of its
'   error: On Error GoTo 0 closes it before the check, so the Err.Raise and
'   the naming statement raise to the caller.
'
' HISTORY
'   2026-12-07 - NOTES corrected: the Resume Next scope ends after the Add
'                call (#213).
'   2026-11-14 - Added for #73.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_AddActiveX"

    Dim NewOle          As OLEObject    'New control
    Dim AddNumber       As Long         'Error of the Add call
    Dim AddDescription  As String       'Its description

'------------------------------------------------------------------------------
' CREATE
'------------------------------------------------------------------------------
        On Error Resume Next
        Set NewOle = WS.OLEObjects.Add(ClassType:=ClassName, Left:=300, Top:=TopPos, _
                                       Width:=80, Height:=18)
        AddNumber = Err.Number
        AddDescription = Err.Description
        Err.Clear
        On Error GoTo 0

        If AddNumber <> 0 Or NewOle Is Nothing Then
            Err.Raise ERR_ACTIVEX_SETUP, PROC_ACTIVEX_SETUP, _
                      "Could not create the ActiveX control " & ClassName & " (" & CStr(AddNumber) & ": " & _
                      AddDescription & "). ActiveX controls may be disabled in the Trust Center."
        End If

        NewOle.Name = ControlName

        Set DEMO_CT_AddActiveX = NewOle

End Function

Private Sub DEMO_CT_CheckGet( _
    ByVal CheckName As String, _
    ByVal WS As Worksheet, _
    ByVal ControlName As String, _
    ByVal ExpectedResult As Boolean, _
    ByVal ExpectedChecked As Boolean, _
    ByVal ExpectedFailMsg As String)
'
'------------------------------------------------------------------------------
'                       CHECK THE CHECK BOX READ HELPER
'------------------------------------------------------------------------------
' PURPOSE
'   Calls DEMO_CB_TryGetState once and checks its result, the state it
'   returned and its diagnostic.
'
' HISTORY
'   2026-11-14 - Added for #73.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_CheckGet"

    Dim Result      As Boolean  'Return value
    Dim IsChecked   As Boolean  'State returned
    Dim FailMsg     As String   'Diagnostic returned

'------------------------------------------------------------------------------
' CALL AND CHECK
'------------------------------------------------------------------------------
        Result = DEMO_CB_TryGetState(WS, ControlName, IsChecked, FailMsg)

        DEMO_CT_CheckText CheckName, _
            "result=" & CStr(ExpectedResult) & " checked=" & CStr(ExpectedChecked) & _
            " message=[" & ExpectedFailMsg & "]", _
            "result=" & CStr(Result) & " checked=" & CStr(IsChecked) & " message=[" & FailMsg & "]"

End Sub

Private Sub DEMO_CT_CheckSet( _
    ByVal CheckName As String, _
    ByVal WS As Worksheet, _
    ByVal ControlName As String, _
    ByVal Value As Boolean, _
    ByVal ExpectedResult As Boolean, _
    ByVal ExpectedFailMsg As String)
'
'------------------------------------------------------------------------------
'                       CHECK THE CHECK BOX WRITE HELPER
'------------------------------------------------------------------------------
' PURPOSE
'   Calls DEMO_CB_TrySetState once and checks its result and diagnostic.
'
' HISTORY
'   2026-11-14 - Added for #73.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_CheckSet"

    Dim Result  As Boolean  'Return value
    Dim FailMsg As String   'Diagnostic returned

'------------------------------------------------------------------------------
' CALL AND CHECK
'------------------------------------------------------------------------------
        Result = DEMO_CB_TrySetState(WS, ControlName, Value, FailMsg)

        DEMO_CT_CheckText CheckName, _
            "result=" & CStr(ExpectedResult) & " message=[" & ExpectedFailMsg & "]", _
            "result=" & CStr(Result) & " message=[" & FailMsg & "]"

End Sub

Private Function DEMO_CT_ValueText( _
    ByVal Value As Variant) _
    As String
'
'------------------------------------------------------------------------------
'                            FORMAT A CONTROL VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Formats a control value for comparison: "Null" for Null, otherwise its
'   text.
'
' HISTORY
'   2026-11-14 - Added for #73.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        If IsNull(Value) Then
            DEMO_CT_ValueText = "Null"
        Else
            DEMO_CT_ValueText = CStr(Value)
        End If

End Function

Private Function DEMO_CT_NewPopulatedSheet( _
    ByVal WB As Workbook, _
    ByVal SheetName As String) _
    As Worksheet
'
'------------------------------------------------------------------------------
'                        ADD A POPULATED SCENARIO SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a scenario sheet with content a reset would destroy: the A1 marker,
'   a two-row table on D5:E7, a rectangle, a wider column C and a hidden
'   row 10.
'
' ERROR POLICY
'   Raises errors normally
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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_NewPopulatedSheet"

    Dim WS  As Worksheet    'New sheet

'------------------------------------------------------------------------------
' CREATE
'------------------------------------------------------------------------------
        Set WS = DEMO_CT_NewSheet(WB, SheetName)

        WS.Range("D5:E5").Value = Array("Key", "Value")
        WS.Range("D6:E6").Value = Array("a", 1)
        WS.Range("D7:E7").Value = Array("b", 2)
        WS.ListObjects.Add SourceType:=xlSrcRange, Source:=WS.Range("D5:E7"), XlListObjectHasHeaders:=xlYes

        WS.Shapes.AddShape(msoShapeRectangle, 300, 10, 60, 18).Name = SHAPE_PLAIN
        WS.Columns(3).ColumnWidth = 13
        WS.Rows(10).Hidden = True

        Set DEMO_CT_NewPopulatedSheet = WS

End Function

Private Function DEMO_CT_SheetText( _
    ByVal WS As Worksheet) _
    As String
'
'------------------------------------------------------------------------------
'                          DESCRIBE A POPULATED SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Describes what DEMO_CT_NewPopulatedSheet put on a sheet, for an
'   unchanged-sheet comparison.
'
' ERROR POLICY
'   Raises errors normally
'
' HISTORY
'   2026-11-14 - Added for #74.
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

        DEMO_CT_SheetText = "A1=" & CStr(WS.Range("A1").Value) & _
                            " D6=" & CStr(WS.Range("D6").Value) & _
                            " E7=" & CStr(WS.Range("E7").Value) & _
                            " shapes=" & CStr(WS.Shapes.Count) & _
                            " tables=" & CStr(WS.ListObjects.Count) & _
                            " widthC=" & CStr(WS.Columns(3).ColumnWidth) & _
                            " row10hidden=" & CStr(WS.Rows(10).Hidden)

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_SelectorOneHot"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_SelectorMixed"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_SelectorKept"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_SelectorClosedWindow"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_CheckKept"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ReadStates"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_TryReadElement"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ApplyStates"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_RecordWindows"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_RestoreWindows"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ReadSelection"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_WriteSelection"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_SheetExists"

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

Private Function DEMO_CT_NewSheet( _
    ByVal WB As Workbook, _
    ByVal SheetName As String) _
    As Worksheet
'
'------------------------------------------------------------------------------
'                             ADD A SCENARIO SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Adds an unprotected scenario sheet to the temporary workbook, with the
'   body marker in A1.
'
' ERROR POLICY
'   Raises errors normally
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_NewSheet"

    Dim WS  As Worksheet    'New sheet

'------------------------------------------------------------------------------
' CREATE
'------------------------------------------------------------------------------
        Set WS = WB.Worksheets.Add(After:=WB.Worksheets(WB.Worksheets.Count))
        WS.Name = SheetName
        WS.Range("A1").Value = BODY_MARKER

        Set DEMO_CT_NewSheet = WS

End Function

Private Sub DEMO_CT_Protect( _
    ByVal WS As Worksheet, _
    ByVal Options As String, _
    ByVal SelectionPolicy As Long)
'
'------------------------------------------------------------------------------
'                           PROTECT A SCENARIO SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Protects WS with PROTECT_PASSWORD, the fifteen options of an option
'   string, and the given EnableSelection.
'
' WHY THIS EXISTS
'   The reset scenarios need a sheet protected with a known set of fifteen
'   options and a known EnableSelection, so that the readback after the reset
'   has something to compare with (#71).
'
' INPUTS
'   WS
'     The scenario sheet to protect
'
'   Options
'     Fifteen characters, "1" meaning True, in the order of OPTION_NAMES
'
'   SelectionPolicy
'     EnableSelection value to set after Protect
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Calls Worksheet.Protect with PROTECT_PASSWORD and the fifteen options,
'     each taken from Options by DEMO_CT_Option
'   - Sets EnableSelection to SelectionPolicy
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - Worksheet.Protect and Worksheet.EnableSelection
'   - DEMO_CT_Option and PROTECT_PASSWORD
'
' NOTES
'   None
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PROTECT
'------------------------------------------------------------------------------
        WS.Protect Password:=PROTECT_PASSWORD, _
            DrawingObjects:=DEMO_CT_Option(Options, 1), _
            Contents:=DEMO_CT_Option(Options, 2), _
            Scenarios:=DEMO_CT_Option(Options, 3), _
            UserInterfaceOnly:=DEMO_CT_Option(Options, 4), _
            AllowFormattingCells:=DEMO_CT_Option(Options, 5), _
            AllowFormattingColumns:=DEMO_CT_Option(Options, 6), _
            AllowFormattingRows:=DEMO_CT_Option(Options, 7), _
            AllowInsertingColumns:=DEMO_CT_Option(Options, 8), _
            AllowInsertingRows:=DEMO_CT_Option(Options, 9), _
            AllowInsertingHyperlinks:=DEMO_CT_Option(Options, 10), _
            AllowDeletingColumns:=DEMO_CT_Option(Options, 11), _
            AllowDeletingRows:=DEMO_CT_Option(Options, 12), _
            AllowSorting:=DEMO_CT_Option(Options, 13), _
            AllowFiltering:=DEMO_CT_Option(Options, 14), _
            AllowUsingPivotTables:=DEMO_CT_Option(Options, 15)

        WS.EnableSelection = SelectionPolicy

End Sub

Private Function DEMO_CT_Option( _
    ByVal Options As String, _
    ByVal Index As Long) _
    As Boolean
'
'------------------------------------------------------------------------------
'                             READ ONE OPTION FLAG
'------------------------------------------------------------------------------
' PURPOSE
'   Returns option Index (1 to 15) of an option string.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_Option = (Mid$(Options, Index, 1) = "1")

End Function

Private Function DEMO_CT_ReadOptions( _
    ByVal WS As Worksheet) _
    As String
'
'------------------------------------------------------------------------------
'                        READ THE PROTECT OPTIONS BACK
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the fifteen Protect options back from Excel as an option string.
'   UserInterfaceOnly is read through ProtectionMode.
'
' WHY THIS EXISTS
'   The readback after a reset needs the options as Excel holds them, in the
'   same string form DEMO_CT_Protect takes, so that entry and exit can be
'   compared as text (#71).
'
' INPUTS
'   WS
'     The scenario sheet to read
'
' RETURNS
'   String of OPTION_COUNT characters, "1" for True and "0" for False, in the
'   order of OPTION_NAMES.
'
' BEHAVIOR
'   - Reads ProtectDrawingObjects, ProtectContents, ProtectScenarios and
'     ProtectionMode
'   - Reads the eleven Allow* options of Worksheet.Protection
'   - Appends each as one character through DEMO_CT_Bit
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - Worksheet.ProtectDrawingObjects, ProtectContents, ProtectScenarios,
'     ProtectionMode and Protection
'   - DEMO_CT_Bit
'
' NOTES
'   UserInterfaceOnly is read through ProtectionMode, so it reflects the
'   current session only.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_ReadOptions"

    Dim OptionText  As String   'Option string being built

'------------------------------------------------------------------------------
' READ BACK
'------------------------------------------------------------------------------
        OptionText = DEMO_CT_Bit(WS.ProtectDrawingObjects) & _
               DEMO_CT_Bit(WS.ProtectContents) & _
               DEMO_CT_Bit(WS.ProtectScenarios) & _
               DEMO_CT_Bit(WS.ProtectionMode)

        With WS.Protection
            OptionText = OptionText & _
                   DEMO_CT_Bit(.AllowFormattingCells) & _
                   DEMO_CT_Bit(.AllowFormattingColumns) & _
                   DEMO_CT_Bit(.AllowFormattingRows) & _
                   DEMO_CT_Bit(.AllowInsertingColumns) & _
                   DEMO_CT_Bit(.AllowInsertingRows) & _
                   DEMO_CT_Bit(.AllowInsertingHyperlinks) & _
                   DEMO_CT_Bit(.AllowDeletingColumns) & _
                   DEMO_CT_Bit(.AllowDeletingRows) & _
                   DEMO_CT_Bit(.AllowSorting) & _
                   DEMO_CT_Bit(.AllowFiltering) & _
                   DEMO_CT_Bit(.AllowUsingPivotTables)
        End With

        DEMO_CT_ReadOptions = OptionText

End Function

Private Function DEMO_CT_Bit( _
    ByVal Value As Boolean) _
    As String
'
'------------------------------------------------------------------------------
'                         FORMAT A BOOLEAN AS ONE BIT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns "1" for True and "0" for False.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_Bit = IIf(Value, "1", "0")

End Function

Private Function DEMO_CT_IsProtected( _
    ByVal WS As Worksheet) _
    As Boolean
'
'------------------------------------------------------------------------------
'                          TEST FOR SHEET PROTECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when any of the three protection kinds is active, the test
'   DEMO_Sheet_Reset itself uses.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_IsProtected = WS.ProtectContents Or WS.ProtectDrawingObjects Or WS.ProtectScenarios

End Function

Private Function DEMO_CT_BodyRan( _
    ByVal WS As Worksheet) _
    As Boolean
'
'------------------------------------------------------------------------------
'                         TEST THAT THE RESET BODY RAN
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the reset body cleared the A1 marker.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_BodyRan = IsEmpty(WS.Range("A1").Value)

End Function

Private Function DEMO_CT_CountText( _
    ByVal Haystack As String, _
    ByVal Fragment As String) _
    As Long
'
'------------------------------------------------------------------------------
'                         COUNT OCCURRENCES IN A TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the occurrences of Fragment in Haystack, without a loop.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_CountText = (Len(Haystack) - Len(Replace(Haystack, Fragment, vbNullString))) \ Len(Fragment)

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
'   Formats an error as "number | source | description", the form
'   DEMO_Sheet_Reset uses in its cleanup diagnostics.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_ErrText = CStr(Number) & " | " & Source & " | " & Description

End Function

Private Function DEMO_CT_BeginScenario() As Long

'
'------------------------------------------------------------------------------
'                               START A SCENARIO
'------------------------------------------------------------------------------
' PURPOSE
'   Counts a scenario, clears its skip reason and returns the failure count at
'   its start.
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

        mScenarios = mScenarios + 1
        mSkipReason = vbNullString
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
'   Disarms the probe and prints the scenario result line: FAIL when a check
'   failed, SKIP when the scenario was skipped and nothing failed, otherwise
'   PASS.
'
' ERROR POLICY
'   Does not raise, so it is safe at SafeExit
'
' HISTORY
'   2026-11-27 - SKIP line (#199).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

        On Error Resume Next
            DEMO_InternalCleanupProbeEnd
        On Error GoTo 0

        If mFailures <> FailuresBefore Then
            mScenarioFailures = mScenarioFailures + 1
            DEMO_CT_Print "  FAIL " & Scenario & " (" & CStr(mFailures - FailuresBefore) & " check(s) failed)"
        ElseIf Len(mSkipReason) > 0 Then
            DEMO_CT_RecordSkip Scenario
        Else
            DEMO_CT_Print "  PASS " & Scenario
        End If

End Sub

Private Sub DEMO_CT_SkipScenario(ByVal LayoutError As String)

'
'------------------------------------------------------------------------------
'                         MARK THE SCENARIO AS SKIPPED
'------------------------------------------------------------------------------
' PURPOSE
'   Records that the running scenario could not arrange its sheet because of a
'   page-layout error, so that DEMO_CT_EndScenario reports it as a skip and
'   not as a pass (#199).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

        mSkipReason = MSG_LAYOUT_SKIP & " (" & LayoutError & ")"

End Sub

Private Sub DEMO_CT_RecordSkip(ByVal Scenario As String)

'
'------------------------------------------------------------------------------
'                            COUNT AND PRINT A SKIP
'------------------------------------------------------------------------------
' PURPOSE
'   Counts a skipped scenario, keeps its name for the summary and prints its
'   SKIP line with the reason (#199).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

        mSkipped = mSkipped + 1
        If Len(mSkippedNames) > 0 Then mSkippedNames = mSkippedNames & ", "
        mSkippedNames = mSkippedNames & Scenario
        mLastSkipReason = mSkipReason
        DEMO_CT_Print "  SKIP " & Scenario & ": " & mSkipReason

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
'   2026-11-27 - Silent while an injected S49 run is counted apart (#199).
'   2026-11-16 - Added for the scripted Excel checks (#197).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

        If mPrintMuted Then Exit Sub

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_LogSinkWrite"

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
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_LogSinkEncode"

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

Private Sub DEMO_CT_CheckLong( _
    ByVal CheckName As String, _
    ByVal Expected As Long, _
    ByVal Actual As Long)
'
'------------------------------------------------------------------------------
'                       CHECK THAT TWO NUMBERS ARE EQUAL
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that two numbers are equal.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_Check Expected = Actual, CheckName, _
                      "expected " & CStr(Expected) & " but read " & CStr(Actual)

End Sub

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

Private Sub DEMO_CT_CheckNoError( _
    ByVal CheckName As String, _
    ByVal Number As Long, _
    ByVal Source As String, _
    ByVal Description As String)
'
'------------------------------------------------------------------------------
'                    CHECK THAT NO ERROR REACHED THE CALLER
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that no error reached the caller.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_Check Number = 0, CheckName, _
                      "unexpected error " & DEMO_CT_ErrText(Number, Source, Description)

End Sub

Private Sub DEMO_CT_CheckError( _
    ByVal CheckName As String, _
    ByVal ExpectedNumber As Long, _
    ByVal ExpectedSource As String, _
    ByVal ExpectedDescription As String, _
    ByVal Number As Long, _
    ByVal Source As String, _
    ByVal Description As String)
'
'------------------------------------------------------------------------------
'                   CHECK THE ERROR THAT REACHED THE CALLER
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the number, source and full description of the error that reached
'   the caller. An exact description also proves no cleanup diagnostic was
'   added or repeated beyond the expected text.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_CheckLong CheckName & ".Number", ExpectedNumber, Number
        DEMO_CT_CheckText CheckName & ".Source", ExpectedSource, Source
        DEMO_CT_CheckText CheckName & ".Description", ExpectedDescription, Description

End Sub

Private Sub DEMO_CT_CheckProbe( _
    ByVal CheckName As String, _
    ByVal ResetHandler As Long, _
    ByVal ResetCleanup As Long, _
    ByVal ResetProtect As Long, _
    ByVal ResetSelection As Long, _
    ByVal BuildHandler As Long, _
    ByVal BuildCleanup As Long)
'
'------------------------------------------------------------------------------
'                       CHECK THE CLEANUP PROBE COUNTERS
'------------------------------------------------------------------------------
' PURPOSE
'   Checks all six cleanup probe counters of the last call at once.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_CheckText CheckName, _
            DEMO_CT_ProbeText(ResetHandler, ResetCleanup, ResetProtect, _
                              ResetSelection, BuildHandler, BuildCleanup), _
            DEMO_CT_ProbeText(DEMO_InternalCleanupProbeCount(PROBE_RESET_HANDLER), _
                              DEMO_InternalCleanupProbeCount(PROBE_RESET_CLEANUP), _
                              DEMO_InternalCleanupProbeCount(PROBE_RESET_PROTECT), _
                              DEMO_InternalCleanupProbeCount(PROBE_RESET_SELECTION), _
                              DEMO_InternalCleanupProbeCount(PROBE_BUILD_HANDLER), _
                              DEMO_InternalCleanupProbeCount(PROBE_BUILD_CLEANUP))

End Sub

Private Function DEMO_CT_ProbeText( _
    ByVal ResetHandler As Long, _
    ByVal ResetCleanup As Long, _
    ByVal ResetProtect As Long, _
    ByVal ResetSelection As Long, _
    ByVal BuildHandler As Long, _
    ByVal BuildCleanup As Long) _
    As String
'
'------------------------------------------------------------------------------
'                          FORMAT THE PROBE COUNTERS
'------------------------------------------------------------------------------
' PURPOSE
'   Formats the six probe counters for comparison and failure messages.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

        DEMO_CT_ProbeText = "Reset handler=" & CStr(ResetHandler) & _
                            " cleanup=" & CStr(ResetCleanup) & _
                            " protect=" & CStr(ResetProtect) & _
                            " selection=" & CStr(ResetSelection) & _
                            "; Build handler=" & CStr(BuildHandler) & _
                            " cleanup=" & CStr(BuildCleanup)

End Function

Private Sub DEMO_CT_CheckOptions( _
    ByVal CheckName As String, _
    ByVal Expected As String, _
    ByVal Actual As String)
'
'------------------------------------------------------------------------------
'                     CHECK THAT TWO OPTION STRINGS MATCH
'------------------------------------------------------------------------------
' PURPOSE
'   Checks two option strings and names every option that differs.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_CheckOptions"

    Dim OptionNames As Variant  'The fifteen option names
    Dim Index       As Long     'Option index
    Dim Differences As String   'Differing options

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        OptionNames = Split(OPTION_NAMES, ",")

        For Index = 1 To OPTION_COUNT
            If Mid$(Expected, Index, 1) <> Mid$(Actual, Index, 1) Then
                Differences = Differences & " " & OptionNames(Index - 1) & _
                              "=" & Mid$(Actual, Index, 1) & _
                              " (expected " & Mid$(Expected, Index, 1) & ")"
            End If
        Next Index

        DEMO_CT_Check Len(Differences) = 0 And Len(Actual) = OPTION_COUNT, CheckName, _
                      "options differ:" & Differences & " [expected " & Expected & _
                      ", read " & Actual & "]"

End Sub

Private Sub DEMO_CT_CheckPasswordReapplied( _
    ByVal CheckName As String, _
    ByVal WS As Worksheet)
'
'------------------------------------------------------------------------------
'                     CHECK THAT THE PASSWORD IS REAPPLIED
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that WS is protected and refuses WRONG_PASSWORD, so the reapplied
'   protection carries a password. Leaves WS as it found it when the check
'   passes.
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_CLEANUP_TESTS.DEMO_CT_CheckPasswordReapplied"

    Dim WrongNumber As Long 'Error of the wrong-password unprotect

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        On Error Resume Next
        WS.Unprotect Password:=WRONG_PASSWORD
        WrongNumber = Err.Number
        Err.Clear
        On Error GoTo 0

        DEMO_CT_Check WrongNumber <> 0 And DEMO_CT_IsProtected(WS), CheckName, _
                      "the sheet is unprotected or accepted a wrong password"

End Sub
