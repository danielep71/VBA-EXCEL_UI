Attribute VB_Name = "M_EXCEL_UI_DEMO"

Option Explicit

'
'==============================================================================
' MODULE: M_EXCEL_UI_DEMO
'==============================================================================
' PURPOSE
'   Provide a worksheet-based showcase for the M_EXCEL_UI module, including:
'     - a reproducible demo-sheet builder
'     - selective SHOW / HIDE actions driven by worksheet check boxes, with a
'       chosen window target scope
'     - a read-only column with the current state of every element
'     - preset views, each applying a complete target state
'     - the snapshot lifecycle: capture, restore with a chosen Ribbon policy,
'       and clear
'     - a recovery action that shows every managed element
'     - the structured result of every action, rendered on the sheet
'
' WHY THIS EXISTS
'   A demo workbook is easier to understand, present, and test when users can
'   interact with the M_EXCEL_UI module through worksheet controls rather than
'   by editing VBA calls directly
'
'   This module bridges the demo sheet controls to the public M_EXCEL_UI API
'   and builds the demo surface in a repeatable, presentation-ready way
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Demo_CreateDemoSheet builds the DEMO_UI sheet with its check boxes,
'     state cells, option cells, buttons, result area and notes. Each button
'     runs one of the public Demo_ macros below
'   - Demo_ShowSelectedUI and Demo_HideSelectedUI read the check boxes and
'     the target scope, then apply UI_Show or UI_Hide to the checked elements
'     only, through UI_SetExcelUI_WithResult
'   - Demo_PresetKiosk, Demo_PresetAnalyst and Demo_PresetMinimal apply a
'     complete view, and Demo_ShowAllUI shows every element; none of them
'     reads or writes the check boxes
'   - Demo_SelectAllUI and Demo_ClearAllUI only write the check boxes
'   - Demo_RefreshUIState writes the current state cells and never touches
'     the check boxes
'   - Demo_CaptureUIState, Demo_ResetUIToCapturedState and Demo_ClearSnapshot
'     call the snapshot API; the restore passes the chosen Ribbon policy
'   - Every action that calls the API renders its result in the LAST RESULT
'     area, and every action that can change the UI refreshes the state cells
'
' ERROR POLICY
'   - Demo_CreateDemoSheet raises: an original error keeps its number and
'     source, and a failed fast-mode restoration is appended to it as a
'     "Cleanup failure: " line or, with no original error, raised itself
'   - Every other public action does NOT raise to callers. A failure the API
'     reports is rendered on the sheet; a failure of the demo itself is
'     written to the Immediate Window through Demo_LogFailure
'
' DEPENDENCIES
'   - M_EXCEL_UI public API: UIVisibility, UIWindowTargetScope,
'     UIRibbonRestorePolicy, UI_SetExcelUI_WithResult,
'     UI_CaptureExcelUIState_WithResult, UI_ResetExcelUIToSnapshot_WithResult,
'     UI_ClearExcelUIStateSnapshot and UI_HasExcelUIStateSnapshot
'   - M_DEMO_BUILDER: DEMO_Sheet_BuildTemplate, DEMO_FastMode_Begin,
'     DEMO_FastMode_EndPreservingError and tDEMOFastModeState,
'     DEMO_Prepare_LabeledInputSection, DEMO_Write_NamedInputRow,
'     DEMO_Write_BandHeader, DEMO_Set_RangeBorder, DEMO_Btn_Add,
'     DEMO_Btn_AddGrid, DEMO_Btn_Macro, DEMO_Btn_PlayFeedback,
'     DEMO_CB_AddForms, DEMO_CB_TryGetState and DEMO_CB_TrySetState
'   - Excel object model: ActiveWindow, Window.hWnd, Application.CommandBars,
'     ExecuteExcel4Macro (Get.ToolBar) and Range.Validation
'   - user32 GetWindowLong[Ptr] and kernel32 SetLastError, declared privately
'     for the title-bar read
'
' NOTES
'   - The state cells describe one window: the window active when the refresh
'     starts. Its Ribbon, Headings, Workbook Tabs, Gridlines and frame are read
'     from it, the title bar through its own Window.hWnd. When another window
'     becomes active during the read, those cells read "Unknown" rather than
'     mixing two windows
'   - The workbook has no open hook: ThisWorkbook holds no code, so opening
'     the saved demo runs nothing and keeps the saved selection (#22)
'   - Missing or misnamed controls are logged to the Immediate Window and
'     treated conservatively: an unreadable check box leaves its element
'     unchanged
'   - Demo_CreateDemoSheet is the canonical builder. Rebuilding the sheet
'     clears the selection
'
' PUBLIC SURFACE
'   - Demo_CreateDemoSheet
'   - Demo_ShowSelectedUI
'   - Demo_HideSelectedUI
'   - Demo_RefreshUIState
'   - Demo_SelectAllUI
'   - Demo_ClearAllUI
'   - Demo_PresetKiosk
'   - Demo_PresetAnalyst
'   - Demo_PresetMinimal
'   - Demo_ShowAllUI
'   - Demo_CaptureUIState
'   - Demo_ResetUIToCapturedState
'   - Demo_ClearSnapshot
'   - Demo_LastResultText
'
' EXPECTED DEMO CHECK BOX NAMES
'   Application-level
'     - chkStatusBar
'     - chkScrollBars
'     - chkFormulaBar
'
'   Active-window
'     - chkRibbon
'     - chkTitleBar
'
'   Window-level
'     - chkHeadings
'     - chkWorkbookTabs
'     - chkGridlines
'
'   The names follow the production scope of each element. On the sheet,
'   chkRibbon sits in the APPLICATION LEVEL section and chkTitleBar in the
'   WINDOW LEVEL section
'
' EXPECTED DEMO SHEET
'   - Worksheet name: DEMO_UI
'
' DEMO SEMANTICS
'   - Checked   => selected for the next SHOW / HIDE action
'   - Unchecked => leave unchanged
'
'   Only SELECT ALL, CLEAR ALL and a rebuild of the sheet change the
'   selection. The state column, the presets, the snapshot actions and the
'   result area never do (#22)
'
' COMPATIBILITY
'   - Supports both Forms check boxes and ActiveX check boxes when reading or
'     writing control state, through DEMO_CB_TryGetState and
'     DEMO_CB_TrySetState of M_DEMO_BUILDER; a mixed check box is treated as
'     unavailable and leaves its UI element unchanged
'   - Relies on the M_EXCEL_UI public API listed under DEPENDENCIES
'
' AUTHOR
'   Daniele Penza
'
' VERSION
'   1.1.3
'
' HISTORY
'   2026-12-17 - The check boxes are only the selection: a read-only state
'                column replaces the sync, the presets apply complete views,
'                every action renders its structured result, SHOW and HIDE
'                take a target scope, restore takes a Ribbon policy, and
'                CLEAR SNAPSHOT and SHOW ALL UI were added (#22).
'   2026-12-13 - The header matches the v1.1.3 behavior: sync replaces the
'                selection, the UI_* calls log their own failures, and the
'                NOTES record the target scope, the non-atomic sync read and
'                the binary boundary (#22, #36).
'   2026-12-10 - Demo_CreateDemoSheet names its button-grid macros through
'                DEMO_Btn_Macro, so every button target is checked statically
'                (#227).
'   2026-12-07 - Demo_CreateDemoSheet plays its click feedback through
'                DEMO_Btn_PlayFeedback, so a failed effect cannot stop the
'                build (#224).
'   2026-11-18 - The title-bar read tests the complete WS_CAPTION mask, so a
'                style with only WS_BORDER or only WS_DLGFRAME is not reported
'                as a visible title bar (#6).
'   2026-11-15 - The title-bar read captures Err.LastDllError right after
'                the WinAPI call; GetLastError is no longer declared (#144).
'   2026-11-14 - Check-box reads and writes moved to M_DEMO_BUILDER, which
'                reaches ActiveX check boxes (#73).
'   2026-11-14 - Demo_CreateDemoSheet keeps fast-mode restoration failures and
'                the entry cursor (#70).
'   2026-11-06 - Header and comments aligned with the code (#114).
'   2026-08-21 - Captured the Err fields before suppressing errors, so the
'                runtime-error text describes the error it was given.
'   2026-08-18 - Reformatted to the project house style. No behavior change.
'
' UPDATED
'   2026-12-17
'==============================================================================

'------------------------------------------------------------------------------
' DEMO CONFIGURATION
'------------------------------------------------------------------------------
    Private Const DEMO_SHEET_NAME   As String = "DEMO_UI"   'Demo worksheet name

    Private Const CB_RIBBON         As String = "chkRibbon"         'Ribbon check box name
    Private Const CB_STATUSBAR      As String = "chkStatusBar"      'StatusBar check box name
    Private Const CB_SCROLLBARS     As String = "chkScrollBars"     'ScrollBars check box name
    Private Const CB_FORMULABAR     As String = "chkFormulaBar"     'FormulaBar check box name
    Private Const CB_HEADINGS       As String = "chkHeadings"       'Headings check box name
    Private Const CB_WORKBOOKTABS   As String = "chkWorkbookTabs"   'WorkbookTabs check box name
    Private Const CB_GRIDLINES      As String = "chkGridlines"      'Gridlines check box name
    Private Const CB_TITLEBAR       As String = "chkTitleBar"       'TitleBar check box name

    'Cells of the read-only state column, one per element
    Private Const STATE_RIBBON          As String = "I5"    'Ribbon state cell
    Private Const STATE_STATUSBAR       As String = "I6"    'StatusBar state cell
    Private Const STATE_SCROLLBARS      As String = "I7"    'ScrollBars state cell
    Private Const STATE_FORMULABAR      As String = "I8"    'FormulaBar state cell
    Private Const STATE_HEADINGS        As String = "I12"   'Headings state cell
    Private Const STATE_WORKBOOKTABS    As String = "I13"   'WorkbookTabs state cell
    Private Const STATE_GRIDLINES       As String = "I14"   'Gridlines state cell
    Private Const STATE_TITLEBAR        As String = "I15"   'TitleBar state cell

    Private Const STATE_VISIBLE As String = "Visible"   'State cell text: shown
    Private Const STATE_HIDDEN  As String = "Hidden"    'State cell text: hidden
    Private Const STATE_UNKNOWN As String = "Unknown"   'State cell text: unreadable

    'Option cells and the hidden cells that list their choices
    Private Const SCOPE_CELL    As String = "H18"       'Target scope choice
    Private Const POLICY_CELL   As String = "H19"       'Ribbon restore policy choice
    Private Const SCOPE_LIST    As String = "$K$5:$K$7" 'Target scope choices
    Private Const POLICY_LIST   As String = "$L$5:$L$7" 'Ribbon policy choices

    Private Const SCOPE_ALL         As String = "All windows"               'UI_TargetAllExcelWindows
    Private Const SCOPE_ACTIVE      As String = "Active window"             'UI_TargetActiveWindow
    Private Const SCOPE_WORKBOOK    As String = "Active workbook windows"   'UI_TargetActiveWorkbookWindows

    Private Const POLICY_REFUSE     As String = "Refuse inactive window"    'UI_RibbonRefuseInactiveWindow
    Private Const POLICY_ACTIVATE   As String = "Activate captured window"  'UI_RibbonActivateCapturedWindow
    Private Const POLICY_LEAVE      As String = "Leave Ribbon unchanged"    'UI_RibbonLeaveUnchanged

    'Result area: the top-left cell of its merged range
    Private Const RESULT_CELL   As String = "B25"       'Last result text
    Private Const RESULT_RANGE  As String = "B25:I30"   'Last result area

    'Result outcomes, which set the result area's fill
    Private Const OUTCOME_OK        As Long = 0 'No failure reported
    Private Const OUTCOME_FAILED    As Long = 1 'At least one failure
    Private Const OUTCOME_INFO      As Long = 2 'Nothing was attempted

    Private Const NOTE_SCOPE_TEXT As String = "Scope / semantics note:" & vbLf & _
        "- Checked means SELECTED for the next SHOW or HIDE action. Only SELECT ALL, " & _
        "CLEAR ALL and RESET SHEET change the selection." & vbLf & _
        "- The NOW column is read-only: it shows the active window and refreshes after " & _
        "every action and on REFRESH STATE." & vbLf & _
        "- Target scope decides which windows SHOW and HIDE change for Headings, " & _
        "Workbook Tabs and Gridlines." & vbLf & _
        "- Preset views and SHOW ALL UI apply a complete state; they ignore the selection."

    Private Const NOTE_RESTORE_TEXT As String = "Restore note:" & vbLf & _
        "SHOW ALL UI shows every managed element, the title bar included, and works " & _
        "without a snapshot, also after a VBA project reset. It does NOT restore a " & _
        "captured state: use CAPTURE STATE, RESTORE STATE and CLEAR SNAPSHOT for that. " & _
        "The Ribbon policy decides what RESTORE STATE does when the captured window " & _
        "is not the active one."

'------------------------------------------------------------------------------
' WIN32 / WIN64 API FOR TITLE-BAR STATE READ
'------------------------------------------------------------------------------
    #If VBA7 Then
        #If Win64 Then
            Private Declare PtrSafe Function Demo_GetWindowLongPtr Lib "user32" _
                Alias "GetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As _
                Long) As LongPtr
        #Else
            Private Declare PtrSafe Function Demo_GetWindowLong Lib "user32" _
                Alias "GetWindowLongA" (ByVal hWnd As LongPtr, ByVal nIndex As Long) _
                As Long
        #End If
        Private Declare PtrSafe Sub Demo_SetLastError Lib "kernel32" Alias _
            "SetLastError" (ByVal dwErrCode As Long)
    #Else
        Private Declare Function Demo_GetWindowLong Lib "user32" Alias _
            "GetWindowLongA" ( ByVal hWnd As Long, ByVal nIndex As Long) As Long
        Private Declare Sub Demo_SetLastError Lib "kernel32" Alias _
            "SetLastError" ( ByVal dwErrCode As Long)
    #End If

'------------------------------------------------------------------------------
' API CONSTANTS FOR TITLE-BAR STATE READ
'------------------------------------------------------------------------------
    Private Const DEMO_GWL_STYLE    As Long = -16       'Window style index
    Private Const DEMO_WS_CAPTION   As Long = &HC00000  'Caption mask (WS_BORDER Or WS_DLGFRAME)


'
'------------------------------------------------------------------------------
'
'                             PUBLIC DEMO BUILDER
'
'------------------------------------------------------------------------------
'

Public Sub Demo_CreateDemoSheet()

'
'------------------------------------------------------------------------------
'                               BUILD DEMO SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Build or rebuild the Excel UI demo sheet and its interactive control panel
'
' WHY THIS EXISTS
'   The demo workbook needs a single repeatable builder that:
'     - prepares the base demo template
'     - writes the selection, state and option sections
'     - creates the action, preset, snapshot and utility buttons
'     - writes the result area and the explanatory notes
'     - restores Excel Application state cleanly even on failure
'
'   Centralizing that logic keeps the demo easier to rebuild, maintain, and
'   present
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Enters a fast-mode scope for smoother rebuild
'   - Rebuilds the demo template sheet over columns C to I, hiding the
'     columns from K and the rows from 40
'   - Writes two sections of check boxes, application level and window
'     level, each with a read-only NOW column
'   - Writes the OPTIONS section: the target scope of SHOW and HIDE and the
'     Ribbon policy of RESTORE STATE, each a list kept in hidden column K or L
'   - Adds the action, selection, preset, snapshot, refresh and recovery
'     buttons, and the RESET SHEET button
'   - Writes the LAST RESULT area and the two notes
'   - Fills the NOW column from the active window. The check boxes start
'     unchecked
'   - Restores the five fast-mode settings, the entry cursor included, through
'     a centralized cleanup path; a partial fast-mode entry is rolled back by
'     DEMO_FastMode_Begin itself
'   - Leaves the demo view the template applied, DisplayFormulaBar included,
'     in place: it is the requested view, not a temporary setting
'
' ERROR POLICY
'   - Raises errors normally
'   - An original error keeps its number and source; a failed restoration is
'     appended to its description as a "Cleanup failure: " line
'   - A restoration failure without an original error is raised itself
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - DEMO_FastMode_Begin
'   - DEMO_FastMode_EndPreservingError
'   - DEMO_Sheet_BuildTemplate
'   - DEMO_Prepare_LabeledInputSection
'   - DEMO_Write_NamedInputRow
'   - DEMO_Write_BandHeader
'   - DEMO_Btn_AddGrid and DEMO_Btn_Macro
'   - DEMO_Btn_Add
'   - DEMO_Set_RangeBorder
'   - DEMO_CB_AddForms
'   - Demo_FormatStateCells
'   - Demo_AddChoiceList
'   - Demo_RenderResult
'   - Demo_WriteUIState
'
' NOTES
'   - The RESET SHEET button it adds runs Demo_CreateDemoSheet again, so the
'     sheet can rebuild itself
'   - The check box names written here are the CB_ constants that the apply
'     and selection-profile procedures read back, and the state, option and
'     result cells are the constants the actions write
'
' HISTORY
'   2026-12-17 - Adds the NOW column, the OPTIONS section, the LAST RESULT
'                area and the CLEAR SNAPSHOT, REFRESH STATE and SHOW ALL UI
'                buttons. The check boxes are no longer synchronized (#22).
'   2026-12-10 - Names each button-grid macro through DEMO_Btn_Macro, so the
'                static call checker resolves it (#227).
'   2026-12-07 - Plays the click feedback through DEMO_Btn_PlayFeedback, which
'                absorbs a failed effect, like every other demo action (#224).
'   2026-12-07 - Calls DEMO_Prepare_LabeledInputSection without the worksheet
'                argument it never read (#213).
'   2026-11-14 - Fast-mode cleanup restores the entry cursor and reports a
'                failed restoration (#70).
'   2026-07-25
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Demo_CreateDemoSheet"  'Procedure name for diagnostics

    Dim WB                  As Workbook             'Target workbook
    Dim WS                  As Worksheet            'Demo worksheet
    Dim ButtonSpecs         As Variant              'Button name / caption / macro specification
    Dim FastModeState       As tDEMOFastModeState   'Saved Application state and owned settings
    Dim SavedErrNumber      As Long                 'Captured error number
    Dim SavedErrSource      As String               'Captured error source
    Dim SavedErrDescription As String               'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail
    'Target the workbook that contains this module
        Set WB = ThisWorkbook
    'Play the standard demo-button click feedback on a best-effort basis
        DEMO_Btn_PlayFeedback
    'Capture and apply fast-mode Application settings, the wait cursor
    'included; a failed entry has already rolled itself back
        DEMO_FastMode_Begin FastModeState
    'Build or rebuild the generic template for the demo sheet
        DEMO_Sheet_BuildTemplate WS_Name:=DEMO_SHEET_NAME, Title:="EXCEL UI", _
            SubTitle:="Demo Sheet", ContentColumns:="C:I", SeparatorColumns:="J:J", _
            HideColumnsFrom:="K", HideRowsFrom:=40
    'Resolve the main demo sheet after template preparation
        Set WS = WB.Worksheets(DEMO_SHEET_NAME)

'------------------------------------------------------------------------------
' BUILD CONTROL PANEL APPLICATION-LEVEL UI STATE
'------------------------------------------------------------------------------
    'Apply the standard section, label, and input formatting
        DEMO_Prepare_LabeledInputSection WS.Range("G4:H4"), _
            "APPLICATION LEVEL UI", WS.Range("G5:G8"), WS.Range("H5:H8")
        DEMO_Write_BandHeader WS.Range("I4"), "NOW"
        Demo_FormatStateCells WS.Range("I5:I8")

'------------------------------------------------------------------------------
' WRITE INPUT ROWS APPLICATION-LEVEL UI STATE
'------------------------------------------------------------------------------
        DEMO_Write_NamedInputRow WB, WS, WS.Range("G5"), WS.Range("H5"), _
            "Ribbon", ""
        DEMO_Write_NamedInputRow WB, WS, WS.Range("G6"), WS.Range("H6"), _
            "Status bar", ""
        DEMO_Write_NamedInputRow WB, WS, WS.Range("G7"), WS.Range("H7"), _
            "Scroll bars", ""
        DEMO_Write_NamedInputRow WB, WS, WS.Range("G8"), WS.Range("H8"), _
            "Formula bar", ""
    'Convert the application-level input cells to checkboxes
        DEMO_CB_AddForms WS, WS.Range("H5:H8"), Array(CB_RIBBON, _
            CB_STATUSBAR, CB_SCROLLBARS, CB_FORMULABAR)

'------------------------------------------------------------------------------
' BUILD CONTROL PANEL WINDOW-LEVEL UI STATE
'------------------------------------------------------------------------------
    'Apply the standard section, label, and input formatting
        DEMO_Prepare_LabeledInputSection WS.Range("G11:H11"), _
            "WINDOW LEVEL UI", WS.Range("G12:G15"), WS.Range("H12:H15")
        DEMO_Write_BandHeader WS.Range("I11"), "NOW"
        Demo_FormatStateCells WS.Range("I12:I15")

'------------------------------------------------------------------------------
' WRITE INPUT ROWS WINDOW-LEVEL UI STATE
'------------------------------------------------------------------------------
        DEMO_Write_NamedInputRow WB, WS, WS.Range("G12"), WS.Range("H12"), _
            "Headings", ""
        DEMO_Write_NamedInputRow WB, WS, WS.Range("G13"), WS.Range("H13"), _
            "Workbook tabs", ""
        DEMO_Write_NamedInputRow WB, WS, WS.Range("G14"), WS.Range("H14"), _
            "Gridlines", ""
        DEMO_Write_NamedInputRow WB, WS, WS.Range("G15"), WS.Range("H15"), _
            "Title bar", ""
    'Convert the window-level input cells to checkboxes
        DEMO_CB_AddForms WS, WS.Range("H12:H15"), Array(CB_HEADINGS, _
            CB_WORKBOOKTABS, CB_GRIDLINES, CB_TITLEBAR)

'------------------------------------------------------------------------------
' BUILD OPTIONS
'------------------------------------------------------------------------------
    'Apply the standard section, label, and input formatting
        DEMO_Prepare_LabeledInputSection WS.Range("G17:I17"), "OPTIONS", _
            WS.Range("G18:G19"), WS.Range("H18:I19")
        WS.Range("G18").Value = "Target scope"
        WS.Range("G19").Value = "Ribbon restore"
    'Offer the three target scopes, the first selected
        Demo_AddChoiceList WS, WS.Range("H18:I18"), WS.Range(SCOPE_LIST), _
            Array(SCOPE_ALL, SCOPE_ACTIVE, SCOPE_WORKBOOK)
    'Offer the three Ribbon policies, the default selected
        Demo_AddChoiceList WS, WS.Range("H19:I19"), WS.Range(POLICY_LIST), _
            Array(POLICY_REFUSE, POLICY_ACTIVATE, POLICY_LEAVE)

'------------------------------------------------------------------------------
' BUILD ACTION BUTTONS
'------------------------------------------------------------------------------
        DEMO_Write_BandHeader WS.Range("C4:E4"), "ACTIONS"
    'Define the action button grid
        ButtonSpecs = Array( _
            Array("btn_UI_Show", "SHOW SELECTED UI", DEMO_Btn_Macro("Demo_ShowSelectedUI")), _
            Array("btn_UI_Hide", "HIDE SELECTED UI", DEMO_Btn_Macro("Demo_HideSelectedUI")))
        DEMO_Btn_AddGrid WS, WS.Range("C5"), ButtonSpecs, 2, 150, 25
        DEMO_Set_RangeBorder WS.Range("C4:E6")

'------------------------------------------------------------------------------
' BUILD SELECT / CLEAR BUTTONS
'------------------------------------------------------------------------------
        DEMO_Write_BandHeader WS.Range("C8:E8"), "SELECT / CLEAR"
    'Define the select / clear button grid
        ButtonSpecs = Array( _
            Array("btn_UI_SelectAll", "SELECT ALL", DEMO_Btn_Macro("Demo_SelectAllUI")), _
            Array("btn_UI_ClearAll", "CLEAR ALL", DEMO_Btn_Macro("Demo_ClearAllUI")))
        DEMO_Btn_AddGrid WS, WS.Range("C9"), ButtonSpecs, 2, 150, 25
        DEMO_Set_RangeBorder WS.Range("C8:E10")

'------------------------------------------------------------------------------
' BUILD PRESET VIEW BUTTONS
'------------------------------------------------------------------------------
        DEMO_Write_BandHeader WS.Range("C12:E12"), "PRESET VIEWS"
    'Define the preset view button grid
        ButtonSpecs = Array( _
            Array("btn_UI_Kiosk", "KIOSK", DEMO_Btn_Macro("Demo_PresetKiosk")), _
            Array("btn_UI_Analyst", "ANALYST", DEMO_Btn_Macro("Demo_PresetAnalyst")), _
            Array("btn_UI_Minimal", "MINIMAL", DEMO_Btn_Macro("Demo_PresetMinimal")))
        DEMO_Btn_AddGrid WS, WS.Range("C13"), ButtonSpecs, 2, 150, 25, , 13, , _
            8
        DEMO_Set_RangeBorder WS.Range("C12:E16")

'------------------------------------------------------------------------------
' BUILD SNAPSHOT BUTTONS
'------------------------------------------------------------------------------
        DEMO_Write_BandHeader WS.Range("C18:E18"), "SNAPSHOT"
    'Define the snapshot button grid
        ButtonSpecs = Array( _
            Array("btn_UI_CaptureState", "CAPTURE STATE", DEMO_Btn_Macro("Demo_CaptureUIState")), _
            Array("btn_UI_ResetState", "RESTORE STATE", _
                DEMO_Btn_Macro("Demo_ResetUIToCapturedState")), _
            Array("btn_UI_ClearSnapshot", "CLEAR SNAPSHOT", DEMO_Btn_Macro("Demo_ClearSnapshot")))
        DEMO_Btn_AddGrid WS, WS.Range("C19"), ButtonSpecs, 2, 150, 25, , 13, , _
            8
        DEMO_Set_RangeBorder WS.Range("C18:E22")

'------------------------------------------------------------------------------
' BUILD REFRESH / RECOVERY BUTTONS
'------------------------------------------------------------------------------
    'Define the refresh / recovery button grid
        ButtonSpecs = Array( _
            Array("btn_UI_Refresh", "REFRESH STATE", DEMO_Btn_Macro("Demo_RefreshUIState")), _
            Array("btn_UI_ShowAll", "SHOW ALL UI", DEMO_Btn_Macro("Demo_ShowAllUI")))
        DEMO_Btn_AddGrid WS, WS.Range("G20"), ButtonSpecs, 2, 150, 25

'------------------------------------------------------------------------------
' BUILD RESULT AREA
'------------------------------------------------------------------------------
        DEMO_Write_BandHeader WS.Range("B24:I24"), "LAST RESULT"
    'Format the result area as one wrapped, top-aligned block
        With WS.Range(RESULT_RANGE)
            .Merge
            .Font.Color = RGB(0, 0, 0)
            .Font.Bold = False
            .WrapText = True
            .VerticalAlignment = xlTop
            .HorizontalAlignment = xlLeft
        End With
        DEMO_Set_RangeBorder WS.Range(RESULT_RANGE)

'------------------------------------------------------------------------------
' FORMAT NOTE AREAS
'------------------------------------------------------------------------------
    'Format the scope / semantics note area
        With WS.Range("B32:I35")
            .Merge
            .Interior.Color = RGB(255, 242, 204)
            .Font.Color = RGB(0, 0, 0)
            .Font.Bold = False
            .WrapText = True
            .VerticalAlignment = xlTop
        End With
        DEMO_Set_RangeBorder WS.Range("B32:I35")
    'Format the restore note area
        With WS.Range("B36:I39")
            .Merge
            .Interior.Color = RGB(217, 225, 242)
            .Font.Color = RGB(0, 0, 0)
            .Font.Bold = False
            .WrapText = True
            .VerticalAlignment = xlTop
        End With
        DEMO_Set_RangeBorder WS.Range("B36:I39")

'------------------------------------------------------------------------------
' WRITE NOTES
'------------------------------------------------------------------------------
        WS.Range("B32").Value = NOTE_SCOPE_TEXT
        WS.Range("B36").Value = NOTE_RESTORE_TEXT

'------------------------------------------------------------------------------
' WRITE INITIAL STATE AND RESULT
'------------------------------------------------------------------------------
    'Show the current state; the selection starts empty
        Demo_WriteUIState WS
        Demo_RenderResult WS, "RESET SHEET", OUTCOME_INFO, _
            "The sheet was built. Nothing is selected and no action has run."

'------------------------------------------------------------------------------
' BUILD RESET SHEET BUTTON
'------------------------------------------------------------------------------
        DEMO_Btn_Add WS, "btn_UI_ResetSheet", "RESET SHEET", _
            WS.Range("I2").Left + 1, WS.Range("I2").Top + 1, 105, 25, _
            "Demo_CreateDemoSheet"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
CleanExit:
    'Disable the handler first, so cleanup can never re-enter it
        On Error GoTo 0
    'Restore every fast-mode setting this call applied; a failed restoration
    'joins the original error, or becomes the error, instead of being dropped
        DEMO_FastMode_EndPreservingError FastModeState, SavedErrNumber, _
            SavedErrSource, SavedErrDescription
    'Re-raise the original error after cleanup when needed
        If SavedErrNumber <> 0 Then
            Err.Raise SavedErrNumber, SavedErrSource, SavedErrDescription
        End If
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = IIf(Len(Err.Source) > 0, Err.Source, PROC_NAME)
        SavedErrDescription = Err.Description
        Resume CleanExit

End Sub

'
'------------------------------------------------------------------------------
'
'                             PUBLIC DEMO ACTIONS
'
'------------------------------------------------------------------------------
'

Public Sub Demo_ShowSelectedUI()

'
'------------------------------------------------------------------------------
'                          SHOW SELECTED UI ELEMENTS
'------------------------------------------------------------------------------
' PURPOSE
'   Show only the UI elements currently selected by the user on the demo sheet
'
' WHY THIS EXISTS
'   The demo sheet uses check boxes as a user-friendly selector for which UI
'   elements should be affected by the EXCEL_UI module
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Interprets checked boxes as selected targets
'   - Applies UI_Show to selected elements, in the chosen target scope
'   - Leaves unchecked elements unchanged
'   - Renders the structured result and refreshes the NOW column
'
' ERROR POLICY
'   - Has no handler of its own and does NOT raise to callers: the button
'     feedback is best effort, and Demo_ApplySelectedUI traps unexpected
'     failures and writes them to the Immediate Window
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - Demo_ApplySelectedUI
'
' NOTES
'   Runs from the button that Demo_CreateDemoSheet adds as btn_UI_Show
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' APPLY ACTION
'------------------------------------------------------------------------------
        DEMO_Btn_PlayFeedback
        Demo_ApplySelectedUI UI_Show, "SHOW SELECTED UI"

End Sub

Public Sub Demo_HideSelectedUI()

'
'------------------------------------------------------------------------------
'                          HIDE SELECTED UI ELEMENTS
'------------------------------------------------------------------------------
' PURPOSE
'   Hide only the UI elements currently selected by the user on the demo sheet
'
' WHY THIS EXISTS
'   The demo sheet uses check boxes as a user-friendly selector for which UI
'   elements should be affected by the EXCEL_UI module
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Interprets checked boxes as selected targets
'   - Applies UI_Hide to selected elements, in the chosen target scope
'   - Leaves unchecked elements unchanged
'   - Renders the structured result and refreshes the NOW column
'
' ERROR POLICY
'   - Has no handler of its own and does NOT raise to callers: the button
'     feedback is best effort, and Demo_ApplySelectedUI traps unexpected
'     failures and writes them to the Immediate Window
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - Demo_ApplySelectedUI
'
' NOTES
'   Runs from the button that Demo_CreateDemoSheet adds as btn_UI_Hide
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' APPLY ACTION
'------------------------------------------------------------------------------
        DEMO_Btn_PlayFeedback
        Demo_ApplySelectedUI UI_Hide, "HIDE SELECTED UI"

End Sub

Public Sub Demo_RefreshUIState()

'
'------------------------------------------------------------------------------
'                            REFRESH THE NOW COLUMN
'------------------------------------------------------------------------------
' PURPOSE
'   Write the current state of every managed element into the read-only NOW
'   column of the demo sheet
'
' WHY THIS EXISTS
'   The check boxes are the selection for the next action. The current state
'   has a column of its own, so reading it can never replace the selection
'   (#22)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes the NOW column through Demo_WriteUIState
'   - Never reads or writes the check boxes, and leaves the LAST RESULT area
'     as it was
'
' ERROR POLICY
'   - Does NOT raise to callers; an unexpected failure is written to the
'     Immediate Window
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - Demo_GetDemoSheet
'   - Demo_WriteUIState
'
' NOTES
'   Runs from the button that Demo_CreateDemoSheet adds as btn_UI_Refresh.
'   It replaces Demo_SyncCheckBoxesToUI, which wrote the state into the check
'   boxes
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Demo_RefreshUIState"   'Procedure name for diagnostics

    Dim WS  As Worksheet    'Demo worksheet

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        DEMO_Btn_PlayFeedback

'------------------------------------------------------------------------------
' REFRESH STATE
'------------------------------------------------------------------------------
        Set WS = Demo_GetDemoSheet
        Demo_WriteUIState WS

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        Demo_LogFailure PROC_NAME, "Unexpected", Demo_GetRuntimeErrorText
        Resume SafeExit

End Sub

Public Sub Demo_SelectAllUI()

'
'------------------------------------------------------------------------------
'                            SELECT ALL UI ELEMENTS
'------------------------------------------------------------------------------
' PURPOSE
'   Check every demo check box
'
' WHY THIS EXISTS
'   Selecting every element before SHOW or HIDE is the most common demo step
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes TRUE to all eight check boxes
'   - Does not apply any UI change
'
' ERROR POLICY
'   - Does NOT raise to callers; Demo_SetSelectionProfile logs check-box
'     failures to the Immediate Window
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - Demo_SetSelectionProfile
'
' NOTES
'   Runs from the button that Demo_CreateDemoSheet adds as btn_UI_SelectAll
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE SELECTION
'------------------------------------------------------------------------------
        DEMO_Btn_PlayFeedback
    'Select all managed UI elements
        Demo_SetSelectionProfile CallerProc:="Demo_SelectAllUI", _
            RibbonSelected:=True, StatusBarSelected:=True, ScrollBarsSelected:=True, _
            FormulaBarSelected:=True, HeadingsSelected:=True, _
            WorkbookTabsSelected:=True, GridlinesSelected:=True, _
            TitleBarSelected:=True

End Sub

Public Sub Demo_ClearAllUI()

'
'------------------------------------------------------------------------------
'                           CLEAR ALL UI SELECTIONS
'------------------------------------------------------------------------------
' PURPOSE
'   Uncheck every demo check box
'
' WHY THIS EXISTS
'   The user needs a quick way to start a new selection
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes FALSE to all eight check boxes
'   - Does not apply any UI change
'
' ERROR POLICY
'   - Does NOT raise to callers; Demo_SetSelectionProfile logs check-box
'     failures to the Immediate Window
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - Demo_SetSelectionProfile
'
' NOTES
'   Runs from the button that Demo_CreateDemoSheet adds as btn_UI_ClearAll
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE SELECTION
'------------------------------------------------------------------------------
        DEMO_Btn_PlayFeedback
    'Clear all managed UI selections
        Demo_SetSelectionProfile CallerProc:="Demo_ClearAllUI", _
            RibbonSelected:=False, StatusBarSelected:=False, _
            ScrollBarsSelected:=False, FormulaBarSelected:=False, _
            HeadingsSelected:=False, WorkbookTabsSelected:=False, _
            GridlinesSelected:=False, TitleBarSelected:=False

End Sub

Public Sub Demo_PresetKiosk()

'
'------------------------------------------------------------------------------
'                             APPLY THE KIOSK VIEW
'------------------------------------------------------------------------------
' PURPOSE
'   Hide every managed element, for a locked-down kiosk screen
'
' WHY THIS EXISTS
'   A preset shows a complete, named view in one click. Each preset states
'   the target of all eight elements, which a selection of check boxes cannot
'   express (#22)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies UI_Hide to all eight elements in the chosen target scope
'   - Leaves the check boxes unchanged
'   - Renders the structured result and refreshes the NOW column
'
' ERROR POLICY
'   - Does NOT raise to callers; Demo_ApplyView renders API failures and
'     logs unexpected ones
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - Demo_ApplyView
'
' NOTES
'   SHOW ALL UI brings every element back
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' APPLY VIEW
'------------------------------------------------------------------------------
        DEMO_Btn_PlayFeedback
        Demo_ApplyView "KIOSK VIEW", _
            UI_Hide, UI_Hide, UI_Hide, UI_Hide, UI_Hide, UI_Hide, UI_Hide, UI_Hide

End Sub

Public Sub Demo_PresetAnalyst()

'
'------------------------------------------------------------------------------
'                            APPLY THE ANALYST VIEW
'------------------------------------------------------------------------------
' PURPOSE
'   Show every element used to work on a worksheet and hide the Ribbon, for
'   the largest editing area
'
' WHY THIS EXISTS
'   A preset shows a complete, named view in one click. Each preset states
'   the target of all eight elements, which a selection of check boxes cannot
'   express (#22)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Hides the Ribbon and shows the Status Bar, Scroll Bars, Formula Bar,
'     Headings, Workbook Tabs, Gridlines and Title Bar, in the chosen target
'     scope
'   - Leaves the check boxes unchanged
'   - Renders the structured result and refreshes the NOW column
'
' ERROR POLICY
'   - Does NOT raise to callers; Demo_ApplyView renders API failures and
'     logs unexpected ones
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - Demo_ApplyView
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' APPLY VIEW
'------------------------------------------------------------------------------
        DEMO_Btn_PlayFeedback
        Demo_ApplyView "ANALYST VIEW", _
            UI_Hide, UI_Show, UI_Show, UI_Show, UI_Show, UI_Show, UI_Show, UI_Show

End Sub

Public Sub Demo_PresetMinimal()

'
'------------------------------------------------------------------------------
'                            APPLY THE MINIMAL VIEW
'------------------------------------------------------------------------------
' PURPOSE
'   Keep only the window frame, the Status Bar and the Scroll Bars, for a
'   clean presentation of the sheet
'
' WHY THIS EXISTS
'   A preset shows a complete, named view in one click. Each preset states
'   the target of all eight elements, which a selection of check boxes cannot
'   express (#22)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Hides the Ribbon, Formula Bar, Headings, Workbook Tabs and Gridlines,
'     and shows the Status Bar, Scroll Bars and Title Bar, in the chosen
'     target scope
'   - Leaves the check boxes unchanged
'   - Renders the structured result and refreshes the NOW column
'
' ERROR POLICY
'   - Does NOT raise to callers; Demo_ApplyView renders API failures and
'     logs unexpected ones
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - Demo_ApplyView
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' APPLY VIEW
'------------------------------------------------------------------------------
        DEMO_Btn_PlayFeedback
        Demo_ApplyView "MINIMAL VIEW", _
            UI_Hide, UI_Show, UI_Show, UI_Hide, UI_Hide, UI_Hide, UI_Hide, UI_Show

End Sub

Public Sub Demo_ShowAllUI()

'
'------------------------------------------------------------------------------
'                          SHOW EVERY MANAGED ELEMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Show all eight managed elements, the title bar included, and report the
'   result
'
' WHY THIS EXISTS
'   A hidden title bar or Ribbon must always be recoverable, also without a
'   snapshot and after a VBA project reset has discarded one. This is the
'   demo's recovery action
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies UI_Show to all eight elements in every Excel window, whatever
'     target scope is chosen
'   - Leaves the check boxes unchanged
'   - Renders the structured result and refreshes the NOW column
'
' ERROR POLICY
'   - Does NOT raise to callers; Demo_ApplyView renders API failures and
'     logs unexpected ones
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - Demo_ApplyView
'
' NOTES
'   It does the same as UI_ShowExcelUI, through UI_SetExcelUI_WithResult so
'   that a failure is rendered. The title bar it shows is the active window's
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' APPLY VIEW
'------------------------------------------------------------------------------
        DEMO_Btn_PlayFeedback
        Demo_ApplyView "SHOW ALL UI", _
            UI_Show, UI_Show, UI_Show, UI_Show, UI_Show, UI_Show, UI_Show, UI_Show, _
            ForceAllWindows:=True

End Sub

Public Sub Demo_CaptureUIState()

'
'------------------------------------------------------------------------------
'                           CAPTURE CURRENT UI STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Capture the current managed UI state as the snapshot, and render the
'   structured result
'
' WHY THIS EXISTS
'   The demo shows the snapshot lifecycle: capture, modify, restore, clear
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Calls UI_CaptureExcelUIState_WithResult, which replaces any earlier
'     snapshot
'   - Renders the result, every element that could not be read included
'   - Leaves the check boxes and the UI unchanged
'
' ERROR POLICY
'   - Does NOT raise to callers; an unexpected failure is written to the
'     Immediate Window
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - UI_CaptureExcelUIState_WithResult
'   - Demo_GetDemoSheet
'   - Demo_RenderApiResult
'
' NOTES
'   A capture that reports failures still leaves a usable snapshot: only the
'   elements it could not read are left out of it
'
' HISTORY
'   2026-12-17 - Renders the structured result instead of a message box that
'                confirmed even a failed capture (#22).
'   2026-07-25
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Demo_CaptureUIState"   'Procedure name for diagnostics

    Dim WS              As Worksheet    'Demo worksheet
    Dim Succeeded       As Boolean      'Structured result flag
    Dim FailureCount    As Long         'Structured result failure count
    Dim FailureList     As Variant      'Structured result failure list

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        DEMO_Btn_PlayFeedback
        Set WS = Demo_GetDemoSheet

'------------------------------------------------------------------------------
' CAPTURE
'------------------------------------------------------------------------------
        Succeeded = UI_CaptureExcelUIState_WithResult( _
            FailureCount:=FailureCount, _
            FailureList:=FailureList)

        Demo_RenderApiResult WS, "CAPTURE STATE", "the snapshot is replaced", _
            Succeeded, FailureCount, FailureList

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        Demo_LogFailure PROC_NAME, "Unexpected", Demo_GetRuntimeErrorText
        Resume SafeExit

End Sub

Public Sub Demo_ResetUIToCapturedState()

'
'------------------------------------------------------------------------------
'                          RESTORE CAPTURED UI STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Restore the captured snapshot with the chosen Ribbon policy, and render
'   the structured result
'
' WHY THIS EXISTS
'   The demo shows the snapshot lifecycle: capture, modify, restore, clear
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the Ribbon policy cell; an unknown choice is rendered as a
'     failure and nothing is restored
'   - Calls UI_ResetExcelUIToSnapshot_WithResult with that policy. Without a
'     snapshot, the API itself reports NoSnapshot
'   - Renders the result and refreshes the NOW column
'   - Leaves the check boxes unchanged, and keeps the snapshot
'
' ERROR POLICY
'   - Does NOT raise to callers; an unexpected failure is written to the
'     Immediate Window
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - UI_ResetExcelUIToSnapshot_WithResult
'   - Demo_GetDemoSheet
'   - Demo_TryReadRibbonPolicy
'   - Demo_RenderApiResult
'   - Demo_RenderResult
'   - Demo_WriteUIState
'
' NOTES
'   With "Activate captured window", focus moves to the captured window and
'   back, so workbook and window activation events run
'
' HISTORY
'   2026-12-17 - Takes the Ribbon policy, renders the structured result, and
'                no longer rewrites the check boxes (#22, #44).
'   2026-07-25
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Demo_ResetUIToCapturedState"   'Procedure name for diagnostics

    Dim WS              As Worksheet                'Demo worksheet
    Dim Policy          As UIRibbonRestorePolicy    'Chosen Ribbon policy
    Dim PolicyText      As String                   'Chosen Ribbon policy, as written
    Dim Succeeded       As Boolean                  'Structured result flag
    Dim FailureCount    As Long                     'Structured result failure count
    Dim FailureList     As Variant                  'Structured result failure list

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        DEMO_Btn_PlayFeedback
        Set WS = Demo_GetDemoSheet

'------------------------------------------------------------------------------
' READ THE RIBBON POLICY
'------------------------------------------------------------------------------
        If Not Demo_TryReadRibbonPolicy(WS, Policy, PolicyText) Then
            Demo_RenderResult WS, "RESTORE STATE", OUTCOME_FAILED, _
                "Unknown Ribbon restore choice '" & PolicyText & _
                "'. Pick one from the list; nothing was restored."
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
        Succeeded = UI_ResetExcelUIToSnapshot_WithResult( _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            RibbonPolicy:=Policy)

        Demo_RenderApiResult WS, "RESTORE STATE", "Ribbon: " & PolicyText, _
            Succeeded, FailureCount, FailureList
        Demo_WriteUIState WS

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        Demo_LogFailure PROC_NAME, "Unexpected", Demo_GetRuntimeErrorText
        Resume SafeExit

End Sub

Public Sub Demo_ClearSnapshot()

'
'------------------------------------------------------------------------------
'                              CLEAR THE SNAPSHOT
'------------------------------------------------------------------------------
' PURPOSE
'   Release the captured snapshot, and render what happened
'
' WHY THIS EXISTS
'   The snapshot keeps a live reference to every captured window. Clearing
'   it is the last step of the lifecycle the demo shows
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reports when there was no snapshot to clear
'   - Otherwise calls UI_ClearExcelUIStateSnapshot and reports that the
'     snapshot was released
'   - Leaves the check boxes and the UI unchanged
'
' ERROR POLICY
'   - Does NOT raise to callers; an unexpected failure is written to the
'     Immediate Window
'
' DEPENDENCIES
'   - DEMO_Btn_PlayFeedback
'   - UI_HasExcelUIStateSnapshot
'   - UI_ClearExcelUIStateSnapshot
'   - Demo_GetDemoSheet
'   - Demo_RenderResult
'
' NOTES
'   RESTORE STATE after a clear reports NoSnapshot
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Demo_ClearSnapshot"    'Procedure name for diagnostics

    Dim WS  As Worksheet    'Demo worksheet

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        DEMO_Btn_PlayFeedback
        Set WS = Demo_GetDemoSheet

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
        If Not UI_HasExcelUIStateSnapshot Then
            Demo_RenderResult WS, "CLEAR SNAPSHOT", OUTCOME_INFO, _
                "There was no snapshot to clear."
        Else
            UI_ClearExcelUIStateSnapshot
            Demo_RenderResult WS, "CLEAR SNAPSHOT", OUTCOME_OK, _
                "The snapshot was released."
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        Demo_LogFailure PROC_NAME, "Unexpected", Demo_GetRuntimeErrorText
        Resume SafeExit

End Sub

Public Function Demo_LastResultText() _
    As String
'
'------------------------------------------------------------------------------
'                          READ THE LAST RESULT TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Return the text of the LAST RESULT area of the demo sheet
'
' WHY THIS EXISTS
'   The demo checks in M_DEMO_CLEANUP_TESTS assert what an action rendered
'   without knowing the sheet's layout
'
' INPUTS
'   None
'
' RETURNS
'   String
'     The text of the result area, or an empty string when the demo sheet
'     cannot be read
'
' BEHAVIOR
'   - Reads the top-left cell of the merged result area
'
' ERROR POLICY
'   - Does NOT raise to callers
'
' DEPENDENCIES
'   - Demo_GetDemoSheet
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ RESULT
'------------------------------------------------------------------------------
        On Error Resume Next
        Demo_LastResultText = CStr(Demo_GetDemoSheet.Range(RESULT_CELL).Value)

End Function

'
'------------------------------------------------------------------------------
'
'                         SHARED PRIVATE ORCHESTRATION
'
'------------------------------------------------------------------------------
'

Private Function Demo_GetDemoSheet() _
    As Worksheet
'
'------------------------------------------------------------------------------
'                            RESOLVE THE DEMO SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Return the DEMO_UI worksheet of the workbook that holds this module
'
' RETURNS
'   Worksheet
'     The demo sheet. Raises error 9 when it does not exist
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
        Set Demo_GetDemoSheet = ThisWorkbook.Worksheets(DEMO_SHEET_NAME)

End Function

Private Sub Demo_ApplySelectedUI( _
    ByVal SelectedVisibility As UIVisibility, _
    ByVal ActionTitle As String)
'
'------------------------------------------------------------------------------
'                          APPLY SELECTED UI ELEMENTS
'------------------------------------------------------------------------------
' PURPOSE
'   Shared implementation for Demo_ShowSelectedUI and Demo_HideSelectedUI
'
' WHY THIS EXISTS
'   The SHOW and HIDE actions differ only in the visibility they apply to the
'   checked elements
'
' INPUTS
'   SelectedVisibility
'     The visibility to apply to every checked element: UI_Show or UI_Hide
'
'   ActionTitle
'     The action name rendered in the result area
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the target scope; an unknown choice is rendered as a failure and
'     nothing is applied
'   - Translates every check box: checked => SelectedVisibility, unchecked
'     or unreadable => UI_LeaveUnchanged
'   - With nothing selected, renders that and applies nothing
'   - Otherwise applies the request through Demo_SetAndRender, which renders
'     the result and refreshes the NOW column
'   - Never writes the check boxes
'
' ERROR POLICY
'   - Does NOT raise to callers; an unexpected failure is written to the
'     Immediate Window
'
' DEPENDENCIES
'   - Demo_GetDemoSheet
'   - Demo_TryReadTargetScope
'   - Demo_CheckBoxToUIVisibility
'   - Demo_HasAnySelectedChange
'   - Demo_SetAndRender
'   - Demo_RenderResult
'
' NOTES
'   None
'
' HISTORY
'   2026-12-17 - Applies through UI_SetExcelUI_WithResult in the chosen target
'                scope and renders the result; no message box (#22).
'   2026-07-25
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_ApplySelectedUI"

    Dim WS              As Worksheet            'Demo worksheet
    Dim Scope           As UIWindowTargetScope  'Chosen target scope
    Dim ScopeText       As String               'Chosen target scope, as written
    Dim RibbonVis       As UIVisibility         'Resolved Ribbon visibility
    Dim StatusBarVis    As UIVisibility         'Resolved StatusBar visibility
    Dim ScrollBarsVis   As UIVisibility         'Resolved ScrollBars visibility
    Dim FormulaBarVis   As UIVisibility         'Resolved FormulaBar visibility
    Dim HeadingsVis     As UIVisibility         'Resolved Headings visibility
    Dim WorkbookTabsVis As UIVisibility         'Resolved WorkbookTabs visibility
    Dim GridlinesVis    As UIVisibility         'Resolved Gridlines visibility
    Dim TitleBarVis     As UIVisibility         'Resolved TitleBar visibility

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        Set WS = Demo_GetDemoSheet

'------------------------------------------------------------------------------
' READ THE TARGET SCOPE
'------------------------------------------------------------------------------
        If Not Demo_TryReadTargetScope(WS, Scope, ScopeText) Then
            Demo_RenderResult WS, ActionTitle, OUTCOME_FAILED, _
                "Unknown target scope '" & ScopeText & _
                "'. Pick one from the list; nothing was applied."
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' READ THE SELECTION
'------------------------------------------------------------------------------
    'Resolve every element from its check box
        RibbonVis = Demo_CheckBoxToUIVisibility(WS, CB_RIBBON, _
            SelectedVisibility, PROC_NAME)
        StatusBarVis = Demo_CheckBoxToUIVisibility(WS, CB_STATUSBAR, _
            SelectedVisibility, PROC_NAME)
        ScrollBarsVis = Demo_CheckBoxToUIVisibility(WS, CB_SCROLLBARS, _
            SelectedVisibility, PROC_NAME)
        FormulaBarVis = Demo_CheckBoxToUIVisibility(WS, CB_FORMULABAR, _
            SelectedVisibility, PROC_NAME)
        HeadingsVis = Demo_CheckBoxToUIVisibility(WS, CB_HEADINGS, _
            SelectedVisibility, PROC_NAME)
        WorkbookTabsVis = Demo_CheckBoxToUIVisibility(WS, CB_WORKBOOKTABS, _
            SelectedVisibility, PROC_NAME)
        GridlinesVis = Demo_CheckBoxToUIVisibility(WS, CB_GRIDLINES, _
            SelectedVisibility, PROC_NAME)
        TitleBarVis = Demo_CheckBoxToUIVisibility(WS, CB_TITLEBAR, _
            SelectedVisibility, PROC_NAME)

    'Say why nothing happens when nothing is selected
        If Not Demo_HasAnySelectedChange(RibbonVis, StatusBarVis, ScrollBarsVis, _
            FormulaBarVis, HeadingsVis, WorkbookTabsVis, GridlinesVis, TitleBarVis) _
            Then
            Demo_RenderResult WS, ActionTitle, OUTCOME_INFO, _
                "Nothing is selected. Check at least one element, then run the " & _
                "action again."
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
        Demo_SetAndRender WS, ActionTitle, "scope: " & ScopeText, Scope, _
            RibbonVis, StatusBarVis, ScrollBarsVis, FormulaBarVis, _
            HeadingsVis, WorkbookTabsVis, GridlinesVis, TitleBarVis

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        Demo_LogFailure PROC_NAME, "Unexpected", Demo_GetRuntimeErrorText
        Resume SafeExit

End Sub

Private Sub Demo_ApplyView( _
    ByVal ActionTitle As String, _
    ByVal RibbonVis As UIVisibility, _
    ByVal StatusBarVis As UIVisibility, _
    ByVal ScrollBarsVis As UIVisibility, _
    ByVal FormulaBarVis As UIVisibility, _
    ByVal HeadingsVis As UIVisibility, _
    ByVal WorkbookTabsVis As UIVisibility, _
    ByVal GridlinesVis As UIVisibility, _
    ByVal TitleBarVis As UIVisibility, _
    Optional ByVal ForceAllWindows As Boolean = False)
'
'------------------------------------------------------------------------------
'                            APPLY A COMPLETE VIEW
'------------------------------------------------------------------------------
' PURPOSE
'   Shared implementation of the preset views and SHOW ALL UI: apply one
'   target state to all eight elements
'
' WHY THIS EXISTS
'   A view states every element, so it ignores the selection. Only the
'   target scope comes from the sheet
'
' INPUTS
'   ActionTitle
'     The action name rendered in the result area
'
'   RibbonVis, StatusBarVis, ScrollBarsVis, FormulaBarVis, HeadingsVis,
'   WorkbookTabsVis, GridlinesVis, TitleBarVis
'     The target of each element
'
'   ForceAllWindows
'     True to apply to every Excel window whatever scope is chosen
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the target scope unless ForceAllWindows is set; an unknown
'     choice is rendered as a failure and nothing is applied
'   - Applies the view through Demo_SetAndRender
'   - Never reads or writes the check boxes
'
' ERROR POLICY
'   - Does NOT raise to callers; an unexpected failure is written to the
'     Immediate Window
'
' DEPENDENCIES
'   - Demo_GetDemoSheet
'   - Demo_TryReadTargetScope
'   - Demo_SetAndRender
'   - Demo_RenderResult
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
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_ApplyView"

    Dim WS          As Worksheet            'Demo worksheet
    Dim Scope       As UIWindowTargetScope  'Target scope applied
    Dim ScopeText   As String               'Target scope, as rendered

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        Set WS = Demo_GetDemoSheet

'------------------------------------------------------------------------------
' RESOLVE THE TARGET SCOPE
'------------------------------------------------------------------------------
        If ForceAllWindows Then
            Scope = UI_TargetAllExcelWindows
            ScopeText = SCOPE_ALL
        ElseIf Not Demo_TryReadTargetScope(WS, Scope, ScopeText) Then
            Demo_RenderResult WS, ActionTitle, OUTCOME_FAILED, _
                "Unknown target scope '" & ScopeText & _
                "'. Pick one from the list; nothing was applied."
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
        Demo_SetAndRender WS, ActionTitle, "scope: " & ScopeText, Scope, _
            RibbonVis, StatusBarVis, ScrollBarsVis, FormulaBarVis, _
            HeadingsVis, WorkbookTabsVis, GridlinesVis, TitleBarVis

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        Demo_LogFailure PROC_NAME, "Unexpected", Demo_GetRuntimeErrorText
        Resume SafeExit

End Sub

Private Sub Demo_SetAndRender( _
    ByVal WS As Worksheet, _
    ByVal ActionTitle As String, _
    ByVal ContextText As String, _
    ByVal Scope As UIWindowTargetScope, _
    ByVal RibbonVis As UIVisibility, _
    ByVal StatusBarVis As UIVisibility, _
    ByVal ScrollBarsVis As UIVisibility, _
    ByVal FormulaBarVis As UIVisibility, _
    ByVal HeadingsVis As UIVisibility, _
    ByVal WorkbookTabsVis As UIVisibility, _
    ByVal GridlinesVis As UIVisibility, _
    ByVal TitleBarVis As UIVisibility)
'
'------------------------------------------------------------------------------
'                    APPLY A REQUEST AND RENDER ITS RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Call UI_SetExcelUI_WithResult, render its result and refresh the NOW
'   column
'
' WHY THIS EXISTS
'   SHOW, HIDE, the presets and SHOW ALL UI end the same way
'
' INPUTS
'   WS
'     The demo sheet
'
'   ActionTitle, ContextText
'     The action name and its context, rendered in the result area
'
'   Scope
'     The window target scope passed to the API
'
'   RibbonVis, StatusBarVis, ScrollBarsVis, FormulaBarVis, HeadingsVis,
'   WorkbookTabsVis, GridlinesVis, TitleBarVis
'     The request for each element
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies the request, renders the result, then refreshes the NOW column
'
' ERROR POLICY
'   - Lets an unexpected error reach the caller's handler
'
' DEPENDENCIES
'   - UI_SetExcelUI_WithResult
'   - Demo_RenderApiResult
'   - Demo_WriteUIState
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
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_SetAndRender"

    Dim Succeeded       As Boolean  'Structured result flag
    Dim FailureCount    As Long     'Structured result failure count
    Dim FailureList     As Variant  'Structured result failure list

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
        Succeeded = UI_SetExcelUI_WithResult( _
            Ribbon:=RibbonVis, _
            StatusBar:=StatusBarVis, _
            ScrollBars:=ScrollBarsVis, _
            FormulaBar:=FormulaBarVis, _
            Headings:=HeadingsVis, _
            WorkbookTabs:=WorkbookTabsVis, _
            Gridlines:=GridlinesVis, _
            TitleBar:=TitleBarVis, _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            TargetScope:=Scope)

'------------------------------------------------------------------------------
' RENDER
'------------------------------------------------------------------------------
        Demo_RenderApiResult WS, ActionTitle, ContextText, Succeeded, _
            FailureCount, FailureList
        Demo_WriteUIState WS

End Sub

Private Function Demo_TryReadTargetScope( _
    ByVal WS As Worksheet, _
    ByRef Scope As UIWindowTargetScope, _
    ByRef ScopeText As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                            READ THE TARGET SCOPE
'------------------------------------------------------------------------------
' PURPOSE
'   Translate the target scope cell into a UIWindowTargetScope value
'
' INPUTS
'   WS
'     The demo sheet
'
'   Scope
'     ByRef. Receives the scope when the function returns True
'
'   ScopeText
'     ByRef. Receives the cell's text, trimmed
'
' RETURNS
'   Boolean
'     True when the cell holds one of the three listed choices
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        ScopeText = Trim$(CStr(WS.Range(SCOPE_CELL).Value))
        Demo_TryReadTargetScope = True

        Select Case ScopeText
            Case SCOPE_ALL
                Scope = UI_TargetAllExcelWindows
            Case SCOPE_ACTIVE
                Scope = UI_TargetActiveWindow
            Case SCOPE_WORKBOOK
                Scope = UI_TargetActiveWorkbookWindows
            Case Else
                Demo_TryReadTargetScope = False
        End Select

End Function

Private Function Demo_TryReadRibbonPolicy( _
    ByVal WS As Worksheet, _
    ByRef Policy As UIRibbonRestorePolicy, _
    ByRef PolicyText As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                        READ THE RIBBON RESTORE POLICY
'------------------------------------------------------------------------------
' PURPOSE
'   Translate the Ribbon restore cell into a UIRibbonRestorePolicy value
'
' INPUTS
'   WS
'     The demo sheet
'
'   Policy
'     ByRef. Receives the policy when the function returns True
'
'   PolicyText
'     ByRef. Receives the cell's text, trimmed
'
' RETURNS
'   Boolean
'     True when the cell holds one of the three listed choices
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        PolicyText = Trim$(CStr(WS.Range(POLICY_CELL).Value))
        Demo_TryReadRibbonPolicy = True

        Select Case PolicyText
            Case POLICY_REFUSE
                Policy = UI_RibbonRefuseInactiveWindow
            Case POLICY_ACTIVATE
                Policy = UI_RibbonActivateCapturedWindow
            Case POLICY_LEAVE
                Policy = UI_RibbonLeaveUnchanged
            Case Else
                Demo_TryReadRibbonPolicy = False
        End Select

End Function

Private Sub Demo_RenderApiResult( _
    ByVal WS As Worksheet, _
    ByVal ActionTitle As String, _
    ByVal ContextText As String, _
    ByVal Succeeded As Boolean, _
    ByVal FailureCount As Long, _
    ByRef FailureList As Variant)
'
'------------------------------------------------------------------------------
'                        RENDER A STRUCTURED API RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Render the result of a _WithResult call, every failure entry included
'
' WHY THIS EXISTS
'   A failed or partial action must not look successful (#22). Each entry
'   names its stage and, for a window, the window's label
'
' INPUTS
'   WS
'     The demo sheet
'
'   ActionTitle, ContextText
'     The action name and its context, rendered on the first line
'
'   Succeeded, FailureCount, FailureList
'     The structured result of the call
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes "OK: no failure was reported." when the call succeeded
'   - Otherwise writes the failure count and one line per entry of the list.
'     When the count is larger than the list, it says how many entries are
'     missing
'
' ERROR POLICY
'   - Lets an unexpected error reach the caller's handler
'
' DEPENDENCIES
'   - Demo_RenderResult
'
' NOTES
'   The list is Empty or a 1-based String array, as the API documents
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_RenderApiResult"

    Dim Body        As String   'Text rendered under the first line
    Dim Listed      As Long     'Entries present in FailureList
    Dim EntryIndex  As Long     'Entry being rendered

'------------------------------------------------------------------------------
' BUILD TEXT
'------------------------------------------------------------------------------
    'A clean result is one line
        If Succeeded Then
            Demo_RenderResult WS, ActionTitle & " | " & ContextText, OUTCOME_OK, _
                "OK: no failure was reported."
            Exit Sub
        End If

    'Otherwise list every entry the call returned
        Body = "FAILED: " & CStr(FailureCount) & " failure(s)."

        If IsArray(FailureList) Then
            For EntryIndex = LBound(FailureList) To UBound(FailureList)
                Body = Body & vbLf & "- " & CStr(FailureList(EntryIndex))
                Listed = Listed + 1
            Next EntryIndex
        End If

        If FailureCount > Listed Then
            Body = Body & vbLf & "- " & CStr(FailureCount - Listed) & _
                " more failure(s) could not be added to the list."
        End If

'------------------------------------------------------------------------------
' RENDER
'------------------------------------------------------------------------------
        Demo_RenderResult WS, ActionTitle & " | " & ContextText, OUTCOME_FAILED, _
            Body

End Sub

Private Sub Demo_RenderResult( _
    ByVal WS As Worksheet, _
    ByVal TitleText As String, _
    ByVal Outcome As Long, _
    ByVal BodyText As String)
'
'------------------------------------------------------------------------------
'                          WRITE THE LAST RESULT AREA
'------------------------------------------------------------------------------
' PURPOSE
'   Write a title line, the time and a body into the LAST RESULT area, and
'   color the area by outcome
'
' INPUTS
'   WS
'     The demo sheet
'
'   TitleText
'     The action, and its context when it has one
'
'   Outcome
'     OUTCOME_OK, OUTCOME_FAILED or OUTCOME_INFO
'
'   BodyText
'     The text under the title line
'
' RETURNS
'   Nothing
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Write the text first, so a failed fill cannot hide it
        WS.Range(RESULT_CELL).Value = TitleText & " | " & _
            Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbLf & BodyText

    'Color the area by outcome
        Select Case Outcome
            Case OUTCOME_OK
                WS.Range(RESULT_RANGE).Interior.Color = RGB(226, 239, 218)
            Case OUTCOME_FAILED
                WS.Range(RESULT_RANGE).Interior.Color = RGB(248, 203, 173)
            Case Else
                WS.Range(RESULT_RANGE).Interior.Color = RGB(242, 242, 242)
        End Select

End Sub

Private Sub Demo_WriteUIState( _
    ByVal WS As Worksheet)
'
'------------------------------------------------------------------------------
'                             WRITE THE NOW COLUMN
'------------------------------------------------------------------------------
' PURPOSE
'   Write the current state of all eight elements into the NOW column
'
' WHY THIS EXISTS
'   The state has a column of its own, so the selection is never rewritten
'   from it (#22)
'
' INPUTS
'   WS
'     The demo sheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the Status Bar, Scroll Bars and Formula Bar from Application
'   - Reads the active window once and keeps its Window.hWnd. Its Ribbon,
'     Headings, Workbook Tabs, Gridlines and frame caption are read from it;
'     the title bar is read from that handle, not from Application.Hwnd
'   - After the reads, checks that the same window is still active. When it
'     is not, or no window is active, the window cells read "Unknown"
'   - A value that cannot be read is written as "Unknown" and logged
'
' ERROR POLICY
'   - Does NOT raise to callers; an unexpected failure is written to the
'     Immediate Window
'
' DEPENDENCIES
'   - Demo_TryGetRibbonVisibility
'   - Demo_TryGetFrameCaptionVisible
'   - Demo_WriteStateCell
'   - Demo_LogFailure
'
' NOTES
'   The reads are not one atomic snapshot: Excel offers none. Proving the
'   active window by its handle after the reads keeps one refresh from
'   describing two windows
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_WriteUIState"

    Dim ActiveWin       As Window   'Window the window-level cells describe
    Dim WindowKnown     As Boolean  'The window stayed active during the reads
    Dim RibbonKnown     As Boolean  'The Ribbon read succeeded
    Dim RibbonVisible   As Boolean  'Ribbon visibility
    Dim TitleKnown      As Boolean  'The frame read succeeded
    Dim TitleVisible    As Boolean  'Title bar visibility
    Dim FailMsg         As String   'Reason a read failed
#If VBA7 Then
    Dim FrameHwnd   As LongPtr  'Frame of the window read
#Else
    Dim FrameHwnd   As Long 'Frame of the window read
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' WRITE APPLICATION-LEVEL STATE
'------------------------------------------------------------------------------
        Demo_WriteStateCell WS, STATE_STATUSBAR, True, Application.DisplayStatusBar
        Demo_WriteStateCell WS, STATE_SCROLLBARS, True, Application.DisplayScrollBars
        Demo_WriteStateCell WS, STATE_FORMULABAR, True, Application.DisplayFormulaBar

'------------------------------------------------------------------------------
' READ ONE WINDOW
'------------------------------------------------------------------------------
    'Pin the window the window-level cells describe
        Set ActiveWin = Application.ActiveWindow

        If ActiveWin Is Nothing Then
            Demo_LogFailure PROC_NAME, "ActiveWindow", "no window is active"
        Else
            FrameHwnd = ActiveWin.hWnd

        'Read the Ribbon and the frame of that window
            RibbonKnown = Demo_TryGetRibbonVisibility(RibbonVisible, FailMsg)
            If Not RibbonKnown Then
                Demo_LogFailure PROC_NAME, "RibbonState", FailMsg
            End If

            TitleKnown = Demo_TryGetFrameCaptionVisible(FrameHwnd, TitleVisible, FailMsg)
            If Not TitleKnown Then
                Demo_LogFailure PROC_NAME, "TitleBarState", FailMsg
            End If

        'Write the window cells only when the same window is still active
            If Not Application.ActiveWindow Is Nothing Then
                WindowKnown = (Application.ActiveWindow.hWnd = FrameHwnd)
            End If

            If Not WindowKnown Then
                Demo_LogFailure PROC_NAME, "ActiveWindow", _
                    "another window became active during the read"
            End If
        End If

'------------------------------------------------------------------------------
' WRITE WINDOW-DEPENDENT STATE
'------------------------------------------------------------------------------
        If WindowKnown Then
            Demo_WriteStateCell WS, STATE_RIBBON, RibbonKnown, RibbonVisible
            Demo_WriteStateCell WS, STATE_HEADINGS, True, ActiveWin.DisplayHeadings
            Demo_WriteStateCell WS, STATE_WORKBOOKTABS, True, ActiveWin.DisplayWorkbookTabs
            Demo_WriteStateCell WS, STATE_GRIDLINES, True, ActiveWin.DisplayGridlines
            Demo_WriteStateCell WS, STATE_TITLEBAR, TitleKnown, TitleVisible
        Else
            Demo_WriteStateCell WS, STATE_RIBBON, False, False
            Demo_WriteStateCell WS, STATE_HEADINGS, False, False
            Demo_WriteStateCell WS, STATE_WORKBOOKTABS, False, False
            Demo_WriteStateCell WS, STATE_GRIDLINES, False, False
            Demo_WriteStateCell WS, STATE_TITLEBAR, False, False
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Set ActiveWin = Nothing
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        Demo_LogFailure PROC_NAME, "Unexpected", Demo_GetRuntimeErrorText
        Resume SafeExit

End Sub

Private Sub Demo_WriteStateCell( _
    ByVal WS As Worksheet, _
    ByVal CellAddress As String, _
    ByVal IsKnown As Boolean, _
    ByVal IsVisible As Boolean)
'
'------------------------------------------------------------------------------
'                             WRITE ONE STATE CELL
'------------------------------------------------------------------------------
' PURPOSE
'   Write "Visible", "Hidden" or "Unknown" into one cell of the NOW column
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
        If Not IsKnown Then
            WS.Range(CellAddress).Value = STATE_UNKNOWN
        ElseIf IsVisible Then
            WS.Range(CellAddress).Value = STATE_VISIBLE
        Else
            WS.Range(CellAddress).Value = STATE_HIDDEN
        End If

End Sub

Private Sub Demo_FormatStateCells( _
    ByVal Target As Range)
'
'------------------------------------------------------------------------------
'                             FORMAT THE NOW CELLS
'------------------------------------------------------------------------------
' PURPOSE
'   Format a block of NOW cells as read-only output: grey, centered, bordered
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
        With Target
            .Interior.Color = RGB(242, 242, 242)
            .Font.Color = RGB(64, 64, 64)
            .Font.Italic = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        DEMO_Set_RangeBorder Target

End Sub

Private Sub Demo_AddChoiceList( _
    ByVal WS As Worksheet, _
    ByVal ValueRange As Range, _
    ByVal ListRange As Range, _
    ByVal Choices As Variant)
'
'------------------------------------------------------------------------------
'                         ADD A DROP-DOWN CHOICE LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Write the choices into a hidden list range, merge the value range and
'   turn it into a drop-down of those choices, the first one selected
'
' WHY THIS EXISTS
'   A list validation that refers to cells works with every list separator.
'   A literal list in Formula1 depends on the regional settings
'
' INPUTS
'   WS
'     The demo sheet
'
'   ValueRange
'     The cells that hold the choice; they are merged into one
'
'   ListRange
'     One column with one cell per choice, in a hidden column
'
'   Choices
'     A zero-based array of the choice texts
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes the choices down ListRange, one per cell
'   - Merges ValueRange and replaces its validation with a list of ListRange
'   - Selects the first choice
'
' ERROR POLICY
'   - Lets an unexpected error reach Demo_CreateDemoSheet, which raises it
'
' DEPENDENCIES
'   - Range.Validation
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
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_AddChoiceList"

    Dim ChoiceIndex As Long 'Choice being written

'------------------------------------------------------------------------------
' WRITE CHOICES
'------------------------------------------------------------------------------
        For ChoiceIndex = LBound(Choices) To UBound(Choices)
            ListRange.Cells(ChoiceIndex - LBound(Choices) + 1, 1).Value = _
                Choices(ChoiceIndex)
        Next ChoiceIndex

'------------------------------------------------------------------------------
' BUILD DROP-DOWN
'------------------------------------------------------------------------------
        ValueRange.Merge
        ValueRange.HorizontalAlignment = xlLeft

        With ValueRange.Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                Formula1:="=" & ListRange.Address(True, True)
            .IgnoreBlank = False
            .InCellDropdown = True
        End With

        ValueRange.Cells(1, 1).Value = Choices(LBound(Choices))

End Sub

Private Sub Demo_SetSelectionProfile(ByVal CallerProc As String, ByVal _
    RibbonSelected As Boolean, ByVal StatusBarSelected As Boolean, ByVal _
    ScrollBarsSelected As Boolean, ByVal FormulaBarSelected As Boolean, ByVal _
    HeadingsSelected As Boolean, ByVal WorkbookTabsSelected As Boolean, ByVal _
    GridlinesSelected As Boolean, ByVal TitleBarSelected As Boolean)
'
'------------------------------------------------------------------------------
'                      WRITE CHECK BOX SELECTION PROFILE
'------------------------------------------------------------------------------
' PURPOSE
'   Set all demo check boxes in one call according to the supplied Boolean
'   selection profile
'
' WHY THIS EXISTS
'   SELECT ALL and CLEAR ALL both write all eight check boxes. A shared
'   writer keeps them concise and consistent
'
' INPUTS
'   CallerProc
'     Public caller procedure name used for diagnostics
'
'   RibbonSelected
'     Requested checked state of the Ribbon check box
'
'   StatusBarSelected
'     Requested checked state of the StatusBar check box
'
'   ScrollBarsSelected
'     Requested checked state of the ScrollBars check box
'
'   FormulaBarSelected
'     Requested checked state of the FormulaBar check box
'
'   HeadingsSelected
'     Requested checked state of the Headings check box
'
'   WorkbookTabsSelected
'     Requested checked state of the WorkbookTabs check box
'
'   GridlinesSelected
'     Requested checked state of the Gridlines check box
'
'   TitleBarSelected
'     Requested checked state of the TitleBar check box
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Resolves the demo worksheet
'   - Writes each flag to its check box with DEMO_CB_TrySetState, in the
'     order Ribbon, StatusBar, ScrollBars, FormulaBar, Headings,
'     WorkbookTabs, Gridlines, TitleBar
'   - A control that cannot be written is logged under CallerProc and the
'     remaining controls are still written
'
' ERROR POLICY
'   - Does NOT raise to callers
'   - Per-control failures are written to the Immediate Window
'
' DEPENDENCIES
'   - DEMO_CB_TrySetState
'   - Demo_LogFailure
'
' NOTES
'   CallerProc only names the caller in diagnostics; the check box names are
'   the CB_ constants
'
' UPDATED
'   2026-07-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_SetSelectionProfile"

    Dim WS      As Worksheet    'Demo worksheet
    Dim FailMsg As String       'Diagnostic message from the writer helper

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        Set WS = ThisWorkbook.Worksheets(DEMO_SHEET_NAME)

'------------------------------------------------------------------------------
' WRITE SELECTION PROFILE
'------------------------------------------------------------------------------
        If Not DEMO_CB_TrySetState(WS, CB_RIBBON, RibbonSelected, FailMsg) _
            Then
            Demo_LogFailure CallerProc, CB_RIBBON, FailMsg
        End If
        If Not DEMO_CB_TrySetState(WS, CB_STATUSBAR, StatusBarSelected, _
            FailMsg) Then
            Demo_LogFailure CallerProc, CB_STATUSBAR, FailMsg
        End If
        If Not DEMO_CB_TrySetState(WS, CB_SCROLLBARS, ScrollBarsSelected, _
            FailMsg) Then
            Demo_LogFailure CallerProc, CB_SCROLLBARS, FailMsg
        End If
        If Not DEMO_CB_TrySetState(WS, CB_FORMULABAR, FormulaBarSelected, _
            FailMsg) Then
            Demo_LogFailure CallerProc, CB_FORMULABAR, FailMsg
        End If
        If Not DEMO_CB_TrySetState(WS, CB_HEADINGS, HeadingsSelected, _
            FailMsg) Then
            Demo_LogFailure CallerProc, CB_HEADINGS, FailMsg
        End If
        If Not DEMO_CB_TrySetState(WS, CB_WORKBOOKTABS, _
            WorkbookTabsSelected, FailMsg) Then
            Demo_LogFailure CallerProc, CB_WORKBOOKTABS, FailMsg
        End If
        If Not DEMO_CB_TrySetState(WS, CB_GRIDLINES, GridlinesSelected, _
            FailMsg) Then
            Demo_LogFailure CallerProc, CB_GRIDLINES, FailMsg
        End If
        If Not DEMO_CB_TrySetState(WS, CB_TITLEBAR, TitleBarSelected, _
            FailMsg) Then
            Demo_LogFailure CallerProc, CB_TITLEBAR, FailMsg
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        Demo_LogFailure CallerProc, "Unexpected", Demo_GetRuntimeErrorText
        Resume SafeExit

End Sub

Private Function Demo_HasAnySelectedChange(ByVal RibbonVis As UIVisibility, _
    ByVal StatusBarVis As UIVisibility, ByVal ScrollBarsVis As UIVisibility, ByVal _
    FormulaBarVis As UIVisibility, ByVal HeadingsVis As UIVisibility, ByVal _
    WorkbookTabsVis As UIVisibility, ByVal GridlinesVis As UIVisibility, ByVal _
    TitleBarVis As UIVisibility) As Boolean
'
'------------------------------------------------------------------------------
'                          DETECT ANY SELECTED CHANGE
'------------------------------------------------------------------------------
' PURPOSE
'   Determine whether at least one UI element has been selected for change
'
' WHY THIS EXISTS
'   The demo macros should inform the user when no check boxes are selected,
'   rather than silently doing nothing
'
' RETURNS
'   TRUE  => at least one argument differs from UI_LeaveUnchanged
'   FALSE => all arguments are UI_LeaveUnchanged
'
' UPDATED
'   2026-07-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN RESULT
'------------------------------------------------------------------------------
        Demo_HasAnySelectedChange = (RibbonVis <> UI_LeaveUnchanged Or _
            StatusBarVis <> UI_LeaveUnchanged Or ScrollBarsVis <> UI_LeaveUnchanged _
            Or FormulaBarVis <> UI_LeaveUnchanged Or HeadingsVis <> _
            UI_LeaveUnchanged Or WorkbookTabsVis <> UI_LeaveUnchanged Or _
            GridlinesVis <> UI_LeaveUnchanged Or TitleBarVis <> UI_LeaveUnchanged)

End Function

'
'------------------------------------------------------------------------------
'
'                  PRIVATE CHECKBOX/STATE TRANSLATION HELPERS
'
'------------------------------------------------------------------------------
'

Private Function Demo_CheckBoxToUIVisibility(ByVal WS As Worksheet, ByVal _
    CheckBoxName As String, ByVal SelectedVisibility As UIVisibility, ByVal _
    CallerProc As String) As UIVisibility
'
'------------------------------------------------------------------------------
'                         MAP CHECK BOX TO VISIBILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Convert the checked state of a demo worksheet check box into a tri-state
'   UIVisibility value suitable for UI_SetExcelUI
'
' WHY THIS EXISTS
'   The demo uses check boxes to express selection semantics:
'     - checked   => affect this UI element
'     - unchecked => leave this UI element unchanged
'
' INPUTS
'   WS
'     Demo worksheet containing the check box control
'
'   CheckBoxName
'     Name of the Forms or ActiveX check box
'
'   SelectedVisibility
'     The visibility to apply when the check box is checked:
'       - UI_Show
'       - UI_Hide
'
'   CallerProc
'     Calling procedure name used for diagnostics
'
' RETURNS
'   UI_Show / UI_Hide when the check box is checked
'   UI_LeaveUnchanged when the check box is unchecked or unavailable
'
' ERROR POLICY
'   - Does NOT raise to callers
'   - Missing or invalid controls are written to the Immediate Window and
'     treated as UI_LeaveUnchanged
'
' DEPENDENCIES
'   - DEMO_CB_TryGetState
'   - Demo_LogFailure
'
' UPDATED
'   2026-07-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_CheckBoxToUIVisibility"

    Dim IsChecked   As Boolean  'Resolved check-box state
    Dim FailMsg     As String   'Diagnostic message from the reader helper

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Default to UI_LeaveUnchanged unless a checked state is confirmed
        Demo_CheckBoxToUIVisibility = UI_LeaveUnchanged

'------------------------------------------------------------------------------
' READ CHECK-BOX STATE
'------------------------------------------------------------------------------
        If Not DEMO_CB_TryGetState(WS, CheckBoxName, IsChecked, FailMsg) _
            Then
        'Log the control-resolution failure and keep UI_LeaveUnchanged
            Demo_LogFailure CallerProc, CheckBoxName, FailMsg
            Exit Function
        End If

'------------------------------------------------------------------------------
' MAP CHECK-BOX STATE TO TRI-STATE VISIBILITY
'------------------------------------------------------------------------------
    'Apply the requested visibility only when the check box is checked
        If IsChecked Then
            Demo_CheckBoxToUIVisibility = SelectedVisibility
        Else
            Demo_CheckBoxToUIVisibility = UI_LeaveUnchanged
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                        PRIVATE UI-STATE READ HELPERS
'
'------------------------------------------------------------------------------
'

Private Function Demo_TryGetRibbonVisibility(ByRef IsVisible As Boolean, ByRef _
    FailMsg As String) As Boolean
'
'------------------------------------------------------------------------------
'                            READ RIBBON VISIBILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Attempt to read current Ribbon visibility
'
' WHY THIS EXISTS
'   The NOW column shows the current Ribbon state, but Ribbon visibility is
'   not exposed through a simple dedicated Application Boolean property
'
' INPUTS
'   IsVisible
'     Receives current Ribbon visibility on success
'
'   FailMsg
'     Receives a diagnostic reason when the function returns FALSE
'
' RETURNS
'   TRUE  => Ribbon visibility was read successfully
'   FALSE => read failed
'
' BEHAVIOR
'   - First attempts CommandBars("Ribbon").Visible
'   - Falls back to an Excel4 macro read when needed
'
' ERROR POLICY
'   - Does NOT raise to callers
'   - Returns FALSE and populates FailMsg on failure
'
' DEPENDENCIES
'   - Application.CommandBars("Ribbon").Visible
'   - Application.ExecuteExcel4Macro (Get.ToolBar)
'   - Demo_GetRuntimeErrorText
'
' NOTES
'   FailMsg carries the error of the Excel4 fallback, the last read tried, as
'   "<number>: <description>"; an unexpected error is reported through
'   Demo_GetRuntimeErrorText
'
' UPDATED
'   2026-07-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_TryGetRibbonVisibility"

    Dim ValueOut    As Variant  'Fallback Excel4 macro result

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
    'Initialize outputs and default result
        Demo_TryGetRibbonVisibility = False
        IsVisible = False
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' TRY COMMANDBARS
'------------------------------------------------------------------------------
    'Attempt to read Ribbon visibility from the CommandBars collection
        On Error Resume Next
        IsVisible = Application.CommandBars("Ribbon").Visible
        If Err.Number = 0 Then
            On Error GoTo ErrorHandler
            Demo_TryGetRibbonVisibility = True
            GoTo SafeExit
        End If
        Err.Clear
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' TRY EXCEL4 MACRO FALLBACK
'------------------------------------------------------------------------------
    'Attempt a fallback read using an Excel4 macro
        On Error Resume Next
        ValueOut = _
            Application.ExecuteExcel4Macro("Get.ToolBar(7,""Ribbon"")")
        If Err.Number = 0 Then
            On Error GoTo ErrorHandler
            IsVisible = CBool(ValueOut)
            Demo_TryGetRibbonVisibility = True
            GoTo SafeExit
        End If
        FailMsg = CStr(Err.Number) & ": " & Err.Description
        Err.Clear
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailMsg = Demo_GetRuntimeErrorText

End Function

#If VBA7 Then
Private Function Demo_TryGetFrameCaptionVisible( _
    ByVal FrameHwnd As LongPtr, _
    ByRef IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Private Function Demo_TryGetFrameCaptionVisible( _
    ByVal FrameHwnd As Long, _
    ByRef IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                          READ TITLE BAR VISIBILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Attempt to read the title-bar visibility of one Excel frame, named by its
'   handle
'
' WHY THIS EXISTS
'   Title-bar state is managed through WinAPI in EXCEL_UI, so the demo needs a
'   corresponding read-side helper for the NOW column
'
' INPUTS
'   FrameHwnd
'     The frame to read: the Window.hWnd of the window the caller describes
'
'   IsVisible
'     Receives current title-bar visibility on success: TRUE only when the
'     complete WS_CAPTION mask (WS_BORDER and WS_DLGFRAME) is set
'
'   FailMsg
'     Receives a diagnostic reason when the function returns FALSE
'
' RETURNS
'   TRUE  => title-bar visibility was read successfully
'   FALSE => read failed
'
' BEHAVIOR
'   - Fails when FrameHwnd is zero
'   - Clears the thread last-error, reads GWL_STYLE with the API of the
'     compilation branch and captures Err.LastDllError in the next statement
'   - A zero style with a non-zero captured error is a failure; a zero style
'     with a zero error is a valid style
'   - Sets IsVisible when the complete WS_CAPTION mask is set
'
' ERROR POLICY
'   - Does NOT raise to callers
'   - Returns FALSE and populates FailMsg on failure
'
' DEPENDENCIES
'   - Demo_SetLastError (kernel32 SetLastError)
'   - Demo_GetWindowLongPtr or Demo_GetWindowLong (user32), by compilation
'     branch
'   - Err.LastDllError
'   - Demo_GetRuntimeErrorText
'
' NOTES
'   The read uses this module's own Declare statements and does not call
'   M_EXCEL_UI_TITLEBAR. The caller passes the frame of the window it reads
'   everything else from, so the title bar and the window-level cells describe
'   the same window (#22)
'
' WINAPI ERROR CAPTURE
'   SetLastError 0, the style read into a local and the Err.LastDllError
'   capture are three adjacent statements in every compilation branch, as in
'   src/. GetWindowLong[Ptr] can return zero legitimately, so only a zero
'   style with a non-zero captured error is a failure.
'
' HISTORY
'   2026-12-17 - Reads the frame the caller names instead of Application.Hwnd,
'                and was renamed from Demo_TryGetFrameCaptionVisible (#22).
'   2026-11-18 - Tests the complete WS_CAPTION mask instead of any caption
'                bit (#6).
'   2026-11-15 - Err.LastDllError captured right after the call (#144).
'   2026-07-25
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_TryGetFrameCaptionVisible"

#If VBA7 Then
    Dim StyleValue  As LongPtr  'Current window style value
#Else
    Dim StyleValue  As Long 'Current window style value
#End If
    Dim LastErr As Long 'Last Win32 error after API call

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
    'Initialize outputs and default result
        Demo_TryGetFrameCaptionVisible = False
        IsVisible = False
        FailMsg = vbNullString
    'Reject invalid window handle deterministically
        If FrameHwnd = 0 Then
            FailMsg = "invalid Excel window handle"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' READ WINDOW STYLE
'------------------------------------------------------------------------------
    'Clear last-error state before the API call
        Demo_SetLastError 0

    #If VBA7 Then
        #If Win64 Then
    'Read the current window style using the 64-bit API
        StyleValue = Demo_GetWindowLongPtr(FrameHwnd, DEMO_GWL_STYLE)
        #Else
    'Read the current window style using the 32-bit API under VBA7
        StyleValue = Demo_GetWindowLong(FrameHwnd, DEMO_GWL_STYLE)
        #End If
    #Else
    'Read the current window style using the legacy 32-bit API
        StyleValue = Demo_GetWindowLong(FrameHwnd, DEMO_GWL_STYLE)
    #End If

    'Capture the native error in the very next statement, before any other
    'call or On Error statement can replace it
        LastErr = Err.LastDllError

    'A zero style with a captured error of zero is a valid zero; a zero style
    'with a non-zero captured error is a failure
        If StyleValue = 0 And LastErr <> 0 Then
            FailMsg = "GetWindowLong/GetWindowLongPtr failed reading the window style; " & _
                "Err.LastDllError=" & CStr(LastErr) & "; hWnd=" & CStr(FrameHwnd)
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' MAP STYLE TO TITLE-BAR VISIBILITY
'------------------------------------------------------------------------------
    'Treat the complete caption mask as the title-bar visibility signal.
    'WS_CAPTION is WS_BORDER Or WS_DLGFRAME; one of the two is not a caption.
        IsVisible = ((StyleValue And DEMO_WS_CAPTION) = DEMO_WS_CAPTION)

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
        Demo_TryGetFrameCaptionVisible = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailMsg = Demo_GetRuntimeErrorText

End Function

'
'------------------------------------------------------------------------------
'
'                             PRIVATE DIAGNOSTICS
'
'------------------------------------------------------------------------------
'

Private Function Demo_GetRuntimeErrorText() As String

'
'------------------------------------------------------------------------------
'                           BUILD RUNTIME ERROR TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Build a consistent runtime diagnostic string from the active Err object
'
' WHY THIS EXISTS
'   Multiple routines in this module need the same failure-text formatting
'
' RETURNS
'   String
'     Best-effort diagnostic text including Err.Number, Err.Description,
'     Err.Source when available, and Erl when available
'
' ERROR POLICY
'   Does NOT raise
'
' NOTES
'   The Err object is read before the On Error statement, not after. Any form of
'   On Error resets Err, so the obvious ordering silently produces "0:" with an
'   empty description for every diagnostic this builder is asked to format.
'
' HISTORY
'   2026-08-21 - Capture Err before suppressing errors, so diagnostics carry the
'                failure they were invoked to describe.
'   2026-07-25
'
' UPDATED
'   2026-08-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_DEMO.Demo_GetRuntimeErrorText"

    Dim ErrNumber       As Long     'Err.Number captured on entry
    Dim ErrDescription  As String   'Err.Description captured on entry
    Dim ErrSource       As String   'Err.Source captured on entry
    Dim ErrLine         As Long     'Erl captured on entry

'------------------------------------------------------------------------------
' CAPTURE ERROR STATE
'------------------------------------------------------------------------------
    'Read the Err object BEFORE any On Error statement. Any form of On Error
    'resets Err, so a read taken afterwards returns zero and an empty
    'description, and every diagnostic this builder produces reports "0:" with
    'nothing after it.
        ErrNumber = Err.Number
        ErrDescription = Err.Description
        ErrSource = Err.Source
        ErrLine = Erl

'------------------------------------------------------------------------------
' SUPPRESS FORMATTING ERRORS
'------------------------------------------------------------------------------
    'Protect callers from any unexpected issue while formatting the diagnostic
        On Error Resume Next

'------------------------------------------------------------------------------
' BUILD ERROR TEXT
'------------------------------------------------------------------------------
        Demo_GetRuntimeErrorText = CStr(ErrNumber) & ": " & ErrDescription & _
            IIf(Len(ErrSource) > 0, " | Source: " & ErrSource, vbNullString) & _
            IIf(ErrLine <> 0, " | Line: " & CStr(ErrLine), vbNullString)

End Function

Private Sub Demo_LogFailure(ByVal ProcName As String, ByVal Stage As String, _
    ByVal Detail As String)
'
'------------------------------------------------------------------------------
'                       LOG FAILURE TO IMMEDIATE WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Write a consistent diagnostic line to the Immediate Window for the demo
'   module
'
' WHY THIS EXISTS
'   The demo uses fail-soft behavior and needs a single place to format
'   diagnostics consistently
'
' INPUTS
'   ProcName
'     Procedure name associated with the failure
'
'   Stage
'     Logical stage associated with the failure
'
'   Detail
'     Failure detail to append
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Suppresses any unexpected logging failure locally
'
' UPDATED
'   2026-07-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Protect callers from any unexpected logging failure
        On Error Resume Next

'------------------------------------------------------------------------------
' WRITE DIAGNOSTIC LINE
'------------------------------------------------------------------------------
        Debug.Print ProcName & " failed @ " & Stage & " | " & Detail

End Sub
