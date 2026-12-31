Attribute VB_Name = "M_EXCEL_UI_ADDIN"

Option Explicit

'
'==============================================================================
' MODULE: M_EXCEL_UI_ADDIN
'==============================================================================
' PURPOSE
'   The Ribbon callbacks and the recovery shortcut of the Excel UI add-in
'
' WHY THIS EXISTS
'   The add-in gives the public API to users who do not write VBA: an "Excel
'   UI" tab acts on the active window, and Ctrl+Shift+U shows every element
'   again when the Ribbon, and the tab with it, is hidden
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - AddIn_OnLoad keeps the Ribbon object and registers the shortcut
'   - AddIn_OnToggle shows or hides one element in the active window, and
'     AddIn_GetPressed reports whether that element is visible
'   - AddIn_GetEnabled disables a toggle button whose element cannot be read,
'     and RESTORE and CLEAR while there is no snapshot
'   - AddIn_OnAction captures, restores or clears the snapshot, shows every
'     element, or reads the elements again
'   - Auto_Close gives the shortcut back to Excel when the add-in closes
'
' ERROR POLICY
'   - No callback raises: an error in a callback would disable its control
'     for the session. A failure is shown in a message box that names the
'     control by its label on the tab
'   - AddIn_SetElement, AddIn_RunAction, AddIn_ReadElement and
'     AddIn_IsControlEnabled return a value instead of raising or showing a
'     message, so a script can call them
'
' DEPENDENCIES
'   - M_EXCEL_UI: UI_SetExcelUI_WithResult, UI_CaptureExcelUIState_WithResult,
'     UI_ResetExcelUIToSnapshot_WithResult, UI_ClearExcelUIStateSnapshot and
'     UI_HasExcelUIStateSnapshot
'   - M_EXCEL_UI_RUNTIME: UI_RuntimeTryGetRibbonVisible,
'     UI_RuntimeTryGetBooleanProperty and UI_RuntimeBuildErrorText
'   - M_EXCEL_UI_TITLEBAR: UI_TryGetTitleBarVisible
'   - The Microsoft Office object library: IRibbonUI and IRibbonControl
'   - addin/customUI14.xml, which names the callbacks and the control ids
'
' NOTES
'   - Every element action targets the active window. The Ribbon, the status
'     bar, the scroll bars and the formula bar belong to the application in
'     Excel, so they change for every window
'   - The Ribbon caches what AddIn_GetPressed and AddIn_GetEnabled return.
'     The tab reads the elements again after each action and on REFRESH, not
'     when another window becomes active or a workbook opens
'   - The shortcut replaces Excel's own Ctrl+Shift+U, which expands the
'     formula bar, while the add-in is open. Application.OnKey cannot be read,
'     so Auto_Close gives the key back to Excel, not to an earlier owner
'
' PUBLIC SURFACE
'   - The Ribbon callbacks AddIn_OnLoad, AddIn_OnToggle, AddIn_GetPressed,
'     AddIn_GetEnabled and AddIn_OnAction
'   - AddIn_ShowAllUI, the macro of the shortcut, and Auto_Close
'   - AddIn_SetElement, AddIn_RunAction, AddIn_ReadElement and
'     AddIn_IsControlEnabled, which the callbacks and tools\Check-EXCEL_UI.ps1
'     call; tools\Build-EXCEL_UI-AddIn.ps1 calls AddIn_RunAction and
'     AddIn_ReadElement
'
' AUTHOR
'   Daniele Penza
'
' VERSION
'   1.3.0
'
' HISTORY
'   2026-12-23 - Created for the add-in distribution (#388).
'   2026-12-24 - Messages name controls by their label; an unreadable element
'                or a missing snapshot disables its buttons (#405).
'
' UPDATED
'   2026-12-24
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'The recovery shortcut, Ctrl+Shift+U, and the macro it runs
    Private Const SHORTCUT_KEY      As String = "^+u"
    Private Const SHORTCUT_MACRO    As String = "AddIn_ShowAllUI"

    'Control ids of addin/customUI14.xml: one toggle button per element
    Private Const ID_RIBBON         As String = "tglRibbon"
    Private Const ID_STATUSBAR      As String = "tglStatusBar"
    Private Const ID_SCROLLBARS     As String = "tglScrollBars"
    Private Const ID_FORMULABAR     As String = "tglFormulaBar"
    Private Const ID_HEADINGS       As String = "tglHeadings"
    Private Const ID_WORKBOOKTABS   As String = "tglWorkbookTabs"
    Private Const ID_GRIDLINES      As String = "tglGridlines"
    Private Const ID_TITLEBAR       As String = "tglTitleBar"

    'Control ids of addin/customUI14.xml: the buttons
    Private Const ID_CAPTURE    As String = "btnCapture"
    Private Const ID_RESTORE    As String = "btnRestore"
    Private Const ID_CLEAR      As String = "btnClear"
    Private Const ID_SHOWALL    As String = "btnShowAll"
    Private Const ID_REFRESH    As String = "btnRefresh"

    'Text AddIn_ReadElement returns
    Private Const STATE_VISIBLE As String = "VISIBLE"
    Private Const STATE_HIDDEN  As String = "HIDDEN"
    Private Const STATE_UNKNOWN As String = "UNKNOWN: "

    'Title of the message boxes
    Private Const MESSAGE_TITLE As String = "Excel UI"

'------------------------------------------------------------------------------
' PRIVATE MODULE STATE
'------------------------------------------------------------------------------
    Private mRibbon As IRibbonUI    'The add-in's Ribbon, kept by AddIn_OnLoad


'
'------------------------------------------------------------------------------
'
'                               RIBBON CALLBACKS
'
'------------------------------------------------------------------------------
'

Public Sub AddIn_OnLoad(ByVal Ribbon As IRibbonUI)

'
'------------------------------------------------------------------------------
'                         KEEP THE RIBBON AND THE KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Keep the add-in's Ribbon and register the recovery shortcut
'
' WHY THIS EXISTS
'   Excel calls it when it loads the add-in's tab, which is when the add-in
'   opens. The tab can then be refreshed after each action, and the shortcut
'   works from the first moment the add-in is open
'
' INPUTS
'   Ribbon
'     The Ribbon of the add-in, which Excel passes
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Keeps Ribbon in mRibbon
'   - Assigns Ctrl+Shift+U to AddIn_ShowAllUI of this add-in
'
' ERROR POLICY
'   - Does not raise; a failure is shown in a message box
'
' DEPENDENCIES
'   - Application.OnKey
'   - AddIn_ShowMessage
'
' NOTES
'   The macro is qualified with the add-in's file name, its apostrophes
'   doubled, so the key reaches this add-in whichever workbook is active
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_OnLoad"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' KEEP THE RIBBON AND REGISTER THE SHORTCUT
'------------------------------------------------------------------------------
    'Keep the Ribbon, so later actions can refresh the tab
        Set mRibbon = Ribbon
    'Assign the recovery shortcut to this add-in's macro
        Application.OnKey SHORTCUT_KEY, _
            "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!" & SHORTCUT_MACRO

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        AddIn_ShowMessage "Loading the add-in", PROC_NAME & ": " & UI_RuntimeBuildErrorText
        Resume SafeExit

End Sub

Public Sub AddIn_OnToggle(ByVal Control As IRibbonControl, ByVal Pressed As Boolean)

'
'------------------------------------------------------------------------------
'                           SHOW OR HIDE ONE ELEMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Show or hide the element of a toggle button in the active window
'
' WHY THIS EXISTS
'   The onAction callback of the eight toggle buttons of the tab
'
' INPUTS
'   Control
'     The toggle button; its Id names the element
'
'   Pressed
'     True to show the element, False to hide it
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Applies the change through AddIn_SetElement
'   - Shows a message that names the element by its label when the API
'     reports a failure
'   - Reads every element again, so the tab shows what Excel shows
'
' ERROR POLICY
'   - Does not raise; a failure is shown in a message box
'
' DEPENDENCIES
'   - AddIn_SetElement
'   - AddIn_ControlLabel
'   - AddIn_ShowMessage
'   - AddIn_RefreshTab
'
' NOTES
'   None
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_OnToggle"

    Dim ResultText  As String   'Failure text; empty when the change succeeded
    Dim ActionName  As String   'The change, named by the label of the element

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' APPLY THE CHANGE
'------------------------------------------------------------------------------
    'Apply the change through the public API
        ResultText = AddIn_SetElement(Control.Id, Pressed)
    'Name the change by the label the user pressed
        If Pressed Then
            ActionName = "Show " & AddIn_ControlLabel(Control.Id)
        Else
            ActionName = "Hide " & AddIn_ControlLabel(Control.Id)
        End If
        AddIn_ShowMessage ActionName, ResultText

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        AddIn_RefreshTab
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        AddIn_ShowMessage "Show or hide", PROC_NAME & ": " & UI_RuntimeBuildErrorText
        Resume SafeExit

End Sub

Public Sub AddIn_GetPressed(ByVal Control As IRibbonControl, ByRef ReturnedVal As Variant)

'
'------------------------------------------------------------------------------
'                       REPORT WHETHER AN ELEMENT SHOWS
'------------------------------------------------------------------------------
' PURPOSE
'   Tell the Ribbon whether the element of a toggle button is visible
'
' WHY THIS EXISTS
'   The getPressed callback of the eight toggle buttons, so a pressed button
'   means a visible element
'
' INPUTS
'   Control
'     The toggle button; its Id names the element
'
'   ReturnedVal
'     Receives True when the element is visible
'
' RETURNS
'   Nothing; the answer is in ReturnedVal
'
' BEHAVIOR
'   - Reads the element through AddIn_ReadElement
'   - Returns False when the element is hidden or cannot be read;
'     AddIn_GetEnabled disables the toggle button in the second case
'
' ERROR POLICY
'   - Does not raise and shows no message: Excel calls it while it draws the
'     tab
'
' DEPENDENCIES
'   - AddIn_ReadElement
'
' NOTES
'   None
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'Named for the house style; the callback reports no failure
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_GetPressed"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        ReturnedVal = False

'------------------------------------------------------------------------------
' READ THE ELEMENT
'------------------------------------------------------------------------------
        ReturnedVal = (AddIn_ReadElement(Control.Id) = STATE_VISIBLE)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        ReturnedVal = False
        Resume SafeExit

End Sub

Public Sub AddIn_GetEnabled(ByVal Control As IRibbonControl, ByRef ReturnedVal As Variant)

'
'------------------------------------------------------------------------------
'                       REPORT WHETHER A CONTROL CAN ACT
'------------------------------------------------------------------------------
' PURPOSE
'   Tell the Ribbon whether a toggle button, RESTORE or CLEAR can be pressed
'
' WHY THIS EXISTS
'   The getEnabled callback of the eight toggle buttons and of RESTORE and
'   CLEAR. A toggle button whose element cannot be read would otherwise look
'   like a hidden element, and RESTORE and CLEAR can only fail without a
'   snapshot
'
' INPUTS
'   Control
'     The control; its Id names the element or the action
'
'   ReturnedVal
'     Receives True when the control can be pressed
'
' RETURNS
'   Nothing; the answer is in ReturnedVal
'
' BEHAVIOR
'   - Asks AddIn_IsControlEnabled
'   - Returns True when the answer cannot be computed, so a control is never
'     disabled by an error of this callback
'
' ERROR POLICY
'   - Does not raise and shows no message: Excel calls it while it draws the
'     tab
'
' DEPENDENCIES
'   - AddIn_IsControlEnabled
'
' NOTES
'   SHOW ALL UI, REFRESH and CAPTURE have no getEnabled and stay enabled, so
'   the tab always offers a way to read the elements again
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'Named for the house style; the callback reports no failure
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_GetEnabled"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        ReturnedVal = True

'------------------------------------------------------------------------------
' DECIDE
'------------------------------------------------------------------------------
        ReturnedVal = AddIn_IsControlEnabled(Control.Id)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        ReturnedVal = True
        Resume SafeExit

End Sub

Public Sub AddIn_OnAction(ByVal Control As IRibbonControl)

'
'------------------------------------------------------------------------------
'                           RUN A BUTTON OF THE TAB
'------------------------------------------------------------------------------
' PURPOSE
'   Run the action of a button of the tab
'
' WHY THIS EXISTS
'   The onAction callback of the CAPTURE, RESTORE, CLEAR, SHOW ALL and
'   REFRESH buttons
'
' INPUTS
'   Control
'     The button; its Id names the action
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Runs the action through AddIn_RunAction
'   - Shows a message that names the button by its label when the API
'     reports a failure
'   - Reads every element again, so the tab shows what Excel shows
'
' ERROR POLICY
'   - Does not raise; a failure is shown in a message box
'
' DEPENDENCIES
'   - AddIn_RunAction
'   - AddIn_ControlLabel
'   - AddIn_ShowMessage
'   - AddIn_RefreshTab
'
' NOTES
'   None
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_OnAction"

    Dim ResultText  As String   'Failure text; empty when the action succeeded

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RUN THE ACTION
'------------------------------------------------------------------------------
    'Run the action and name it by the label the user pressed
        ResultText = AddIn_RunAction(Control.Id)
        AddIn_ShowMessage AddIn_ControlLabel(Control.Id), ResultText

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        AddIn_RefreshTab
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        AddIn_ShowMessage "Excel UI action", PROC_NAME & ": " & UI_RuntimeBuildErrorText
        Resume SafeExit

End Sub

'
'------------------------------------------------------------------------------
'
'                         SHORTCUT AND ADD-IN LIFETIME
'
'------------------------------------------------------------------------------
'

Public Sub AddIn_ShowAllUI()

'
'------------------------------------------------------------------------------
'                          SHOW EVERY MANAGED ELEMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Show the Ribbon and title bar of the active window and every other
'   managed element in every window
'
' WHY THIS EXISTS
'   The macro of Ctrl+Shift+U. Hiding the Ribbon hides the add-in's tab too,
'   so the key is the way back that needs no Ribbon
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Runs the SHOW ALL action of the tab
'   - Shows a message when the API reports a failure
'   - Reads every element again, so the tab shows what Excel shows
'
' ERROR POLICY
'   - Does not raise; a failure is shown in a message box
'
' DEPENDENCIES
'   - AddIn_RunAction
'   - AddIn_ShowMessage
'   - AddIn_RefreshTab
'
' NOTES
'   None
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_ShowAllUI"

    Dim ResultText  As String   'Failure text; empty when every element shows

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' SHOW EVERY ELEMENT
'------------------------------------------------------------------------------
    'Run the action of the SHOW ALL UI button
        ResultText = AddIn_RunAction(ID_SHOWALL)
        AddIn_ShowMessage AddIn_ControlLabel(ID_SHOWALL), ResultText

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        AddIn_RefreshTab
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        AddIn_ShowMessage "Show all UI", PROC_NAME & ": " & UI_RuntimeBuildErrorText
        Resume SafeExit

End Sub

Public Sub Auto_Close()

'
'------------------------------------------------------------------------------
'                       GIVE THE SHORTCUT BACK TO EXCEL
'------------------------------------------------------------------------------
' PURPOSE
'   Give Ctrl+Shift+U back to Excel when the add-in closes
'
' WHY THIS EXISTS
'   A key left assigned to a closed add-in would make Excel open the add-in
'   again to run its macro. Excel runs Auto_Close when the add-in is unloaded
'   from the Add-ins dialog and when Excel quits
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Removes the assignment of Ctrl+Shift+U
'   - Forgets the Ribbon
'
' ERROR POLICY
'   - Does not raise and shows no message: Excel is closing the add-in
'
' DEPENDENCIES
'   - Application.OnKey
'
' NOTES
'   The name is fixed by Excel, so it does not follow the AddIn_ prefix
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RELEASE THE SHORTCUT
'------------------------------------------------------------------------------
    'Nothing here may stop Excel from closing the add-in
        On Error Resume Next
        Application.OnKey SHORTCUT_KEY
        Set mRibbon = Nothing
        On Error GoTo 0

End Sub

'
'------------------------------------------------------------------------------
'
'                                ACTIONS BY ID
'
'------------------------------------------------------------------------------
'

Public Function AddIn_SetElement( _
    ByVal ControlId As String, _
    ByVal IsVisible As Boolean) _
    As String
'
'------------------------------------------------------------------------------
'                    SHOW OR HIDE ONE ELEMENT BY CONTROL ID
'------------------------------------------------------------------------------
' PURPOSE
'   Show or hide one managed element in the active window and return the
'   failures the API reported
'
' WHY THIS EXISTS
'   AddIn_OnToggle needs it, and tools\Check-EXCEL_UI.ps1 calls it through
'   Application.Run, which cannot pass a Ribbon control
'
' INPUTS
'   ControlId
'     The id of a toggle button of addin/customUI14.xml
'
'   IsVisible
'     True to show the element, False to hide it
'
' RETURNS
'   String
'     Empty when the change succeeded; otherwise the failures, one per line
'
' BEHAVIOR
'   - Calls UI_SetExcelUI_WithResult for that element only, with
'     UI_TargetActiveWindow; the seven others are left unchanged
'
' ERROR POLICY
'   - Does not raise; an unknown id or an unexpected error is returned as
'     text
'
' DEPENDENCIES
'   - UI_SetExcelUI_WithResult
'   - AddIn_FailureText
'
' NOTES
'   None
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_SetElement"

    Dim Visibility      As UIVisibility 'UI_Show or UI_Hide
    Dim Succeeded       As Boolean      'Structured result flag
    Dim FailureCount    As Long         'Structured result failure count
    Dim FailureList     As Variant      'Structured result failure list

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        If IsVisible Then
            Visibility = UI_Show
        Else
            Visibility = UI_Hide
        End If

'------------------------------------------------------------------------------
' APPLY THE CHANGE TO THE ELEMENT OF THE CONTROL
'------------------------------------------------------------------------------
        Select Case ControlId
            Case ID_RIBBON
                Succeeded = UI_SetExcelUI_WithResult(Ribbon:=Visibility, _
                    FailureCount:=FailureCount, FailureList:=FailureList, TargetScope:=UI_TargetActiveWindow)
            Case ID_STATUSBAR
                Succeeded = UI_SetExcelUI_WithResult(StatusBar:=Visibility, _
                    FailureCount:=FailureCount, FailureList:=FailureList, TargetScope:=UI_TargetActiveWindow)
            Case ID_SCROLLBARS
                Succeeded = UI_SetExcelUI_WithResult(ScrollBars:=Visibility, _
                    FailureCount:=FailureCount, FailureList:=FailureList, TargetScope:=UI_TargetActiveWindow)
            Case ID_FORMULABAR
                Succeeded = UI_SetExcelUI_WithResult(FormulaBar:=Visibility, _
                    FailureCount:=FailureCount, FailureList:=FailureList, TargetScope:=UI_TargetActiveWindow)
            Case ID_HEADINGS
                Succeeded = UI_SetExcelUI_WithResult(Headings:=Visibility, _
                    FailureCount:=FailureCount, FailureList:=FailureList, TargetScope:=UI_TargetActiveWindow)
            Case ID_WORKBOOKTABS
                Succeeded = UI_SetExcelUI_WithResult(WorkbookTabs:=Visibility, _
                    FailureCount:=FailureCount, FailureList:=FailureList, TargetScope:=UI_TargetActiveWindow)
            Case ID_GRIDLINES
                Succeeded = UI_SetExcelUI_WithResult(Gridlines:=Visibility, _
                    FailureCount:=FailureCount, FailureList:=FailureList, TargetScope:=UI_TargetActiveWindow)
            Case ID_TITLEBAR
                Succeeded = UI_SetExcelUI_WithResult(TitleBar:=Visibility, _
                    FailureCount:=FailureCount, FailureList:=FailureList, TargetScope:=UI_TargetActiveWindow)
            Case Else
                AddIn_SetElement = "unknown element control: " & ControlId
                GoTo SafeExit
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
        AddIn_SetElement = AddIn_FailureText(Succeeded, FailureCount, FailureList)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        AddIn_SetElement = PROC_NAME & ": " & UI_RuntimeBuildErrorText
        Resume SafeExit

End Function

Public Function AddIn_RunAction(ByVal ControlId As String) As String

'
'------------------------------------------------------------------------------
'                          RUN A BUTTON ACTION BY ID
'------------------------------------------------------------------------------
' PURPOSE
'   Run the action of a button of the tab and return the failures the API
'   reported
'
' WHY THIS EXISTS
'   AddIn_OnAction and AddIn_ShowAllUI need it, and tools\Check-EXCEL_UI.ps1
'   and tools\Build-EXCEL_UI-AddIn.ps1 call it through Application.Run,
'   which cannot pass a Ribbon control
'
' INPUTS
'   ControlId
'     The id of a button of addin/customUI14.xml
'
' RETURNS
'   String
'     Empty when the action succeeded; otherwise the failures, one per line
'
' BEHAVIOR
'   - btnCapture replaces the snapshot with the current state
'   - btnRestore restores the snapshot with the default Ribbon policy, which
'     refuses to write the Ribbon while another window is active
'   - btnClear discards the snapshot
'   - btnShowAll shows the eight elements, as UI_ShowExcelUI does: the Ribbon
'     and title bar of the active window, the rest in every window; it also
'     returns the failures
'   - btnRefresh changes nothing; the caller reads the elements again
'
' ERROR POLICY
'   - Does not raise; an unknown id or an unexpected error is returned as
'     text
'
' DEPENDENCIES
'   - UI_CaptureExcelUIState_WithResult
'   - UI_ResetExcelUIToSnapshot_WithResult
'   - UI_ClearExcelUIStateSnapshot
'   - UI_SetExcelUI_WithResult
'   - AddIn_FailureText
'
' NOTES
'   Restoring without a snapshot is a failure the API reports
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_RunAction"

    Dim Succeeded       As Boolean  'Structured result flag
    Dim FailureCount    As Long     'Structured result failure count
    Dim FailureList     As Variant  'Structured result failure list

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        Succeeded = True

'------------------------------------------------------------------------------
' RUN THE ACTION OF THE CONTROL
'------------------------------------------------------------------------------
        Select Case ControlId
            Case ID_CAPTURE
                Succeeded = UI_CaptureExcelUIState_WithResult( _
                    FailureCount:=FailureCount, FailureList:=FailureList)
            Case ID_RESTORE
                Succeeded = UI_ResetExcelUIToSnapshot_WithResult( _
                    FailureCount:=FailureCount, FailureList:=FailureList)
            Case ID_CLEAR
                UI_ClearExcelUIStateSnapshot
            Case ID_SHOWALL
                Succeeded = UI_SetExcelUI_WithResult(UI_Show, UI_Show, UI_Show, UI_Show, _
                    UI_Show, UI_Show, UI_Show, UI_Show, FailureCount, FailureList, UI_TargetAllExcelWindows)
            Case ID_REFRESH
                Succeeded = True
            Case Else
                AddIn_RunAction = "unknown action control: " & ControlId
                GoTo SafeExit
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
        AddIn_RunAction = AddIn_FailureText(Succeeded, FailureCount, FailureList)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        AddIn_RunAction = PROC_NAME & ": " & UI_RuntimeBuildErrorText
        Resume SafeExit

End Function

Public Function AddIn_ReadElement(ByVal ControlId As String) As String

'
'------------------------------------------------------------------------------
'                        READ ONE ELEMENT BY CONTROL ID
'------------------------------------------------------------------------------
' PURPOSE
'   Read whether one managed element is visible in the active window
'
' WHY THIS EXISTS
'   AddIn_GetPressed needs it, and tools\Check-EXCEL_UI.ps1 and
'   tools\Build-EXCEL_UI-AddIn.ps1 read the result through Application.Run
'
' INPUTS
'   ControlId
'     The id of a toggle button of addin/customUI14.xml
'
' RETURNS
'   String
'     "VISIBLE" or "HIDDEN"; "UNKNOWN: <reason>" when it cannot be read
'
' BEHAVIOR
'   - Reads the Ribbon with UI_RuntimeTryGetRibbonVisible and the title bar
'     of the active window with UI_TryGetTitleBarVisible
'   - Reads the status bar, the scroll bars and the formula bar from the
'     application, and the headings, the workbook tabs and the gridlines from
'     the active window
'
' ERROR POLICY
'   - Does not raise; a failed read is returned as UNKNOWN with its reason
'
' DEPENDENCIES
'   - UI_RuntimeTryGetRibbonVisible
'   - UI_TryGetTitleBarVisible
'   - AddIn_TryReadProperty
'
' NOTES
'   The value describes the active window at the instant of the call
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_ReadElement"

    Dim Known       As Boolean  'True when the element was read
    Dim IsVisible   As Boolean  'The element is visible
    Dim FailMsg     As String   'Why the element could not be read

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' READ THE ELEMENT OF THE CONTROL
'------------------------------------------------------------------------------
        Select Case ControlId
            Case ID_RIBBON
                Known = UI_RuntimeTryGetRibbonVisible(IsVisible, FailMsg)
            Case ID_STATUSBAR
                Known = AddIn_TryReadProperty(False, "DisplayStatusBar", IsVisible, FailMsg)
            Case ID_SCROLLBARS
                Known = AddIn_TryReadProperty(False, "DisplayScrollBars", IsVisible, FailMsg)
            Case ID_FORMULABAR
                Known = AddIn_TryReadProperty(False, "DisplayFormulaBar", IsVisible, FailMsg)
            Case ID_HEADINGS
                Known = AddIn_TryReadProperty(True, "DisplayHeadings", IsVisible, FailMsg)
            Case ID_WORKBOOKTABS
                Known = AddIn_TryReadProperty(True, "DisplayWorkbookTabs", IsVisible, FailMsg)
            Case ID_GRIDLINES
                Known = AddIn_TryReadProperty(True, "DisplayGridlines", IsVisible, FailMsg)
            Case ID_TITLEBAR
                Known = UI_TryGetTitleBarVisible(IsVisible, FailMsg)
            Case Else
                FailMsg = "unknown element control: " & ControlId
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
        If Not Known Then
            AddIn_ReadElement = STATE_UNKNOWN & FailMsg
        ElseIf IsVisible Then
            AddIn_ReadElement = STATE_VISIBLE
        Else
            AddIn_ReadElement = STATE_HIDDEN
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
        AddIn_ReadElement = STATE_UNKNOWN & PROC_NAME & ": " & UI_RuntimeBuildErrorText
        Resume SafeExit

End Function

Public Function AddIn_IsControlEnabled(ByVal ControlId As String) As Boolean

'
'------------------------------------------------------------------------------
'                        DECIDE WHETHER A CONTROL ACTS
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a control of the tab can be pressed now
'
' WHY THIS EXISTS
'   AddIn_GetEnabled needs it, and tools\Check-EXCEL_UI.ps1 calls it through
'   Application.Run, which cannot pass a Ribbon control
'
' INPUTS
'   ControlId
'     The id of a control of addin/customUI14.xml
'
' RETURNS
'   Boolean
'     False for a toggle button whose element cannot be read, and for
'     RESTORE and CLEAR while there is no snapshot; True otherwise
'
' BEHAVIOR
'   - Reads the element of a toggle button through AddIn_ReadElement
'   - Asks UI_HasExcelUIStateSnapshot for RESTORE and CLEAR
'   - Returns True for every other control
'
' ERROR POLICY
'   - Does not raise; returns True after an unexpected error, so a control is
'     never disabled by mistake
'
' DEPENDENCIES
'   - AddIn_ReadElement
'   - UI_HasExcelUIStateSnapshot
'
' NOTES
'   The value describes the active window and the snapshot at the instant of
'   the call
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'Named for the house style; the function reports no failure
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_IsControlEnabled"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        AddIn_IsControlEnabled = True

'------------------------------------------------------------------------------
' DECIDE FOR THE CONTROL
'------------------------------------------------------------------------------
        Select Case ControlId
            Case ID_RIBBON, ID_STATUSBAR, ID_SCROLLBARS, ID_FORMULABAR, _
                 ID_HEADINGS, ID_WORKBOOKTABS, ID_GRIDLINES, ID_TITLEBAR
                AddIn_IsControlEnabled = _
                    (VBA.Left$(AddIn_ReadElement(ControlId), VBA.Len(STATE_UNKNOWN)) <> STATE_UNKNOWN)
            Case ID_RESTORE, ID_CLEAR
                AddIn_IsControlEnabled = UI_HasExcelUIStateSnapshot()
            Case Else
                AddIn_IsControlEnabled = True
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        AddIn_IsControlEnabled = True
        Resume SafeExit

End Function

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function AddIn_TryReadProperty( _
    ByVal FromActiveWindow As Boolean, _
    ByVal PropertyName As String, _
    ByRef IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                      READ ONE BOOLEAN DISPLAY PROPERTY
'------------------------------------------------------------------------------
' PURPOSE
'   Read a Boolean display property of the application or of the active
'   window
'
' RETURNS
'   Boolean
'     True when the property was read into IsVisible
'
' ERROR POLICY
'   - Does not raise; FailMsg says why a read failed
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ THE PROPERTY
'------------------------------------------------------------------------------
    'A window property needs an active window
        If Not FromActiveWindow Then
            AddIn_TryReadProperty = UI_RuntimeTryGetBooleanProperty(Application, PropertyName, IsVisible, FailMsg)
        ElseIf Application.ActiveWindow Is Nothing Then
            FailMsg = "no window is active"
        Else
            AddIn_TryReadProperty = UI_RuntimeTryGetBooleanProperty( _
                Application.ActiveWindow, PropertyName, IsVisible, FailMsg)
        End If

End Function

Private Function AddIn_FailureText( _
    ByVal Succeeded As Boolean, _
    ByVal FailureCount As Long, _
    ByRef FailureList As Variant) _
    As String
'
'------------------------------------------------------------------------------
'                         DESCRIBE A STRUCTURED RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Turn the structured result of an API call into text: empty for a
'   success, otherwise one line per failure
'
' WHY THIS EXISTS
'   The callbacks show the text in a message, and tools\Check-EXCEL_UI.ps1
'   reads it through Application.Run, which cannot return an array
'
' INPUTS
'   Succeeded
'     The Boolean the API call returned
'
'   FailureCount
'     The failure count the API call returned
'
'   FailureList
'     The failure list the API call returned; Empty when it holds no entry
'
' RETURNS
'   String
'     Empty when Succeeded is True
'
' BEHAVIOR
'   - Starts with the failure count, then lists each entry on its own line
'
' ERROR POLICY
'   - None; it reads only its arguments
'
' DEPENDENCIES
'   - None
'
' NOTES
'   Failures the API counted but could not list are reported by count, so a
'   partial result never reads as a success
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_FailureText"

    Dim Text        As String   'Text built so far
    Dim Listed      As Long     'Entries present in FailureList
    Dim EntryIndex  As Long     'Entry being added

'------------------------------------------------------------------------------
' BUILD THE TEXT
'------------------------------------------------------------------------------
    'A success has no text
        If Succeeded Then Exit Function
    'List every entry the call returned, then any it could not list
        Text = CStr(FailureCount) & " failure(s):"
        If IsArray(FailureList) Then
            For EntryIndex = LBound(FailureList) To UBound(FailureList)
                Text = Text & vbLf & "- " & CStr(FailureList(EntryIndex))
                Listed = Listed + 1
            Next EntryIndex
        End If
        If FailureCount > Listed Then
            Text = Text & vbLf & "- " & CStr(FailureCount - Listed) & " more failure(s) could not be listed."
        End If
        AddIn_FailureText = Text

End Function

Private Function AddIn_ControlLabel(ByVal ControlId As String) As String

'
'------------------------------------------------------------------------------
'                         NAME A CONTROL BY ITS LABEL
'------------------------------------------------------------------------------
' PURPOSE
'   Return the label of a control on the tab, in double quotes, for the
'   messages
'
' WHY THIS EXISTS
'   A user knows the buttons by their labels, not by the control ids of
'   addin/customUI14.xml
'
' INPUTS
'   ControlId
'     The id of a control of addin/customUI14.xml
'
' RETURNS
'   String
'     The label in addin/customUI14.xml; the id itself for an unknown control
'
' BEHAVIOR
'   - Looks the id up and wraps the label in double quotes
'
' ERROR POLICY
'   - None; it reads only its argument
'
' DEPENDENCIES
'   - None
'
' NOTES
'   Each label must stay equal to the label attribute of its control
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'Named for the house style; the function reports no failure
    Const PROC_NAME As String = "M_EXCEL_UI_ADDIN.AddIn_ControlLabel"

    Dim Label   As String   'The label of the control

'------------------------------------------------------------------------------
' LOOK UP THE LABEL
'------------------------------------------------------------------------------
    'Keep each label equal to the label attribute of addin/customUI14.xml
        Select Case ControlId
            Case ID_RIBBON
                Label = "Ribbon"
            Case ID_STATUSBAR
                Label = "Status bar"
            Case ID_SCROLLBARS
                Label = "Scroll bars"
            Case ID_FORMULABAR
                Label = "Formula bar"
            Case ID_HEADINGS
                Label = "Headings"
            Case ID_WORKBOOKTABS
                Label = "Sheet tabs"
            Case ID_GRIDLINES
                Label = "Gridlines"
            Case ID_TITLEBAR
                Label = "Title bar"
            Case ID_CAPTURE
                Label = "Capture"
            Case ID_RESTORE
                Label = "Restore"
            Case ID_CLEAR
                Label = "Clear"
            Case ID_SHOWALL
                Label = "Show all UI"
            Case ID_REFRESH
                Label = "Refresh"
            Case Else
                Label = ControlId
        End Select
    'Quote it, so the label reads as the name of a button
        AddIn_ControlLabel = """" & Label & """"

End Function

Private Sub AddIn_ShowMessage(ByVal ActionName As String, ByVal ResultText As String)

'
'------------------------------------------------------------------------------
'                             SHOW A FAILED ACTION
'------------------------------------------------------------------------------
' PURPOSE
'   Show a message box for an action that reported failures; nothing for a
'   success
'
' ERROR POLICY
'   - Does not raise
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SHOW THE MESSAGE
'------------------------------------------------------------------------------
        If Len(ResultText) = 0 Then Exit Sub
        On Error Resume Next
        MsgBox ActionName & " did not complete." & vbLf & vbLf & ResultText, vbExclamation, MESSAGE_TITLE
        On Error GoTo 0

End Sub

Private Sub AddIn_RefreshTab()

'
'------------------------------------------------------------------------------
'                                REDRAW THE TAB
'------------------------------------------------------------------------------
' PURPOSE
'   Make the Ribbon call AddIn_GetPressed and AddIn_GetEnabled again
'
' ERROR POLICY
'   - Does not raise; without a Ribbon, after a VBA reset for example, there
'     is nothing to redraw
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INVALIDATE THE RIBBON
'------------------------------------------------------------------------------
        On Error Resume Next
        If Not mRibbon Is Nothing Then mRibbon.Invalidate
        On Error GoTo 0

End Sub
