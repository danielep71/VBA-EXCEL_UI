Attribute VB_Name = "M_EXCEL_UI_SNAPSHOT"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: M_EXCEL_UI_SNAPSHOT
'==============================================================================
' PURPOSE
'   Owns the in-memory Excel UI snapshot: its state, the retained Window object
'   identities, and the best-effort capture and restoration passes.
'
' WHY THIS EXISTS
'   Snapshot state has a lifecycle of its own, independent of the public
'   facade. It is created by a capture, consumed by a restore, invalidated by
'   a project reset, and it holds live COM references for as long as it
'   exists.
'
'   Isolating that subsystem keeps M_EXCEL_UI focused on API compatibility and
'   general UI application logic, and keeps all the mutable state that survives
'   between calls in one module where its lifetime can be reasoned about.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Capture replaces any prior snapshot. It records the application-level
'     values, the Ribbon with the Window it was read from, the title-bar frame
'     with its handle and Window, and each window's retained object with its
'     managed properties, each value behind a Known flag.
'   - Restore writes only Known values. It resolves each captured Window by
'     its retained object and checks that it still responds. It writes the
'     title bar only while the retained frame Window still reports the
'     captured hWnd, and the Ribbon only while its retained Window is open
'     and still reports the captured hWnd. Under the default Ribbon policy
'     that Window must also be the active window; under the activation
'     policy restore activates it, writes the Ribbon and returns focus.
'     Otherwise it reports a TitleBar or Ribbon failure and writes nothing.
'   - Both passes continue after an element-level failure and report it
'     through M_EXCEL_UI_RUNTIME.
'   - Clear releases every retained Window reference and resets all state.
'   - A restore keeps the snapshot, so it can be replayed.
'
' ERROR POLICY
'   - Internal entry points are fail-soft and do not raise.
'   - Capture and restoration continue after element-level failure.
'   - An unexpected capture failure clears the partial snapshot, so a caller
'     never restores from a half-built baseline.
'   - An unexpected restoration failure leaves the snapshot in place.
'   - No user-interface message is displayed.
'
' DEPENDENCIES
'   - M_EXCEL_UI_RUNTIME  shared host operations, Ribbon read and write,
'                         quiet-update scope, result buffers, diagnostics
'   - M_EXCEL_UI_TITLEBAR active-frame pair, frame liveness probe, and
'                         title-bar read and write for an explicit hWnd
'
' NOTES
'   - The parallel label array is diagnostic only and never participates in
'     identity matching. The same is true of the title-bar label.
'   - Restoration order is title bar, Ribbon, application-level properties,
'     then window-level properties. Capture order is application-level
'     properties, Ribbon, title bar, then windows.
'
' INTERNAL SURFACE
'   - UI_SnapshotCaptureCore
'   - UI_SnapshotRestoreCore
'   - UI_SnapshotHasState
'   - UI_SnapshotClear
'   - UI_InternalInjectRibbonActivationFault (regression seam)
'   - UI_InternalInjectRibbonActivationHook (regression seam)
'
' IDENTITY MODEL
'   Per-window property state (Headings, Workbook Tabs, Gridlines) is keyed
'   by the captured Window OBJECT, never by its position in
'   Application.Windows and never by caption, workbook name or hWnd. The
'   title bar and the Ribbon pair that object with its Window.hWnd; see their
'   sections below.
'
'   Re-enumerating Application.Windows can return a different COM wrapper for
'   the same live window, so comparing a fresh wrapper with the retained one
'   using Is can reject a window that is perfectly alive. The retained
'   reference is therefore treated as authoritative and used directly, subject
'   to a liveness probe.
'
'   The consequences are deliberate and are what "identity-safe" means here:
'
'     reordered windows   restore correctly, because position is never used
'     new windows         are left unchanged, because nothing was captured
'     closed windows      are reported and skipped, never redirected to a
'                         replacement window that happens to sit at the same
'                         index
'
' TITLE-BAR IDENTITY MODEL
'   The title bar is not a Window property. It lives on the top-level
'   operating system window, and under the Single Document Interface each
'   workbook window has one of its own. Application.Hwnd reports whichever
'   of those is ACTIVE at the moment it is read.
'
'   A snapshot that stored only a Boolean and re-read Application.Hwnd on
'   restore could therefore apply one window's captured frame to another,
'   and would report success while doing so. The frame is consequently
'   captured with its identity:
'
'       Hwnd    the top-level window the Boolean was read from
'       Window  the Excel Window that owned that frame at capture time
'       Label   diagnostic text only, never used for matching
'
'   Capture resolves Application.ActiveWindow and reads the handle from that
'   same object's Window.hWnd, through UI_TryGetActiveFramePair, which also
'   refuses the pair when Application.Hwnd names a different frame. Restore
'   requires the pair to still hold: the handle must still name a live window,
'   the retained Window object must still respond, and its Window.hWnd must
'   still equal the captured handle. Any check failing is reported as a
'   title-bar failure. Nothing is written.
'
'   The Window object is what makes the check meaningful. Windows may reuse a
'   handle value once the original window is destroyed, so a handle that passes
'   IsWindow does not by itself prove the frame is the one that was captured.
'   A Window object cannot be recycled that way. When capture cannot resolve a
'   live pair the host agrees is active, it records a title-bar failure and
'   leaves both cleared, so restore refuses the title bar.
'
' RIBBON IDENTITY MODEL
'   Under the Single Document Interface each workbook window has its own
'   Ribbon, and every mechanism this component can use to read or write it acts
'   on the ACTIVE window and accepts no target. The Ribbon value is therefore
'   captured with the Window it was read from and that Window's frame handle,
'   Window.hWnd, both read from Application.ActiveWindow before the read. The
'   active window's handle is read again after it and must be the same.
'
'   Windows are compared by handle, not with Is. Excel returns a new COM
'   wrapper from every read of Application.ActiveWindow, so even
'   "Application.ActiveWindow Is Application.ActiveWindow" is False on a real
'   host (Excel 16.0 build 20430, measured 2026-11-06). As for the title bar,
'   the retained Window object proves that the handle still names the captured
'   window: its Window.hWnd must still equal the captured handle.
'
'   Restore applies the value only while the retained Window still responds
'   and still reports the captured handle. When the captured window has closed
'   or its handle has changed, restore reports a Ribbon failure, writes nothing
'   and activates nothing, whatever the policy.
'
'   What happens when another window is active is the caller's choice, passed
'   as a Ribbon policy (UIRibbonRestorePolicy in M_EXCEL_UI):
'
'       0  refuse    a Ribbon failure; nothing is written or activated
'       1  activate  activate the captured window, prove by its handle that
'                    it became active, write, then activate the window that
'                    was active on entry and prove that by its handle too
'       2  leave     the Ribbon is not touched
'
'   Activation moves focus and fires workbook and window events in caller
'   code, so it happens only when the caller asks for it. The activation
'   policy reports RibbonActivate when the captured window does not become
'   active (and writes nothing), Ribbon when the write fails, and RibbonFocus
'   when focus cannot be returned. Focus is returned whenever the active
'   window has changed, including after a failed write.
'
' DESIGN PRINCIPLES
'   - Capture replaces any prior snapshot outright; snapshots do not merge.
'   - Capture and restore are both best effort and continue after an
'     element-level failure.
'   - A partial capture is still a usable snapshot; per-element Known flags
'     record which values are meaningful.
'   - Restore never writes a value that was not successfully captured.
'   - Restore never writes a value to an object it cannot prove is the one the
'     value came from.
'   - Restore retains the snapshot afterwards, so it can be replayed.
'
' STATE LIFETIME
'   The snapshot lives in module memory only. It is lost when Excel closes,
'   when the host workbook or add-in unloads, when the VBA project is reset,
'   and when code editing resets project state. It is not durable recovery
'   across sessions.
'
'   While it exists it retains live Window references: one per captured
'   window, the Ribbon owner and the title-bar frame owner. Callers that open
'   and close many workbooks should clear the snapshot when it is no longer
'   needed.
'
' AUTHOR
'   Daniele Penza
'
' VERSION
'   1.2.0
'
' HISTORY
'   2026-12-17 - Restoring the Scroll Bars keeps each window's Workbook Tabs
'                (#348).
'   2026-12-17 - Restore takes a Ribbon policy: refuse an inactive captured
'                window, activate it and return focus, or leave the Ribbon
'                unchanged. Added the UI_InternalInjectRibbonActivationFault
'                and UI_InternalInjectRibbonActivationHook seams. A restore
'                pass refuses a nested restore and a capture, and defers a
'                clear, until it ends (#44).
'   2026-12-13 - Module header reviewed against the v1.1.3 behavior: Ribbon
'                and title-bar restore conditions, per-window identity, the
'                retained references and dependencies (#36). No behavior
'                change.
'   2026-11-06 - Ribbon owner identified by Window.hWnd instead of Is, which
'                rejects the same window on a real host (#23).
'   2026-11-06 - Header and comments aligned with the code (#114).
'   2026-11-03 - Ribbon captured with the Window it was read from; restore
'                refuses, without activating anything, unless that Window is
'                still open and active. Fixes ICR-UI-112-P1-01 (#23).
'   2026-09-03 - Title-bar pair resolved through UI_TryGetActiveFramePair. A
'                capture without a live, agreed pair is a failure, and restore
'                requires the retained Window.hWnd to equal the captured
'                handle.
'   2026-08-19 - Title bar captured and restored through its own retained
'                window identity instead of the host's current active window.
'                Fixes ICR-UI-P1-01.
'   2026-08-18 - Application-level capture made fail-soft; Known flags added
'                for Status Bar, Scroll Bars and Formula Bar.
'
' UPDATED
'   2026-12-17
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Ribbon restore policies. They mirror UIRibbonRestorePolicy in M_EXCEL_UI,
    'which this module cannot name without a dependency cycle.
    Private Const RIBBON_POLICY_REFUSE_INACTIVE     As Long = 0 'Refuse an inactive owner
    Private Const RIBBON_POLICY_ACTIVATE_CAPTURED   As Long = 1 'Activate it, then return focus
    Private Const RIBBON_POLICY_LEAVE_UNCHANGED     As Long = 2 'Do not touch the Ribbon

    'Faults UI_InternalInjectRibbonActivationFault can arm for one restore pass.
    'They are bit flags, so several can be armed together. The regression module
    'mirrors these values.
    Private Const RIBBON_FAULT_NONE         As Long = 0 'No fault
    Private Const RIBBON_FAULT_ACTIVATE     As Long = 1 'Captured window stays inactive
    Private Const RIBBON_FAULT_WRITE        As Long = 2 'Ribbon write fails after activation
    Private Const RIBBON_FAULT_PRIOR_GONE   As Long = 4 'Prior window reads as closed

'------------------------------------------------------------------------------
' PRIVATE MODULE STATE
'------------------------------------------------------------------------------
    'Ribbon activation fault armed for the next restore pass, which consumes it.
    Private m_InjectRibbonActivationFault   As Long

    'Macro the next restore pass runs right after it activates the captured
    'Ribbon window, standing in for a caller's activation event handler. The
    'pass consumes it.
    Private m_InjectRibbonActivationHook    As String

    'True while a restore pass runs. Activating a window runs the caller's
    'event handlers in the middle of the pass, and they can call back into
    'this module.
    Private m_SnapshotRestoreActive As Boolean

    'True when a clear was requested during a restore pass. The pass applies
    'it when it ends.
    Private m_SnapshotClearDeferred As Boolean

    'True once a capture pass has completed, whether or not it was complete.
    Private m_HasExcelUIStateSnapshot   As Boolean

    'Application-level captured values. Every one carries a Known flag so that a
    'read the host refused is never replayed as a False value on restore.
    Private m_SnapshotRibbonKnown   As Boolean
    Private m_SnapshotRibbonVisible As Boolean

    'Window the Ribbon value was read from, and its frame handle at capture.
    'Every Ribbon mechanism acts on the active window, so restore applies the value
    'only while the active window's handle is this one and the retained Window
    'still reports it. The label is diagnostic only.
    Private m_SnapshotRibbonWindow  As Object
    Private m_SnapshotRibbonLabel   As String

#If VBA7 Then
    Private m_SnapshotRibbonHwnd    As LongPtr
#Else
    Private m_SnapshotRibbonHwnd    As Long
#End If

    Private m_SnapshotStatusBarKnown    As Boolean
    Private m_SnapshotStatusBarVisible  As Boolean

    Private m_SnapshotScrollBarsKnown   As Boolean
    Private m_SnapshotScrollBarsVisible As Boolean

    Private m_SnapshotFormulaBarKnown   As Boolean
    Private m_SnapshotFormulaBarVisible As Boolean

    'Number of windows captured, and the upper bound of every parallel array below.
    Private m_SnapshotWindowCount   As Long

    'Object references provide identity-safe in-memory matching. Parallel labels
    'are diagnostic only and never participate in matching.
    Private m_SnapshotWindows()         As Object
    Private m_SnapshotWindowLabels()    As String

    'Per-window managed properties, each with a Known flag so a failed read is
    'never replayed as a False value on restore.
    Private m_SnapshotHeadingsKnown()   As Boolean
    Private m_SnapshotHeadingsVisible() As Boolean

    Private m_SnapshotWorkbookTabsKnown()   As Boolean
    Private m_SnapshotWorkbookTabsVisible() As Boolean

    Private m_SnapshotGridlinesKnown()      As Boolean
    Private m_SnapshotGridlinesVisible()    As Boolean

    'Captured top-level frame state.
    Private m_SnapshotTitleBarKnown     As Boolean
    Private m_SnapshotTitleBarVisible   As Boolean

    'Identity of the frame the title-bar value was read from. The handle addresses
    'the frame; the Window object proves the frame is still the captured one, since
    'a handle value alone can be reused by Windows after its window is destroyed.
#If VBA7 Then
    Private m_SnapshotTitleBarHwnd  As LongPtr
#Else
    Private m_SnapshotTitleBarHwnd  As Long
#End If

    Private m_SnapshotTitleBarWindow    As Object
    Private m_SnapshotTitleBarLabel     As String


Public Function UI_SnapshotCaptureCore( _
    ByVal ProcName As String, _
    ByVal LogFailures As Boolean, _
    ByRef FailureCount As Long, _
    ByRef FailureList As Variant, _
    ByVal CaptureFailureList As Boolean) _
    As Boolean
'
'------------------------------------------------------------------------------
'                             CAPTURE UI SNAPSHOT
'------------------------------------------------------------------------------
' PURPOSE
'   Executes the shared snapshot-capture pass for both the fire-and-forget
'   compatibility wrapper and the structured-result API.
'
' WHY THIS EXISTS
'   The two public capture entry points differ only in how they report. Sharing
'   one worker keeps capture ordering, Known-flag policy and the diagnostic
'   contract identical between them.
'
' INPUTS
'   ProcName
'     Public caller name used for diagnostics.
'
'   LogFailures
'     True to emit Immediate Window diagnostics; False for result-only use.
'
'   FailureCount
'     ByRef structured-result count buffer.
'
'   FailureList
'     ByRef structured-result list buffer.
'
'   CaptureFailureList
'     True when FailureList should be populated.
'
' RETURNS
'   Boolean
'     True  => no failure was recorded.
'     False => at least one element could not be captured.
'
' BEHAVIOR
'   - Reports a RestoreInProgress failure and keeps the snapshot when a
'     restore pass is running, which only an event handler that pass
'     triggered can observe.
'   - Clears any prior snapshot before capturing.
'   - Captures every application-level element, the Ribbon and the title bar on
'     a best-effort basis, recording a Known flag for each.
'   - Captures the Ribbon with the Window it was read from; the value is Known
'     only when both were captured.
'   - Captures each window's retained object identity, its diagnostic label and
'     its managed properties.
'   - Records failures in deterministic capture order.
'   - Marks the snapshot available once the pass completes, even when optional
'     elements were unreadable.
'
' ERROR POLICY
'   - Does not raise.
'   - Element-level failures are recorded and capture continues, so one
'     unreadable property never costs the caller the rest of the baseline.
'   - Only a genuinely unexpected failure reaches the error handler, which
'     clears the partial snapshot so no caller can restore from a half-built
'     baseline.
'
' DEPENDENCIES
'   - UI_SnapshotClear
'   - UI_RuntimeBuildWindowLabel
'   - UI_RuntimeClearResultBuffer
'   - UI_RuntimeHandleFailure
'   - UI_SnapshotTryCaptureRibbon
'   - UI_RuntimeTryGetBooleanProperty
'   - UI_RuntimeBuildErrorText
'   - UI_TryGetActiveFramePair
'   - UI_TryGetTitleBarVisibleForHwnd
'
' NOTES
'   The title-bar and Ribbon identities are cleared before they are resolved,
'   so a capture that fails part-way cannot leave a handle from an earlier
'   snapshot for restore to write through. The snapshot is marked available
'   only after the window pass; an unexpected error clears it again.
'
' CALLED FROM
'   - M_EXCEL_UI
'
' HISTORY
'   2026-12-17 - Refuses to run during a restore pass (#44).
'   2026-09-03 - Title-bar Window and handle resolved as one pair through
'                UI_TryGetActiveFramePair; a failed resolution records a
'                TitleBar failure and leaves the identity cleared.
'   2026-08-19 - Title bar captured with its own window identity.
'   2026-08-18
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_SNAPSHOT.UI_SnapshotCaptureCore"

    Dim i                   As Long     'Parallel-array write position
    Dim W                   As Window   'Window being captured
    Dim Msg                 As String   'Per-element failure reason
    Dim UnexpectedDetail    As String   'Unexpected-error diagnostic
    Dim Succeeded           As Boolean  'Pass-level success flag

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Clear the caller's result buffers deterministically
        UI_RuntimeClearResultBuffer _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            CaptureFailureList:=CaptureFailureList

    'Assume success until an element fails
        Succeeded = True

    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' GUARD AGAINST A RUNNING RESTORE
'------------------------------------------------------------------------------
    'A capture from an event handler of a running restore would replace the
    'state that pass is still reading
        If m_SnapshotRestoreActive Then
            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "RestoreInProgress", _
                "a snapshot restore is running; the snapshot was not replaced"

            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' REPLACE THE PRIOR SNAPSHOT
'------------------------------------------------------------------------------
    'Snapshots never merge
        UI_SnapshotClear

'------------------------------------------------------------------------------
' CAPTURE: APPLICATION-LEVEL STATE
'------------------------------------------------------------------------------
    'Every application-level read goes through the fail-soft helper. Reading
    'these three directly would send an ordinary host refusal to the error
    'handler, which clears the whole snapshot: one unreadable status bar would
    'then cost the caller the Ribbon, the frame and every captured window.
        m_SnapshotStatusBarKnown = UI_RuntimeTryGetBooleanProperty( _
            Target:=Application, _
            PropertyName:="DisplayStatusBar", _
            ValueOut:=m_SnapshotStatusBarVisible, _
            FailMsg:=Msg)

        If Not m_SnapshotStatusBarKnown Then
            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "StatusBar", Msg
        End If

        m_SnapshotScrollBarsKnown = UI_RuntimeTryGetBooleanProperty( _
            Target:=Application, _
            PropertyName:="DisplayScrollBars", _
            ValueOut:=m_SnapshotScrollBarsVisible, _
            FailMsg:=Msg)

        If Not m_SnapshotScrollBarsKnown Then
            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "ScrollBars", Msg
        End If

        m_SnapshotFormulaBarKnown = UI_RuntimeTryGetBooleanProperty( _
            Target:=Application, _
            PropertyName:="DisplayFormulaBar", _
            ValueOut:=m_SnapshotFormulaBarVisible, _
            FailMsg:=Msg)

        If Not m_SnapshotFormulaBarKnown Then
            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "FormulaBar", Msg
        End If

'------------------------------------------------------------------------------
' CAPTURE: RIBBON AND TITLE BAR
'------------------------------------------------------------------------------
    'Capture Ribbon visibility together with the Window it belongs to. The
    'value is Known only when both were captured; a value without its owner
    'could later be applied to whichever window happens to be active.
        If Not UI_SnapshotTryCaptureRibbon(Msg) Then
            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "Ribbon", Msg
        End If

    'Start from a cleared identity, so a capture that fails here cannot leave a
    'handle from a previous snapshot in place for restore to write through
        m_SnapshotTitleBarKnown = False
        m_SnapshotTitleBarVisible = False
        m_SnapshotTitleBarHwnd = 0
        Set m_SnapshotTitleBarWindow = Nothing
        m_SnapshotTitleBarLabel = vbNullString

    'Resolve the Excel Window first and obtain hWnd from that same object. The
    'helper also refuses the pair when Application.hWnd disagrees, which
    'narrows the SDI activation race without closing it.
        If Not UI_TryGetActiveFramePair( _
            m_SnapshotTitleBarWindow, m_SnapshotTitleBarHwnd, Msg) Then

            Set m_SnapshotTitleBarWindow = Nothing
            m_SnapshotTitleBarHwnd = 0

            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "TitleBar", Msg
        Else

        'The pair is resolved, agreed with the host and proven live by the
        'title-bar module, so nothing is re-checked here.
            m_SnapshotTitleBarLabel = _
                UI_RuntimeBuildWindowLabel(m_SnapshotTitleBarWindow)

            m_SnapshotTitleBarKnown = _
                UI_TryGetTitleBarVisibleForHwnd( _
                    TargetHwnd:=m_SnapshotTitleBarHwnd, _
                    IsVisible:=m_SnapshotTitleBarVisible, _
                    FailMsg:=Msg)

            If Not m_SnapshotTitleBarKnown Then
                UI_RuntimeHandleFailure _
                    ProcName, LogFailures, Succeeded, FailureCount, _
                    FailureList, CaptureFailureList, "TitleBar", Msg
            End If

        End If

'------------------------------------------------------------------------------
' CAPTURE: WINDOW IDENTITIES AND STATE
'------------------------------------------------------------------------------
    'Size every parallel array to the current window count
        m_SnapshotWindowCount = Application.Windows.Count

        If m_SnapshotWindowCount > 0 Then

            ReDim m_SnapshotWindows(1 To m_SnapshotWindowCount)
            ReDim m_SnapshotWindowLabels(1 To m_SnapshotWindowCount)

            ReDim m_SnapshotHeadingsKnown(1 To m_SnapshotWindowCount)
            ReDim m_SnapshotHeadingsVisible(1 To m_SnapshotWindowCount)

            ReDim m_SnapshotWorkbookTabsKnown(1 To m_SnapshotWindowCount)
            ReDim m_SnapshotWorkbookTabsVisible(1 To m_SnapshotWindowCount)

            ReDim m_SnapshotGridlinesKnown(1 To m_SnapshotWindowCount)
            ReDim m_SnapshotGridlinesVisible(1 To m_SnapshotWindowCount)

        'Start before the first parallel-array slot
            i = 0

        'Capture each window's identity and managed properties in order
            For Each W In Application.Windows

                i = i + 1

            'Retain the exact object; this is the restore key
                Set m_SnapshotWindows(i) = W

            'Build the diagnostic label once, for use by both passes
                m_SnapshotWindowLabels(i) = _
                    UI_RuntimeBuildWindowLabel(W)

            'Capture Headings
                m_SnapshotHeadingsKnown(i) = _
                    UI_RuntimeTryGetBooleanProperty( _
                        Target:=W, _
                        PropertyName:="DisplayHeadings", _
                        ValueOut:=m_SnapshotHeadingsVisible(i), _
                        FailMsg:=Msg)

                If Not m_SnapshotHeadingsKnown(i) Then
                    UI_RuntimeHandleFailure _
                        ProcName, LogFailures, Succeeded, FailureCount, _
                        FailureList, CaptureFailureList, _
                        "Headings [" & m_SnapshotWindowLabels(i) & "]", Msg
                End If

            'Capture Workbook Tabs
                m_SnapshotWorkbookTabsKnown(i) = _
                    UI_RuntimeTryGetBooleanProperty( _
                        Target:=W, _
                        PropertyName:="DisplayWorkbookTabs", _
                        ValueOut:=m_SnapshotWorkbookTabsVisible(i), _
                        FailMsg:=Msg)

                If Not m_SnapshotWorkbookTabsKnown(i) Then
                    UI_RuntimeHandleFailure _
                        ProcName, LogFailures, Succeeded, FailureCount, _
                        FailureList, CaptureFailureList, _
                        "WorkbookTabs [" & m_SnapshotWindowLabels(i) & "]", Msg
                End If

            'Capture Gridlines
                m_SnapshotGridlinesKnown(i) = _
                    UI_RuntimeTryGetBooleanProperty( _
                        Target:=W, _
                        PropertyName:="DisplayGridlines", _
                        ValueOut:=m_SnapshotGridlinesVisible(i), _
                        FailMsg:=Msg)

                If Not m_SnapshotGridlinesKnown(i) Then
                    UI_RuntimeHandleFailure _
                        ProcName, LogFailures, Succeeded, FailureCount, _
                        FailureList, CaptureFailureList, _
                        "Gridlines [" & m_SnapshotWindowLabels(i) & "]", Msg
                End If

            Next W

        End If

'------------------------------------------------------------------------------
' MARK SNAPSHOT AVAILABLE
'------------------------------------------------------------------------------
    'A partial capture is still a usable snapshot; Known flags carry the detail
        m_HasExcelUIStateSnapshot = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Publish the pass-level result and exit before the error handler
        UI_SnapshotCaptureCore = Succeeded
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the diagnostic before the clear disturbs anything
        UnexpectedDetail = UI_RuntimeBuildErrorText

    'Discard the partial snapshot so it can never be restored from
        UI_SnapshotClear

    'Record the unexpected failure
        UI_RuntimeHandleFailure _
            ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
            CaptureFailureList, "Unexpected", UnexpectedDetail

        Resume SafeExit

End Function

Public Function UI_SnapshotHasState() _
    As Boolean
'
'------------------------------------------------------------------------------
'                         REPORT SNAPSHOT AVAILABILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns whether an explicit in-memory Excel UI snapshot is available.
'
' WHY THIS EXISTS
'   The availability flag is private state of this module, and the facade
'   keeps none of its own. This accessor is how M_EXCEL_UI reads it.
'
' INPUTS
'   None
'
' RETURNS
'   Boolean
'     True  => a snapshot exists and can be restored from.
'     False => no snapshot has been captured, or it has been cleared.
'
' BEHAVIOR
'   - Reports availability only. It does not report completeness: a snapshot
'     built from a partially readable UI still reports True.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   The flag is set at the end of a capture pass by UI_SnapshotCaptureCore and
'   reset by UI_SnapshotClear.
'
' CALLED FROM
'   - M_EXCEL_UI
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN AVAILABILITY
'------------------------------------------------------------------------------
    'Report the snapshot availability flag
        UI_SnapshotHasState = m_HasExcelUIStateSnapshot

End Function

Public Function UI_SnapshotRestoreCore( _
    ByVal ProcName As String, _
    ByVal LogFailures As Boolean, _
    ByRef FailureCount As Long, _
    ByRef FailureList As Variant, _
    ByVal CaptureFailureList As Boolean, _
    ByVal RibbonPolicy As Long) _
    As Boolean
'
'------------------------------------------------------------------------------
'                             RESTORE UI SNAPSHOT
'------------------------------------------------------------------------------
' PURPOSE
'   Executes the shared snapshot-restoration pass for both the fire-and-forget
'   compatibility wrapper and the structured-result API.
'
' WHY THIS EXISTS
'   The two public restore entry points differ only in how they report. Sharing
'   one worker keeps restoration ordering, identity resolution and the
'   diagnostic contract identical between them.
'
' INPUTS
'   ProcName
'     Public caller name used for diagnostics.
'
'   LogFailures
'     True to emit Immediate Window diagnostics; False for result-only use.
'
'   FailureCount
'     ByRef structured-result count buffer.
'
'   FailureList
'     ByRef structured-result list buffer.
'
'   CaptureFailureList
'     True when FailureList should be populated.
'
'   RibbonPolicy
'     A UIRibbonRestorePolicy value: 0 refuses an inactive captured Ribbon
'     window, 1 activates it and returns focus, 2 leaves the Ribbon
'     unchanged.
'
' RETURNS
'   Boolean
'     True  => no failure was recorded.
'     False => at least one element could not be restored, or no snapshot
'              existed.
'
' BEHAVIOR
'   - Consumes any armed Ribbon activation fault and hook, whether or not
'     they fire.
'   - Reports a RestoreInProgress failure and restores nothing when another
'     restore pass is already running.
'   - Reports a NoSnapshot failure and exits when nothing was captured.
'   - Reports a RibbonPolicy failure for an unknown policy and then leaves
'     the Ribbon untouched; the other elements are still restored.
'   - Restores title bar, Ribbon and every application-level property only
'     when their captured states were readable.
'   - Restores the Ribbon only while its captured Window is open. Under
'     policy 0 that Window must also be active; otherwise it reports a
'     Ribbon failure, writes nothing and activates nothing. Policy 1 hands
'     the Ribbon to UI_SnapshotRestoreRibbonByActivation; policy 2 skips it.
'   - Resolves each captured Window by retained object identity.
'   - Restores state only to matching, still-usable windows.
'   - Leaves newly opened windows unchanged, because nothing was captured for
'     them. The Scroll Bars write keeps the Workbook Tabs of every window,
'     which Excel changes with it (#348).
'   - Records failures in deterministic restoration order.
'   - Preserves ScreenUpdating through a quiet-update scope.
'   - Retains the snapshot afterwards so it can be replayed.
'
' ERROR POLICY
'   - Does not raise.
'   - Continues after element-level or window-level failure.
'
' DEPENDENCIES
'   - UI_SnapshotClear
'   - UI_SnapshotTryResolveWindow
'   - UI_SnapshotTryResolveRibbonWindow
'   - UI_SnapshotRestoreRibbonByActivation
'   - UI_RuntimeClearResultBuffer
'   - UI_RuntimeHandleFailure
'   - UI_RuntimeBeginQuietUpdate
'   - UI_RuntimeEndQuietUpdate
'   - UI_RuntimeTrySetRibbonVisibleIfNeeded
'   - UI_RuntimeTrySetBooleanPropertyIfNeeded
'   - UI_RuntimeSetScrollBarsKeepingTabs
'   - UI_RuntimeBuildErrorText
'   - UI_SnapshotTryResolveTitleBarFrame
'   - UI_TrySetTitleBarVisibleForHwndIfNeeded
'
' NOTES
'   The quiet-update scope is entered only after the NoSnapshot check, and the
'   matching End is safe on that path because QuietModeChanged is still False.
'
'   RibbonPolicy is a Long rather than UIRibbonRestorePolicy because this
'   module cannot reference M_EXCEL_UI. The facade converts it.
'
'   The pass holds the restore guard from the RestoreInProgress check to its
'   exit. While it holds the guard, an event handler that the activation
'   policy triggers cannot change the state being restored: a nested restore
'   and a capture are refused, and a clear is deferred to the end of the
'   pass. The snapshot is therefore still reported as available until then.
'
' CALLED FROM
'   - M_EXCEL_UI
'
' HISTORY
'   2026-12-17 - The Scroll Bars write keeps each window's Workbook Tabs
'                (#348).
'   2026-12-17 - Takes RibbonPolicy and consumes the Ribbon activation fault
'                seam (#44). Holds a restore guard against re-entry from
'                event handlers.
'   2026-08-18
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_SNAPSHOT.UI_SnapshotRestoreCore"

    Dim i                   As Long     'Snapshot slot being restored
    Dim MatchedWindow       As Object   'Resolved captured Window
    Dim Msg                 As String   'Per-element failure reason
    Dim UnexpectedDetail    As String   'Unexpected-error diagnostic
    Dim OldScreenUpdating   As Boolean  'ScreenUpdating value on entry
    Dim QuietModeChanged    As Boolean  'True when this pass suppressed it
    Dim Succeeded           As Boolean  'Pass-level success flag
    Dim RibbonFault         As Long     'Ribbon fault armed for this pass
    Dim ActivationHook      As String   'Activation hook armed for this pass
    Dim RibbonPolicyValid   As Boolean  'RibbonPolicy is a known value
    Dim OwnsRestoreGuard    As Boolean  'This pass set the restore guard

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Clear the caller's result buffers deterministically
        UI_RuntimeClearResultBuffer _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            CaptureFailureList:=CaptureFailureList

    'Assume success until an element fails
        Succeeded = True

    'Consume any armed Ribbon fault and hook, so neither can outlive this pass
        RibbonFault = m_InjectRibbonActivationFault
        m_InjectRibbonActivationFault = RIBBON_FAULT_NONE
        ActivationHook = m_InjectRibbonActivationHook
        m_InjectRibbonActivationHook = vbNullString

    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' GUARD AGAINST RE-ENTRY
'------------------------------------------------------------------------------
    'A pass started from an event handler of a running pass restores nothing
        If m_SnapshotRestoreActive Then
            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "RestoreInProgress", _
                "a snapshot restore is already running; this call restored nothing"

            GoTo SafeExit
        End If

    'Hold the guard until this pass exits
        m_SnapshotRestoreActive = True
        OwnsRestoreGuard = True

'------------------------------------------------------------------------------
' VALIDATE SNAPSHOT AVAILABILITY
'------------------------------------------------------------------------------
    'There is nothing to restore without a captured baseline
        If Not m_HasExcelUIStateSnapshot Then
            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "NoSnapshot", _
                "no captured Excel UI snapshot is available"

            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' VALIDATE RIBBON POLICY
'------------------------------------------------------------------------------
    'An unknown policy is reported once, and the Ribbon is then left alone
        Select Case RibbonPolicy
            Case RIBBON_POLICY_REFUSE_INACTIVE, _
                RIBBON_POLICY_ACTIVATE_CAPTURED, _
                RIBBON_POLICY_LEAVE_UNCHANGED
                RibbonPolicyValid = True
            Case Else
                RibbonPolicyValid = False
                UI_RuntimeHandleFailure _
                    ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                    CaptureFailureList, "RibbonPolicy", _
                    "invalid UIRibbonRestorePolicy value: " & CStr(RibbonPolicy) & _
                    "; the Ribbon was not restored"
        End Select

'------------------------------------------------------------------------------
' ENTER QUIET SCOPE
'------------------------------------------------------------------------------
    'Suppress redraw for the duration of the restoration pass
        UI_RuntimeBeginQuietUpdate _
            OldScreenUpdating:=OldScreenUpdating, _
            QuietModeChanged:=QuietModeChanged

'------------------------------------------------------------------------------
' RESTORE: TITLE BAR
'------------------------------------------------------------------------------
    'Restore the frame only when its captured state was readable
        If m_SnapshotTitleBarKnown Then

        'Prove the captured frame is still the captured frame before writing
        'anything. Falling back to whatever Application.Hwnd reports now is
        'exactly the defect this path exists to prevent: it would apply one
        'window's state to another and report success for it.
            If Not UI_SnapshotTryResolveTitleBarFrame(Msg) Then

                UI_RuntimeHandleFailure _
                    ProcName, LogFailures, Succeeded, FailureCount, _
                    FailureList, CaptureFailureList, "TitleBar", Msg
            Else

            'Write through the retained handle, never through the active
            'window
                If Not UI_TrySetTitleBarVisibleForHwndIfNeeded( _
                    TargetHwnd:=m_SnapshotTitleBarHwnd, _
                    IsVisible:=m_SnapshotTitleBarVisible, _
                    FailMsg:=Msg) Then

                    UI_RuntimeHandleFailure _
                        ProcName, LogFailures, Succeeded, FailureCount, _
                        FailureList, CaptureFailureList, "TitleBar", Msg
                End If

            End If

        End If

'------------------------------------------------------------------------------
' RESTORE: RIBBON
'------------------------------------------------------------------------------
    'Restore the Ribbon only when its captured state was readable and the
    'policy is known. The Ribbon write acts on the active window, so any other
    'window would receive the captured value in place of its owner.
        If m_SnapshotRibbonKnown And RibbonPolicyValid Then
            Select Case RibbonPolicy
                Case RIBBON_POLICY_ACTIVATE_CAPTURED

                'Activate the captured window, write, and return focus
                    UI_SnapshotRestoreRibbonByActivation _
                        ProcName:=ProcName, _
                        LogFailures:=LogFailures, _
                        Succeeded:=Succeeded, _
                        FailureCount:=FailureCount, _
                        FailureList:=FailureList, _
                        CaptureFailureList:=CaptureFailureList, _
                        RibbonFault:=RibbonFault, _
                        ActivationHook:=ActivationHook

                Case RIBBON_POLICY_LEAVE_UNCHANGED

                'The caller asked for the Ribbon to stay as it is

                Case Else

                'The default policy: write only while the captured window is
                'the active one, and activate nothing
                    If Not UI_SnapshotTryResolveRibbonWindow(Msg) Then

                        UI_RuntimeHandleFailure _
                            ProcName, LogFailures, Succeeded, FailureCount, _
                            FailureList, CaptureFailureList, "Ribbon", Msg

                    ElseIf Not UI_RuntimeTrySetRibbonVisibleIfNeeded( _
                        IsVisible:=m_SnapshotRibbonVisible, _
                        FailMsg:=Msg) Then

                        UI_RuntimeHandleFailure _
                            ProcName, LogFailures, Succeeded, FailureCount, _
                            FailureList, CaptureFailureList, "Ribbon", Msg
                    End If

            End Select
        End If

'------------------------------------------------------------------------------
' RESTORE: APPLICATION-LEVEL STATE
'------------------------------------------------------------------------------
    'Restore the status bar only when its captured value is meaningful
        If m_SnapshotStatusBarKnown Then
            If Not UI_RuntimeTrySetBooleanPropertyIfNeeded( _
                Target:=Application, _
                PropertyName:="DisplayStatusBar", _
                NewValue:=m_SnapshotStatusBarVisible, _
                FailMsg:=Msg) Then

                UI_RuntimeHandleFailure _
                    ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                    CaptureFailureList, "StatusBar", Msg
            End If
        End If

    'Restore the scroll bars only when their captured value is meaningful;
    'Excel would change the Workbook Tabs with them
        If m_SnapshotScrollBarsKnown Then
            UI_RuntimeSetScrollBarsKeepingTabs _
                ProcName, m_SnapshotScrollBarsVisible, LogFailures, _
                Succeeded, FailureCount, FailureList, CaptureFailureList
        End If

    'Restore the formula bar only when its captured value is meaningful
        If m_SnapshotFormulaBarKnown Then
            If Not UI_RuntimeTrySetBooleanPropertyIfNeeded( _
                Target:=Application, _
                PropertyName:="DisplayFormulaBar", _
                NewValue:=m_SnapshotFormulaBarVisible, _
                FailMsg:=Msg) Then

                UI_RuntimeHandleFailure _
                    ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                    CaptureFailureList, "FormulaBar", Msg
            End If
        End If

'------------------------------------------------------------------------------
' RESTORE: WINDOW-LEVEL STATE BY OBJECT IDENTITY
'------------------------------------------------------------------------------
    'Walk the captured slots; never the live Application.Windows ordering
        For i = 1 To m_SnapshotWindowCount

        'Release any window resolved on the previous iteration
            Set MatchedWindow = Nothing

        'Resolve the retained object, or report why it is unusable
            If UI_SnapshotTryResolveWindow( _
                SnapshotIndex:=i, _
                WindowOut:=MatchedWindow, _
                FailMsg:=Msg) Then

            'Restore Headings when the captured value is meaningful
                If m_SnapshotHeadingsKnown(i) Then
                    If Not UI_RuntimeTrySetBooleanPropertyIfNeeded( _
                        Target:=MatchedWindow, _
                        PropertyName:="DisplayHeadings", _
                        NewValue:=m_SnapshotHeadingsVisible(i), _
                        FailMsg:=Msg) Then

                        UI_RuntimeHandleFailure _
                            ProcName, LogFailures, Succeeded, FailureCount, _
                            FailureList, CaptureFailureList, _
                            "Headings [" & m_SnapshotWindowLabels(i) & "]", Msg
                    End If
                End If

            'Restore Workbook Tabs when the captured value is meaningful
                If m_SnapshotWorkbookTabsKnown(i) Then
                    If Not UI_RuntimeTrySetBooleanPropertyIfNeeded( _
                        Target:=MatchedWindow, _
                        PropertyName:="DisplayWorkbookTabs", _
                        NewValue:=m_SnapshotWorkbookTabsVisible(i), _
                        FailMsg:=Msg) Then

                        UI_RuntimeHandleFailure _
                            ProcName, LogFailures, Succeeded, FailureCount, _
                            FailureList, CaptureFailureList, _
                            "WorkbookTabs [" & m_SnapshotWindowLabels(i) & "]", Msg
                    End If
                End If

            'Restore Gridlines when the captured value is meaningful
                If m_SnapshotGridlinesKnown(i) Then
                    If Not UI_RuntimeTrySetBooleanPropertyIfNeeded( _
                        Target:=MatchedWindow, _
                        PropertyName:="DisplayGridlines", _
                        NewValue:=m_SnapshotGridlinesVisible(i), _
                        FailMsg:=Msg) Then

                        UI_RuntimeHandleFailure _
                            ProcName, LogFailures, Succeeded, FailureCount, _
                            FailureList, CaptureFailureList, _
                            "Gridlines [" & m_SnapshotWindowLabels(i) & "]", Msg
                    End If
                End If

            Else

            'The captured window is gone; report it rather than
            'redirecting its state to a replacement window
                UI_RuntimeHandleFailure _
                    ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                    CaptureFailureList, _
                    "WindowIdentity [" & m_SnapshotWindowLabels(i) & "]", Msg

            End If

        Next i

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Leave the quiet scope exactly as it was entered
        UI_RuntimeEndQuietUpdate _
            OldScreenUpdating:=OldScreenUpdating, _
            QuietModeChanged:=QuietModeChanged

    'Release the guard, then apply a clear that an event handler deferred
        If OwnsRestoreGuard Then
            m_SnapshotRestoreActive = False

            If m_SnapshotClearDeferred Then
                UI_SnapshotClear
            End If
        End If

    'Publish the pass-level result and exit before the error handler
        UI_SnapshotRestoreCore = Succeeded
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Record the unexpected failure; the snapshot is deliberately retained
        UnexpectedDetail = UI_RuntimeBuildErrorText

        UI_RuntimeHandleFailure _
            ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
            CaptureFailureList, "Unexpected", UnexpectedDetail

        Resume SafeExit

End Function

Public Sub UI_SnapshotClear()

'
'------------------------------------------------------------------------------
'                             CLEAR SNAPSHOT STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Removes all captured state and releases every retained Window reference.
'
' WHY THIS EXISTS
'   The snapshot holds live COM references. Clearing is therefore not only a
'   logical reset but the point at which those references are released, which
'   matters when many workbooks are opened and closed in one session.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - While a restore pass runs, records the request and returns; the pass
'     clears when it ends.
'   - Otherwise resets the availability flag and every element Known flag.
'   - Resets every captured value.
'   - Erases the parallel arrays, releasing the retained Window objects.
'
' ERROR POLICY
'   - Does not raise during normal operation.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   Erase on a dynamic array that was never sized is legal, so this procedure
'   is safe to call before any capture has occurred.
'
'   A clear during a restore pass can only come from a caller's event
'   handler, run by the activation policy. Clearing then would make the pass
'   restore reset values in place of the captured ones (#44).
'
' CALLED FROM
'   - UI_SnapshotCaptureCore
'   - UI_SnapshotRestoreCore
'   - M_EXCEL_UI
'
' HISTORY
'   2026-12-17 - Defers a clear requested during a restore pass (#44).
'   2026-08-18
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DEFER DURING A RESTORE
'------------------------------------------------------------------------------
    'Leave the state to the running pass, which clears when it ends
        If m_SnapshotRestoreActive Then
            m_SnapshotClearDeferred = True
            Exit Sub
        End If

    'Nothing is deferred once the clear runs
        m_SnapshotClearDeferred = False

'------------------------------------------------------------------------------
' RESET FLAGS
'------------------------------------------------------------------------------
    'Mark the snapshot unavailable
        m_HasExcelUIStateSnapshot = False

    'Reset the best-effort Known flags
        m_SnapshotRibbonKnown = False
        m_SnapshotStatusBarKnown = False
        m_SnapshotScrollBarsKnown = False
        m_SnapshotFormulaBarKnown = False
        m_SnapshotTitleBarKnown = False

'------------------------------------------------------------------------------
' RESET VALUES
'------------------------------------------------------------------------------
    'Reset the application-level and frame values
        m_SnapshotRibbonVisible = False
        m_SnapshotStatusBarVisible = False
        m_SnapshotScrollBarsVisible = False
        m_SnapshotFormulaBarVisible = False
        m_SnapshotTitleBarVisible = False

    'Release the captured Ribbon owner
        Set m_SnapshotRibbonWindow = Nothing
        m_SnapshotRibbonLabel = vbNullString
        m_SnapshotRibbonHwnd = 0

    'Release the captured frame identity. The Window reference is dropped here
    'and only here, on the same terms as the per-window references below.
        m_SnapshotTitleBarHwnd = 0
        Set m_SnapshotTitleBarWindow = Nothing
        m_SnapshotTitleBarLabel = vbNullString

    'Reset the captured window count
        m_SnapshotWindowCount = 0

'------------------------------------------------------------------------------
' RELEASE WINDOW REFERENCES AND ARRAYS
'------------------------------------------------------------------------------
    'Release the retained Window objects and their diagnostic labels
        Erase m_SnapshotWindows
        Erase m_SnapshotWindowLabels

    'Release the per-window Headings state
        Erase m_SnapshotHeadingsKnown
        Erase m_SnapshotHeadingsVisible

    'Release the per-window Workbook Tabs state
        Erase m_SnapshotWorkbookTabsKnown
        Erase m_SnapshotWorkbookTabsVisible

    'Release the per-window Gridlines state
        Erase m_SnapshotGridlinesKnown
        Erase m_SnapshotGridlinesVisible

End Sub

Public Sub UI_InternalInjectRibbonActivationFault( _
    ByVal FaultKind As Long)
'
'------------------------------------------------------------------------------
'                         ARM RIBBON ACTIVATION FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Arms a one-shot fault for the Ribbon activation policy of the next
'   snapshot restore pass.
'
' WHY THIS EXISTS
'   The activation policy reports three failures that a host cannot be made
'   to produce on demand: a window that does not become active, a Ribbon
'   write the host refuses, and an entry window that closes while the
'   captured window is active, which only a caller's event handler could do.
'   Without a seam their order and their effect on focus are untestable.
'
' INPUTS
'   FaultKind
'     0  no fault
'     1  the captured window does not become active; nothing is activated
'     2  the Ribbon write fails after the captured window became active
'     4  the window that was active on entry reads as closed when focus is
'        returned
'
'     The values are bit flags and can be added together, so one pass can
'     report more than one failure. They are plain Longs rather than an
'     enumeration so that this seam adds one procedure to the project-public
'     surface and no type. The regression module mirrors the private
'     constants of this module.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Records the fault for the next restore pass to consume.
'   - That pass consumes it whether or not it fires, so a test that forgets
'     to disarm cannot fault a later restore.
'   - Bits that name no fault are ignored.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None
'
' NOTES
'   - Public only for same-project regression access. Option Private Module
'     prevents exposure to external VBA projects, so this is project-public
'     surface and not part of the supported facade.
'   - Production code must never call it.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_SNAPSHOT
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET SEAM
'------------------------------------------------------------------------------
    'Record the armed fault for the next restore pass to consume
        m_InjectRibbonActivationFault = FaultKind

End Sub

Public Sub UI_InternalInjectRibbonActivationHook( _
    ByVal MacroName As String)
'
'------------------------------------------------------------------------------
'                          ARM RIBBON ACTIVATION HOOK
'------------------------------------------------------------------------------
' PURPOSE
'   Arms a one-shot macro that the next restore pass runs right after the
'   activation policy made the captured Ribbon window active.
'
' WHY THIS EXISTS
'   Activating the captured window runs the caller's window and workbook
'   event handlers in the middle of the restore pass. A handler that clears,
'   captures or restores must not change the state the pass is restoring.
'   Event handlers need a class module, which this component does not ship,
'   so the hook runs the same calls from the same point of the pass.
'
' INPUTS
'   MacroName
'     A name Application.Run accepts, qualified with its workbook so that
'     it resolves while another workbook is active. An empty string
'     disarms the hook.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Records the macro for the next restore pass to consume.
'   - That pass consumes it whether or not it runs. It runs only when the
'     pass activates the captured window.
'
' ERROR POLICY
'   - Does not raise. An error raised by the macro is reported by the
'     restore pass as a Ribbon failure.
'
' DEPENDENCIES
'   None
'
' NOTES
'   - Public only for same-project regression access. Option Private Module
'     prevents exposure to external VBA projects, so this is project-public
'     surface and not part of the supported facade.
'   - Production code must never call it.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_SNAPSHOT
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET SEAM
'------------------------------------------------------------------------------
    'Record the armed hook for the next restore pass to consume
        m_InjectRibbonActivationHook = MacroName

End Sub

Private Function UI_SnapshotTryResolveTitleBarFrame( _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                       VERIFY CAPTURED TITLE BAR FRAME
'------------------------------------------------------------------------------
' PURPOSE
'   Confirms that the captured title-bar frame is still the frame that was
'   captured, before any state is written to it.
'
' WHY THIS EXISTS
'   The captured Boolean describes one specific top-level window. Restoring it
'   through whatever Application.Hwnd reports at restore time would apply that
'   value to whichever workbook window happens to be active, silently and with
'   a success result. Refusing to write is the only correct outcome when the
'   captured frame can no longer be proven present.
'
'   Two checks are required and neither is sufficient alone. IsWindow proves a
'   window exists at that handle, but Windows may reuse a handle value once its
'   original window is destroyed, so a passing handle does not prove identity.
'   The retained Window object cannot be recycled that way and supplies the
'   identity the handle cannot.
'
' INPUTS
'   FailMsg
'     ByRef diagnostic reason on failure. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the captured frame is present and may be written.
'     False => the frame is gone or unverifiable; nothing must be written.
'
' BEHAVIOR
'   - Rejects a cleared handle.
'   - Requires the handle to still name a live window.
'   - Rejects a handle captured without a Window object.
'   - Requires the retained Window object to still respond.
'   - Requires the retained Window's current Window.hWnd to equal the
'     captured handle, so a reissued handle cannot redirect the restore.
'   - Names the captured window in every failure message.
'
' ERROR POLICY
'   - Does not raise to callers.
'   - Returns False and populates FailMsg.
'
' DEPENDENCIES
'   - UI_InternalIsTitleBarFrameAlive
'   - UI_RuntimeTryGetBooleanProperty
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   The liveness probe reads DisplayHeadings, matching the per-window resolver:
'   it exists on every Window, has no side effect, and raises on a dead
'   wrapper, which is exactly the signal required.
'
' CALLED FROM
'   - UI_SnapshotRestoreCore
'
' HISTORY
'   2026-09-03 - Rejected a handle without its Window and required the
'                retained Window.hWnd to equal the captured handle.
'   2026-08-19
'
' UPDATED
'   2026-09-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_SNAPSHOT.UI_SnapshotTryResolveTitleBarFrame"

    Dim ProbeValue  As Boolean  'Non-mutating probe output
    Dim ProbeMsg    As String   'Diagnostic returned by the probe
    Dim FrameLabel  As String   'Captured window, for diagnostics
#If VBA7 Then
    Dim CurrentHwnd As LongPtr  'Handle still owned by retained Window
#Else
    Dim CurrentHwnd As Long 'Handle still owned by retained Window
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume the frame is unusable until both checks have passed
        UI_SnapshotTryResolveTitleBarFrame = False

    'Initialize the failure message buffer
        FailMsg = vbNullString

    'Name the captured window in whatever is reported below
        FrameLabel = m_SnapshotTitleBarLabel

        If Len(FrameLabel) = 0 Then
            FrameLabel = "captured window"
        End If

'------------------------------------------------------------------------------
' VALIDATE CAPTURED HANDLE
'------------------------------------------------------------------------------
    'A cleared handle means no frame identity was ever recorded
        If m_SnapshotTitleBarHwnd = 0 Then
            FailMsg = _
                "no captured title-bar frame identity; no state was applied"

            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' PROBE FRAME LIVENESS
'------------------------------------------------------------------------------
    'Refuse to write into a handle that no longer names a window
        If Not UI_InternalIsTitleBarFrameAlive(m_SnapshotTitleBarHwnd) Then
            FailMsg = _
                "captured title-bar window is no longer open; no state was " & _
                "applied | " & FrameLabel

            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' PROBE RETAINED WINDOW IDENTITY
'------------------------------------------------------------------------------
    'A handle without its captured Window identity is never safe to restore.
        If m_SnapshotTitleBarWindow Is Nothing Then
            FailMsg = _
                "captured title-bar Window identity is unavailable; no state " & _
                "was applied | " & FrameLabel
            GoTo SafeExit
        End If

    'Confirm the retained object still works using a non-mutating read of an
    'existing managed property
        If Not UI_RuntimeTryGetBooleanProperty( _
            Target:=m_SnapshotTitleBarWindow, _
            PropertyName:="DisplayHeadings", _
            ValueOut:=ProbeValue, _
            FailMsg:=ProbeMsg) Then

            FailMsg = _
                "captured title-bar window is no longer open or usable; no " & _
                "state was applied | " & FrameLabel

        'Append the underlying probe reason when one is available
            If Len(ProbeMsg) > 0 Then
                FailMsg = FailMsg & " | " & ProbeMsg
            End If

            GoTo SafeExit
        End If

    'Prove the retained Window still owns the exact native handle captured with
    'it. A recycled numeric handle therefore cannot redirect restoration.
        CurrentHwnd = m_SnapshotTitleBarWindow.hWnd

        If CurrentHwnd <> m_SnapshotTitleBarHwnd Then
            FailMsg = _
                "captured title-bar Window/hWnd identity no longer matches; " & _
                "no state was applied | " & FrameLabel
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RETURN RESULT
'------------------------------------------------------------------------------
    'Both the handle and the retained Window agree that the frame is present
        UI_SnapshotTryResolveTitleBarFrame = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Exit before the error-handler block
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'An unverifiable frame must never be written to
        UI_SnapshotTryResolveTitleBarFrame = False
        FailMsg = _
            "captured title-bar frame could not be verified; no state was " & _
            "applied | " & UI_RuntimeBuildErrorText

        Resume SafeExit

End Function

Private Function UI_SnapshotTryCaptureRibbon( _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                         CAPTURE RIBBON AND ITS OWNER
'------------------------------------------------------------------------------
' PURPOSE
'   Captures Ribbon visibility together with the Excel Window it was read from.
'
' WHY THIS EXISTS
'   Under the Single Document Interface each workbook window has its own
'   Ribbon, and the Ribbon read acts on the active window without naming it. A
'   Boolean stored on its own could later be restored to whichever window is
'   active then, and reported as a success.
'
'   The owning Window is resolved before the read and confirmed still active
'   after it, so the value and its owner describe the same window. A capture
'   that cannot prove that is reported, and the value is not kept.
'
' INPUTS
'   FailMsg
'     ByRef diagnostic reason on failure. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the value and its owning Window were both captured.
'     False => nothing was captured; the Ribbon stays unknown.
'
' BEHAVIOR
'   - Clears any previously captured Ribbon value and owner first.
'   - Resolves Application.ActiveWindow and its Window.hWnd, reads the
'     Ribbon, and reads the active window's Window.hWnd again.
'   - Publishes the value, the Window, its handle and its diagnostic label
'     only when both handles are the same. Windows are never compared with
'     Is: Excel returns a new wrapper from every read of ActiveWindow.
'
' ERROR POLICY
'   - Does not raise to callers.
'   - Returns False and populates FailMsg.
'
' DEPENDENCIES
'   - UI_RuntimeTryGetRibbonVisible
'   - UI_RuntimeBuildWindowLabel
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   Each refusal (no active window, a zero handle, an unreadable Ribbon, a
'   changed active window) returns False with a reason in FailMsg, which the
'   caller records as a Ribbon failure. The Ribbon is then left unknown.
'
' CALLED FROM
'   - UI_SnapshotCaptureCore
'
' HISTORY
'   2026-11-06 - Windows compared by Window.hWnd: Is rejects the same
'                window on a real host.
'   2026-11-03
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_SNAPSHOT.UI_SnapshotTryCaptureRibbon"

    Dim OwnerWindow     As Object   'Active window before the read
    Dim ActiveAfterRead As Object   'Active window after the read
    Dim RibbonVisible   As Boolean  'Value read from the host
    Dim ReadMsg         As String   'Diagnostic returned by the read
#If VBA7 Then
    Dim OwnerHwnd   As LongPtr  'Frame of the owner before the read
#Else
    Dim OwnerHwnd   As Long 'Frame of the owner before the read
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until both the value and its owner are captured
        UI_SnapshotTryCaptureRibbon = False
        FailMsg = vbNullString

    'Start from a cleared value and owner, so a failed capture cannot leave a
    'previous owner in place for restore to trust
        m_SnapshotRibbonKnown = False
        m_SnapshotRibbonVisible = False
        Set m_SnapshotRibbonWindow = Nothing
        m_SnapshotRibbonLabel = vbNullString
        m_SnapshotRibbonHwnd = 0

'------------------------------------------------------------------------------
' RESOLVE OWNER AND READ
'------------------------------------------------------------------------------
    'The Ribbon read acts on the active window, so that window is the owner
        Set OwnerWindow = Application.ActiveWindow

        If OwnerWindow Is Nothing Then
            FailMsg = _
                "no active Excel Window owns the Ribbon; its state was not " & _
                "captured"
            GoTo SafeExit
        End If

    'The handle identifies the owner; a later wrapper of the same window is a
    'different object, so Is cannot be used
        OwnerHwnd = OwnerWindow.hWnd

        If OwnerHwnd = 0 Then
            FailMsg = _
                "the active Excel Window reported no frame handle; the " & _
                "Ribbon state was not captured"
            GoTo SafeExit
        End If

        If Not UI_RuntimeTryGetRibbonVisible( _
            IsVisible:=RibbonVisible, _
            FailMsg:=ReadMsg) Then

            FailMsg = ReadMsg
            GoTo SafeExit
        End If

    'A window activated during the read would make the value describe a
    'different window from the one recorded as its owner
        Set ActiveAfterRead = Application.ActiveWindow

        If ActiveAfterRead Is Nothing Then
            FailMsg = _
                "the active Excel Window changed while the Ribbon was read; " & _
                "its state was not captured"
            GoTo SafeExit
        End If

        If ActiveAfterRead.hWnd <> OwnerHwnd Then
            FailMsg = _
                "the active Excel Window changed while the Ribbon was read; " & _
                "its state was not captured"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' PUBLISH
'------------------------------------------------------------------------------
    'Keep the value only together with its owner
        m_SnapshotRibbonVisible = RibbonVisible
        Set m_SnapshotRibbonWindow = OwnerWindow
        m_SnapshotRibbonHwnd = OwnerHwnd
        m_SnapshotRibbonLabel = UI_RuntimeBuildWindowLabel(OwnerWindow)
        m_SnapshotRibbonKnown = True

        UI_SnapshotTryCaptureRibbon = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Exit before the error-handler block
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'An owner that could not be proven means the value is not kept
        m_SnapshotRibbonKnown = False
        m_SnapshotRibbonVisible = False
        Set m_SnapshotRibbonWindow = Nothing
        m_SnapshotRibbonLabel = vbNullString
        m_SnapshotRibbonHwnd = 0

        UI_SnapshotTryCaptureRibbon = False
        FailMsg = UI_RuntimeBuildErrorText

        Resume SafeExit

End Function

Private Function UI_SnapshotTryResolveRibbonWindow( _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                          VERIFY RIBBON OWNER WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Confirms that the Window the Ribbon value was captured from is still open
'   and is the active window, before the Ribbon is written.
'
' WHY THIS EXISTS
'   Every Ribbon write available to this component acts on the active window
'   and accepts no target. Writing while any other window is active would
'   apply the captured value to that window and leave its owner unrestored,
'   while reporting success. Under the default policy refusing is the only
'   accurate outcome; activating the captured window moves focus and fires
'   workbook events, so it is a separate policy the caller must ask for (#44).
'
' INPUTS
'   FailMsg
'     ByRef diagnostic reason on failure. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the captured owner is open and active; the Ribbon may be
'              written.
'     False => the owner is gone, unverifiable or not active; nothing must be
'              written.
'
' BEHAVIOR
'   - Requires the captured owner to pass UI_SnapshotTryVerifyRibbonOwner:
'     the retained Window still responds and still reports the captured
'     Window.hWnd, so a reissued handle cannot pass.
'   - Requires Application.ActiveWindow to report that same handle. Never
'     compares windows with Is, and never by caption, workbook name or
'     collection index.
'   - Names the captured window in every failure message.
'   - Never activates a window.
'
' ERROR POLICY
'   - Does not raise to callers.
'   - Returns False and populates FailMsg.
'
' DEPENDENCIES
'   - UI_SnapshotTryVerifyRibbonOwner
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   Excel returns a new COM wrapper from every read of
'   Application.ActiveWindow, so Is rejects even the same window; the handle
'   is the comparison that holds.
'
' CALLED FROM
'   - UI_SnapshotRestoreCore
'
' HISTORY
'   2026-12-17 - The owner checks moved to UI_SnapshotTryVerifyRibbonOwner,
'                which the activation policy shares (#44). No behavior
'                change.
'   2026-11-06 - Windows compared by Window.hWnd: Is rejects the same
'                window on a real host.
'   2026-11-03
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_SNAPSHOT.UI_SnapshotTryResolveRibbonWindow"

    Dim ActiveNow   As Object   'Active window at restore time
    Dim OwnerLabel  As String   'Captured window, for diagnostics

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume the owner is unusable until every check has passed
        UI_SnapshotTryResolveRibbonWindow = False
        FailMsg = vbNullString

    'Name the captured window in whatever is reported below
        OwnerLabel = m_SnapshotRibbonLabel

        If Len(OwnerLabel) = 0 Then
            OwnerLabel = "captured window"
        End If

'------------------------------------------------------------------------------
' VALIDATE OWNER
'------------------------------------------------------------------------------
    'The captured window must still be open and still be the captured window
        If Not UI_SnapshotTryVerifyRibbonOwner(FailMsg) Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' VALIDATE ACTIVE WINDOW
'------------------------------------------------------------------------------
    'The Ribbon write acts on the active window, so the owner must be that
    'window. Excel returns a new wrapper from every read of ActiveWindow, so
    'the frame handle, not Is, is the comparison that holds.
        Set ActiveNow = Application.ActiveWindow

        If ActiveNow Is Nothing Then
            FailMsg = _
                "no Excel Window is active; the Ribbon was not restored and " & _
                "no window was activated | " & OwnerLabel
            GoTo SafeExit
        End If

        If ActiveNow.hWnd <> m_SnapshotRibbonHwnd Then
            FailMsg = _
                "captured Ribbon window is not the active window; the " & _
                "Ribbon acts only on the active window, so no state was " & _
                "applied and no window was activated | " & OwnerLabel
            GoTo SafeExit
        End If

    'The captured owner is open and active
        UI_SnapshotTryResolveRibbonWindow = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Exit before the error-handler block
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'An unverifiable owner must never receive the captured value
        UI_SnapshotTryResolveRibbonWindow = False
        FailMsg = _
            "captured Ribbon window could not be verified; no state was " & _
            "applied | " & UI_RuntimeBuildErrorText

        Resume SafeExit

End Function

Private Function UI_SnapshotTryVerifyRibbonOwner( _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                         VERIFY CAPTURED RIBBON OWNER
'------------------------------------------------------------------------------
' PURPOSE
'   Confirms that the Window the Ribbon value was captured from is still open
'   and is still the captured window, whichever window is active.
'
' WHY THIS EXISTS
'   Both Ribbon policies that write need the same proof before anything is
'   written or activated: the default policy before it compares the owner
'   with the active window, and the activation policy before it activates
'   the owner. A closed or reissued window must never receive the captured
'   value or the focus.
'
' INPUTS
'   FailMsg
'     ByRef diagnostic reason on failure. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the retained Window responds and reports the captured handle.
'     False => the owner is gone or unverifiable; nothing must be written or
'              activated.
'
' BEHAVIOR
'   - Requires the retained Window object and its captured handle.
'   - Requires that object to still respond to a non-mutating read of
'     DisplayHeadings.
'   - Requires its Window.hWnd to still equal the captured handle, so a
'     handle that Windows reissued to another window cannot pass.
'   - Names the captured window in every failure message.
'   - Never activates a window.
'
' ERROR POLICY
'   - Does not raise to callers.
'   - Returns False and populates FailMsg.
'
' DEPENDENCIES
'   - UI_RuntimeTryGetBooleanProperty
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   The failure messages are the ones UI_SnapshotTryResolveRibbonWindow
'   reported before these checks moved here.
'
' CALLED FROM
'   - UI_SnapshotTryResolveRibbonWindow
'   - UI_SnapshotRestoreRibbonByActivation
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_SNAPSHOT.UI_SnapshotTryVerifyRibbonOwner"

    Dim ProbeValue  As Boolean  'Non-mutating probe output
    Dim ProbeMsg    As String   'Diagnostic returned by the probe
    Dim OwnerLabel  As String   'Captured window, for diagnostics
#If VBA7 Then
    Dim CurrentHwnd As LongPtr  'Handle the retained Window reports
#Else
    Dim CurrentHwnd As Long 'Handle the retained Window reports
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume the owner is unusable until every check has passed
        UI_SnapshotTryVerifyRibbonOwner = False
        FailMsg = vbNullString

    'Name the captured window in whatever is reported below
        OwnerLabel = m_SnapshotRibbonLabel

        If Len(OwnerLabel) = 0 Then
            OwnerLabel = "captured window"
        End If

'------------------------------------------------------------------------------
' VALIDATE OWNER
'------------------------------------------------------------------------------
    'A value without its owner is never safe to restore
        If m_SnapshotRibbonWindow Is Nothing Or m_SnapshotRibbonHwnd = 0 Then
            FailMsg = _
                "captured Ribbon Window identity is unavailable; no state " & _
                "was applied | " & OwnerLabel
            GoTo SafeExit
        End If

    'Confirm the retained object still works using a non-mutating read of an
    'existing managed property
        If Not UI_RuntimeTryGetBooleanProperty( _
            Target:=m_SnapshotRibbonWindow, _
            PropertyName:="DisplayHeadings", _
            ValueOut:=ProbeValue, _
            FailMsg:=ProbeMsg) Then

            FailMsg = _
                "captured Ribbon window is no longer open or usable; no " & _
                "state was applied | " & OwnerLabel

        'Append the underlying probe reason when one is available
            If Len(ProbeMsg) > 0 Then
                FailMsg = FailMsg & " | " & ProbeMsg
            End If

            GoTo SafeExit
        End If

    'The retained Window must still own the captured frame, so a handle that
    'Windows reissued to another window cannot pass for the owner
        CurrentHwnd = m_SnapshotRibbonWindow.hWnd

        If CurrentHwnd <> m_SnapshotRibbonHwnd Then
            FailMsg = _
                "captured Ribbon window is no longer open or usable; its " & _
                "frame handle changed, so no state was applied | " & OwnerLabel
            GoTo SafeExit
        End If

    'The captured owner is open and is still the captured window
        UI_SnapshotTryVerifyRibbonOwner = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Exit before the error-handler block
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'An unverifiable owner must never receive the captured value
        UI_SnapshotTryVerifyRibbonOwner = False
        FailMsg = _
            "captured Ribbon window could not be verified; no state was " & _
            "applied | " & UI_RuntimeBuildErrorText

        Resume SafeExit

End Function

Private Sub UI_SnapshotRestoreRibbonByActivation( _
    ByVal ProcName As String, _
    ByVal LogFailures As Boolean, _
    ByRef Succeeded As Boolean, _
    ByRef FailureCount As Long, _
    ByRef FailureList As Variant, _
    ByVal CaptureFailureList As Boolean, _
    ByVal RibbonFault As Long, _
    ByVal ActivationHook As String)
'
'------------------------------------------------------------------------------
'                 RESTORE THE RIBBON BY ACTIVATING ITS WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Restores the captured Ribbon value to the window it was read from by
'   activating that window, writing, and returning focus to the window that
'   was active on entry.
'
' WHY THIS EXISTS
'   Every Ribbon mechanism this component can use acts on the active window
'   and accepts no target. When another window is active, the only way to
'   reach the captured window's Ribbon is to make it active for the write.
'   That moves focus and fires events in caller code, so it runs only when
'   the caller passed the activation policy (#44).
'
' INPUTS
'   ProcName
'     Public caller name used for diagnostics.
'
'   LogFailures
'     True to emit Immediate Window diagnostics; False for result-only use.
'
'   Succeeded
'     ByRef pass-level success flag; set to False by a recorded failure.
'
'   FailureCount
'     ByRef structured-result count buffer.
'
'   FailureList
'     ByRef structured-result list buffer.
'
'   CaptureFailureList
'     True when FailureList should be populated.
'
'   RibbonFault
'     The Ribbon faults armed for this pass, a combination of the
'     RIBBON_FAULT_* flags. RIBBON_FAULT_NONE in production.
'
'   ActivationHook
'     Macro to run right after the captured window became active, or an
'     empty string. Always empty in production.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Verifies the captured owner first. A closed or reissued owner is a
'     Ribbon failure, and nothing is activated or written.
'   - Records the active window and its Window.hWnd on entry.
'   - When the owner is already active, writes without activating anything.
'   - Otherwise activates the owner and proves by its handle that it became
'     active. When it did not, reports RibbonActivate and writes nothing.
'   - Writes the Ribbon, and reports a Ribbon failure when the write fails.
'   - On every exit after the entry window was recorded, including a failed
'     activation, a failed write and an unexpected error, hands focus back
'     through UI_SnapshotReturnRibbonFocus.
'
' ERROR POLICY
'   - Does not raise.
'   - An unexpected error is reported as a Ribbon failure, and focus is still
'     returned.
'
' DEPENDENCIES
'   - UI_SnapshotTryVerifyRibbonOwner
'   - UI_SnapshotTryActivateWindow
'   - Application.Run, for the test hook only
'   - UI_SnapshotReturnRibbonFocus
'   - UI_RuntimeTrySetRibbonVisibleIfNeeded
'   - UI_RuntimeBuildWindowLabel
'   - UI_RuntimeHandleFailure
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   Application.EnableEvents is not changed: activating the owner and
'   returning focus each fire the caller's window and workbook events, which
'   is why the policy is opt-in. The restore guard held by
'   UI_SnapshotRestoreCore keeps those handlers from changing the snapshot
'   this procedure reads. Windows are compared by Window.hWnd, never
'   with Is, because Excel returns a new wrapper from every read of
'   Application.ActiveWindow.
'
' CALLED FROM
'   - UI_SnapshotRestoreCore
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_SNAPSHOT.UI_SnapshotRestoreRibbonByActivation"

    Dim PriorWindow     As Object   'Window active on entry
    Dim PriorLabel      As String   'Window active on entry, for diagnostics
    Dim OwnerLabel      As String   'Captured window, for diagnostics
    Dim Msg             As String   'Per-step failure reason
    Dim OwnerIsActive   As Boolean  'The captured window is the active one
    Dim WriteSucceeded  As Boolean  'The Ribbon write reported success
#If VBA7 Then
    Dim PriorHwnd   As LongPtr  'Handle of the window active on entry
#Else
    Dim PriorHwnd   As Long 'Handle of the window active on entry
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Name the captured window in whatever is reported below
        OwnerLabel = m_SnapshotRibbonLabel

        If Len(OwnerLabel) = 0 Then
            OwnerLabel = "captured window"
        End If

'------------------------------------------------------------------------------
' VERIFY CAPTURED OWNER
'------------------------------------------------------------------------------
    'A closed or reissued owner receives neither the focus nor the value
        If Not UI_SnapshotTryVerifyRibbonOwner(Msg) Then
            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "Ribbon", Msg
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RECORD THE ACTIVE WINDOW
'------------------------------------------------------------------------------
    'Remember the window to return focus to, by its frame handle
        Set PriorWindow = Application.ActiveWindow

        If Not PriorWindow Is Nothing Then
            PriorHwnd = PriorWindow.hWnd
            PriorLabel = UI_RuntimeBuildWindowLabel(PriorWindow)
        End If

'------------------------------------------------------------------------------
' ACTIVATE THE CAPTURED WINDOW
'------------------------------------------------------------------------------
    'The owner may already be the active window
        OwnerIsActive = (PriorHwnd = m_SnapshotRibbonHwnd)

    'Otherwise activate it, and write nothing unless it became active
        If Not OwnerIsActive Then
            OwnerIsActive = UI_SnapshotTryActivateWindow( _
                TargetWindow:=m_SnapshotRibbonWindow, _
                ExpectedHwnd:=m_SnapshotRibbonHwnd, _
                InjectFailure:=((RibbonFault And RIBBON_FAULT_ACTIVATE) <> 0), _
                FailMsg:=Msg)

            If Not OwnerIsActive Then
                UI_RuntimeHandleFailure _
                    ProcName, LogFailures, Succeeded, FailureCount, _
                    FailureList, CaptureFailureList, "RibbonActivate", _
                    "captured Ribbon window could not be activated; the " & _
                    "Ribbon was not restored | " & OwnerLabel & " | " & Msg
                GoTo SafeExit
            End If

        'An armed hook runs where the caller's activation handlers run
            If Len(ActivationHook) > 0 Then
                Application.Run ActivationHook
            End If
        End If

'------------------------------------------------------------------------------
' WRITE THE RIBBON
'------------------------------------------------------------------------------
    'An armed write fault stands in for a write the host refuses
        If (RibbonFault And RIBBON_FAULT_WRITE) <> 0 Then
            WriteSucceeded = False
            Msg = "injected Ribbon write failure"
        Else
            WriteSucceeded = UI_RuntimeTrySetRibbonVisibleIfNeeded( _
                IsVisible:=m_SnapshotRibbonVisible, _
                FailMsg:=Msg)
        End If

    'Report a failed write; focus is still returned on exit
        If Not WriteSucceeded Then
            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "Ribbon", Msg & " | " & OwnerLabel
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Hand focus back whenever the entry window was recorded; the helper does
    'nothing when focus did not move
        If Not PriorWindow Is Nothing Then
            UI_SnapshotReturnRibbonFocus _
                ProcName:=ProcName, _
                LogFailures:=LogFailures, _
                Succeeded:=Succeeded, _
                FailureCount:=FailureCount, _
                FailureList:=FailureList, _
                CaptureFailureList:=CaptureFailureList, _
                PriorWindow:=PriorWindow, _
                PriorHwnd:=PriorHwnd, _
                PriorLabel:=PriorLabel, _
                RibbonFault:=RibbonFault
        End If

    'Release the entry window and exit before the error handler
        Set PriorWindow = Nothing
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Record the unexpected failure; focus may already have moved, so the exit
    'path still returns it
        UI_RuntimeHandleFailure _
            ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
            CaptureFailureList, "Ribbon", UI_RuntimeBuildErrorText

        Resume SafeExit

End Sub

#If VBA7 Then
Private Sub UI_SnapshotReturnRibbonFocus( _
    ByVal ProcName As String, _
    ByVal LogFailures As Boolean, _
    ByRef Succeeded As Boolean, _
    ByRef FailureCount As Long, _
    ByRef FailureList As Variant, _
    ByVal CaptureFailureList As Boolean, _
    ByVal PriorWindow As Object, _
    ByVal PriorHwnd As LongPtr, _
    ByVal PriorLabel As String, _
    ByVal RibbonFault As Long)
#Else
Private Sub UI_SnapshotReturnRibbonFocus( _
    ByVal ProcName As String, _
    ByVal LogFailures As Boolean, _
    ByRef Succeeded As Boolean, _
    ByRef FailureCount As Long, _
    ByRef FailureList As Variant, _
    ByVal CaptureFailureList As Boolean, _
    ByVal PriorWindow As Object, _
    ByVal PriorHwnd As Long, _
    ByVal PriorLabel As String, _
    ByVal RibbonFault As Long)
#End If
'
'------------------------------------------------------------------------------
'                    RETURN FOCUS AFTER A RIBBON ACTIVATION
'------------------------------------------------------------------------------
' PURPOSE
'   Activates again the window that was active before the Ribbon activation
'   policy moved focus, and reports when it cannot.
'
' WHY THIS EXISTS
'   The activation policy borrows focus for one write. Leaving the captured
'   window active would change which window the user and the caller's code
'   work in. Focus must go back to the same window, proved by its handle,
'   and never to a window that only resembles it.
'
' INPUTS
'   ProcName
'     Public caller name used for diagnostics.
'
'   LogFailures
'     True to emit Immediate Window diagnostics; False for result-only use.
'
'   Succeeded
'     ByRef pass-level success flag; set to False by a recorded failure.
'
'   FailureCount
'     ByRef structured-result count buffer.
'
'   FailureList
'     ByRef structured-result list buffer.
'
'   CaptureFailureList
'     True when FailureList should be populated.
'
'   PriorWindow
'     The Excel Window that was active on entry.
'
'   PriorHwnd
'     Its Window.hWnd on entry.
'
'   PriorLabel
'     Diagnostic label of that window.
'
'   RibbonFault
'     The Ribbon faults armed for this pass. RIBBON_FAULT_PRIOR_GONE makes the
'     entry window read as closed.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Does nothing when the active window still reports PriorHwnd.
'   - Otherwise requires PriorWindow to still respond to a non-mutating read
'     and to still report PriorHwnd; when it does not, reports RibbonFocus
'     and leaves focus where it is.
'   - Activates PriorWindow and proves by its handle that it became active;
'     reports RibbonFocus when it did not.
'
' ERROR POLICY
'   - Does not raise.
'   - An unexpected error is reported as RibbonFocus.
'
' DEPENDENCIES
'   - UI_SnapshotTryActivateWindow
'   - UI_RuntimeTryGetBooleanProperty
'   - UI_RuntimeHandleFailure
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   A caller's activation event handler can close the entry window while the
'   captured window is active. That window is then reported, never replaced
'   by another one.
'
' CALLED FROM
'   - UI_SnapshotRestoreRibbonByActivation
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_SNAPSHOT.UI_SnapshotReturnRibbonFocus"

    Dim ActiveNow   As Object   'Window active before focus is returned
    Dim Msg         As String   'Per-step failure reason
    Dim PriorUsable As Boolean  'The entry window is still the same window
    Dim ProbeValue  As Boolean  'Non-mutating probe output
#If VBA7 Then
    Dim ActiveHwnd  As LongPtr  'Handle of the window active now
#Else
    Dim ActiveHwnd  As Long 'Handle of the window active now
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' CHECK WHETHER FOCUS MOVED
'------------------------------------------------------------------------------
    'Return focus only when the active window is no longer the entry window
        Set ActiveNow = Application.ActiveWindow

        If Not ActiveNow Is Nothing Then
            ActiveHwnd = ActiveNow.hWnd
        End If

        If ActiveHwnd = PriorHwnd Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' VERIFY THE ENTRY WINDOW
'------------------------------------------------------------------------------
    'An armed fault reads the entry window as closed
        PriorUsable = ((RibbonFault And RIBBON_FAULT_PRIOR_GONE) = 0)

    'The entry window must still respond to a non-mutating read
        If PriorUsable Then
            PriorUsable = UI_RuntimeTryGetBooleanProperty( _
                Target:=PriorWindow, _
                PropertyName:="DisplayHeadings", _
                ValueOut:=ProbeValue, _
                FailMsg:=Msg)
        End If

    'And it must still be the same window
        If PriorUsable Then
            PriorUsable = (PriorWindow.hWnd = PriorHwnd)
        End If

        If Not PriorUsable Then
            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "RibbonFocus", _
                "previously active window is no longer open or usable; " & _
                "focus was left on the captured Ribbon window | " & PriorLabel
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' ACTIVATE THE ENTRY WINDOW
'------------------------------------------------------------------------------
    'Activate it and prove by its handle that it became active
        If Not UI_SnapshotTryActivateWindow( _
            TargetWindow:=PriorWindow, _
            ExpectedHwnd:=PriorHwnd, _
            InjectFailure:=False, _
            FailMsg:=Msg) Then

            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "RibbonFocus", _
                "previously active window could not be activated again | " & _
                PriorLabel & " | " & Msg
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Release the active window and exit before the error handler
        Set ActiveNow = Nothing
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the unexpected failure against the focus step
        UI_RuntimeHandleFailure _
            ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
            CaptureFailureList, "RibbonFocus", UI_RuntimeBuildErrorText

        Resume SafeExit

End Sub

#If VBA7 Then
Private Function UI_SnapshotTryActivateWindow( _
    ByVal TargetWindow As Object, _
    ByVal ExpectedHwnd As LongPtr, _
    ByVal InjectFailure As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Private Function UI_SnapshotTryActivateWindow( _
    ByVal TargetWindow As Object, _
    ByVal ExpectedHwnd As Long, _
    ByVal InjectFailure As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                   ACTIVATE A WINDOW AND PROVE IT IS ACTIVE
'------------------------------------------------------------------------------
' PURPOSE
'   Activates an Excel Window and confirms, by its frame handle, that it is
'   then the active window.
'
' WHY THIS EXISTS
'   Window.Activate can return without the window becoming active, and a
'   caller's activation event handler can move focus elsewhere. The Ribbon
'   write that follows acts on whatever window is active, so the activation
'   must be proved, not assumed.
'
' INPUTS
'   TargetWindow
'     The Excel Window to activate.
'
'   ExpectedHwnd
'     Its Window.hWnd, which Application.ActiveWindow must report afterwards.
'
'   InjectFailure
'     True to report a failure without activating anything, for the
'     regression seam.
'
'   FailMsg
'     ByRef diagnostic reason on failure. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the window is active and reports ExpectedHwnd.
'     False => the activation raised, another window is active, or none is.
'
' BEHAVIOR
'   - Calls TargetWindow.Activate.
'   - Reads Application.ActiveWindow and compares its Window.hWnd with
'     ExpectedHwnd.
'
' ERROR POLICY
'   - Does not raise to callers.
'   - Returns False and populates FailMsg.
'
' DEPENDENCIES
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   None
'
' CALLED FROM
'   - UI_SnapshotRestoreRibbonByActivation
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_SNAPSHOT.UI_SnapshotTryActivateWindow"

    Dim ActiveNow   As Object   'Window active after the activation

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the active window has been proved
        UI_SnapshotTryActivateWindow = False
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' ACTIVATE
'------------------------------------------------------------------------------
    'An armed fault stands in for an activation the host refuses
        If InjectFailure Then
            FailMsg = "injected activation failure"
            GoTo SafeExit
        End If

    'Ask Excel to activate the window
        TargetWindow.Activate

'------------------------------------------------------------------------------
' VERIFY THE ACTIVE WINDOW
'------------------------------------------------------------------------------
    'The window is active only when the active window reports its handle
        Set ActiveNow = Application.ActiveWindow

        If ActiveNow Is Nothing Then
            FailMsg = "no Excel Window is active after the activation"
            GoTo SafeExit
        End If

        If ActiveNow.hWnd <> ExpectedHwnd Then
            FailMsg = "a different Excel Window is active after the activation"
            GoTo SafeExit
        End If

    'The window is active
        UI_SnapshotTryActivateWindow = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Release the active window and exit before the error-handler block
        Set ActiveNow = Nothing
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'An activation that raised is a failure, never a success
        UI_SnapshotTryActivateWindow = False
        FailMsg = "activation failed | " & UI_RuntimeBuildErrorText

        Resume SafeExit

End Function

Private Function UI_SnapshotTryResolveWindow( _
    ByVal SnapshotIndex As Long, _
    ByRef WindowOut As Object, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                           RESOLVE CAPTURED WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Resolves one captured Excel Window by validating and returning the retained
'   Window object reference held in the snapshot.
'
' WHY THIS EXISTS
'   Re-enumerating Application.Windows may return a different COM wrapper for
'   the same live Excel window. Comparing that wrapper with the retained one
'   through the Is operator can therefore reject a valid surviving window.
'
'   The retained object reference is the authoritative identity and is used
'   directly, provided it remains usable. That is what makes restoration safe
'   against reordering, and what stops captured state from ever landing on a
'   replacement window that happens to occupy the same collection index.
'
' INPUTS
'   SnapshotIndex
'     1-based index into the internal snapshot arrays.
'
'   WindowOut
'     ByRef. Receives the retained captured Window object, or Nothing.
'
'   FailMsg
'     ByRef diagnostic reason on failure.
'
' RETURNS
'   Boolean
'     True  => the retained captured Window reference remains usable.
'     False => the captured Window was closed or its reference is unavailable.
'
' BEHAVIOR
'   - Validates the snapshot index against the captured range.
'   - Retrieves the exact Window object retained during capture.
'   - Performs a non-mutating property read to confirm the object still works.
'   - Never searches by collection index, caption, workbook name or hWnd.
'   - Never redirects captured state to a newly created replacement window.
'
' ERROR POLICY
'   - Does not raise to callers.
'   - Returns False and populates FailMsg.
'
' DEPENDENCIES
'   - UI_RuntimeTryGetBooleanProperty
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   The liveness probe reads DisplayHeadings because it is a managed property
'   that exists on every Window and has no side effect. A dead COM wrapper
'   raises on that read, which is exactly the signal required.
'
' CALLED FROM
'   - UI_SnapshotRestoreCore
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_SNAPSHOT.UI_SnapshotTryResolveWindow"

    Dim CapturedWindow  As Object   'Exact object retained at capture
    Dim ProbeValue      As Boolean  'Non-mutating probe output
    Dim ProbeMsg        As String   'Diagnostic returned by the probe

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the retained reference is proven usable
        UI_SnapshotTryResolveWindow = False

    'Initialize the output and the failure message buffer
        Set WindowOut = Nothing
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE SNAPSHOT INDEX
'------------------------------------------------------------------------------
    'Reject an index outside the captured range
        If SnapshotIndex < 1 Or SnapshotIndex > m_SnapshotWindowCount Then
            FailMsg = "snapshot index is outside the captured window range"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RETRIEVE CAPTURED WINDOW REFERENCE
'------------------------------------------------------------------------------
    'Take the exact object retained at capture time
        Set CapturedWindow = m_SnapshotWindows(SnapshotIndex)

        If CapturedWindow Is Nothing Then
            FailMsg = "captured window reference is unavailable"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' VALIDATE RETAINED WINDOW REFERENCE
'------------------------------------------------------------------------------
    'Confirm the retained object still works using a non-mutating read of an
    'existing managed property
        If Not UI_RuntimeTryGetBooleanProperty( _
            Target:=CapturedWindow, _
            PropertyName:="DisplayHeadings", _
            ValueOut:=ProbeValue, _
            FailMsg:=ProbeMsg) Then

            FailMsg = _
                "captured window is no longer open or usable; no state was applied"

        'Append the underlying probe reason when one is available
            If Len(ProbeMsg) > 0 Then
                FailMsg = FailMsg & " | " & ProbeMsg
            End If

            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RETURN EXACT CAPTURED WINDOW
'------------------------------------------------------------------------------
    'Publish the retained object; never a freshly enumerated wrapper
        Set WindowOut = CapturedWindow
        UI_SnapshotTryResolveWindow = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Exit before the error-handler block
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the unexpected runtime error and publish no window
        FailMsg = UI_RuntimeBuildErrorText
        Set WindowOut = Nothing

        Resume SafeExit

End Function
