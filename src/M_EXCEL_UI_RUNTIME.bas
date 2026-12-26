Attribute VB_Name = "M_EXCEL_UI_RUNTIME"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: M_EXCEL_UI_RUNTIME
'==============================================================================
' PURPOSE
'   Provides the shared fail-soft runtime services used by the public Excel UI
'   facade and by the snapshot engine: structured result buffering, ordered
'   diagnostics, Ribbon access, generic Boolean property access, and the
'   quiet-update scope that suppresses Application.ScreenUpdating and restores
'   only a suppression it confirmed.
'
' WHY THIS EXISTS
'   M_EXCEL_UI and M_EXCEL_UI_SNAPSHOT both need identical result buffering,
'   diagnostic formatting, Ribbon reads and writes, object-model property reads
'   and writes, and ScreenUpdating preservation. Duplicating those operations in
'   each module would allow the two copies to drift apart, and making either
'   module depend on the other would create a circular module dependency.
'
'   Centralizing them here gives one implementation of the "Stage | Detail"
'   diagnostic contract, one no-op suppression policy, and one quiet-update
'   scope, while leaving this module free of any project-module dependency of
'   its own.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Records failures into the Boolean / count / list result contract, in
'     insertion order, and logs them to the Immediate Window on request.
'   - Reads and writes the Ribbon and Boolean object-model properties without
'     raising, reading first so that a value already correct is not written.
'   - Writes the Scroll Bars and then writes back each window's Workbook Tabs,
'     which Excel changes with them.
'   - Provides the quiet-update scope that suppresses ScreenUpdating and
'     restores it only when a readback confirmed that this scope suppressed it.
'   - Builds the shared diagnostic text: the Err description, the window label
'     and the log line.
'   - Holds three one-shot regression seams, armed through the
'     UI_InternalInject... procedures and each consumed by its next use.
'
' ERROR POLICY
'   - Entry points are fail-soft and do not raise to callers.
'   - UI_RuntimeHandleFailure logs to the Immediate Window only when
'     LogFailures is True. UI_RuntimeLogFailure always logs; its callers
'     decide when to call it.
'   - No MsgBox or other user-interface message is raised.
'
' DEPENDENCIES
'   None. This module deliberately has no project-module dependency so that it
'   can sit underneath both M_EXCEL_UI and M_EXCEL_UI_SNAPSHOT.
'
' NOTES
'   - VBA's And and Or are not short-circuit: both operands are always
'     evaluated. Guards whose right operand can fault must be nested.
'   - UI_RuntimeTryAppendFailureEntry, called by UI_RuntimeAddFailure, grows
'     the failure list with ReDim Preserve. Growth is attempted, not assumed;
'     see DIAGNOSTIC DURABILITY below.
'   - A failed readback after the ScreenUpdating write refuses ownership, so
'     the host can be left suppressed with nothing owning it. No rollback is
'     attempted. A restore the host refuses at the end of the scope is
'     silent.
'
' INTERNAL SURFACE
'   Diagnostics and result buffers:
'     - UI_RuntimeHandleFailure
'     - UI_RuntimeClearResultBuffer
'     - UI_RuntimePublishFailureList
'     - UI_RuntimeBuildErrorText
'     - UI_RuntimeBuildWindowLabel
'     - UI_RuntimeLogFailure
'
'   Quiet-update scope:
'     - UI_RuntimeBeginQuietUpdate
'     - UI_RuntimeEndQuietUpdate
'
'   Host access:
'     - UI_RuntimeTryGetRibbonVisible
'     - UI_RuntimeTrySetRibbonVisibleIfNeeded
'     - UI_RuntimeTryGetBooleanProperty
'     - UI_RuntimeTrySetBooleanPropertyIfNeeded
'     - UI_RuntimeSetScrollBarsKeepingTabs
'
'   Regression seams:
'     - UI_InternalInjectFailureListGrowthFailure
'     - UI_InternalInjectFailureListFirstAllocationFailure
'     - UI_InternalInjectQuietUpdateFault
'
' DESIGN PRINCIPLES
'   - Every Try... entry point returns a Boolean and reports its reason through
'     a ByRef FailMsg rather than raising to the caller.
'   - Reads are attempted before writes so that a property already holding the
'     requested value is never written again.
'   - A failed read never blocks the corresponding write; it only disables the
'     no-op short circuit.
'   - Diagnostics are data, not user interface. Nothing here displays a dialog.
'   - The only mutable module state is the three one-shot regression seams,
'     m_InjectFailureListGrowthFailure,
'     m_InjectFailureListFirstAllocationFailure and m_InjectQuietUpdateFault.
'     Each is consumed by its next use, so the module has no lifecycle of its
'     own.
'
' DIAGNOSTIC CONTRACT
'   Failures are recorded in insertion order as:
'
'       Stage | Detail
'
'   Stage names the managed element or phase that failed ("Ribbon",
'   "StatusBar", "Headings [Book1 :: Book1]", "Unexpected"). Detail carries the
'   host error text or an explicit validation reason. Callers that requested a
'   failure list receive a 1-based String array of those entries.
'
'   An entry whose text cannot be composed degrades to Stage alone, then to
'   "Unknown | diagnostic text unavailable". A truncation marker reads
'   "Diagnostics | failure list could not be grown; ...".
'
' PLATFORM / COMPATIBILITY
'   - No WinAPI declaration, so the module compiles on any VBA host. The
'     package as a whole is Windows only; see M_EXCEL_UI.
'   - Ribbon writes use Application.ExecuteExcel4Macro (Show.TOOLBAR). Reads
'     try CommandBars("Ribbon").Visible first, then Get.ToolBar. Both are
'     best effort and act on the active window.
'
' DIAGNOSTIC DURABILITY
'   The failure accumulator is called FROM error handlers. Anything it can do
'   that raises therefore destroys the very failure it was invoked to record,
'   and turns a documented fail-soft contract into an unexpected error for the
'   whole operation.
'
'   It is consequently structured so that the most important outputs are the
'   ones that cannot fail:
'
'       Succeeded     a Boolean assignment; cannot fail
'       FailureCount  a Long increment; cannot fail
'       FailureList   an allocation; can fail under memory pressure or when the
'                     buffer holds something other than the expected array
'
'   FailureCount is therefore authoritative. FailureList is best effort and can
'   hold fewer entries than the count. When the list cannot be grown, a
'   truncation marker overwrites its last existing entry instead of adding
'   one, so the list never needs to grow to report that growth failed.
'   The marker is written in place through the Variant, without copying the
'   list. Composing the marker text still allocates one short string, so it
'   can fail under the same pressure; the list is then left as it was.
'
'   When the FIRST entry cannot be allocated, no slot exists to hold a marker.
'   Allocating it covers both building the one-entry array and storing that
'   array in the buffer; either step can fail, and both read the same.
'   The list is then left Empty - never a partial array, and never whatever
'   non-array value the buffer held - and the count still advances. A later
'   entry in the same pass can start a new list, which then holds fewer
'   entries than the count and no marker. When list capture was requested and
'   the buffers were cleared on entry, as every public WithResult API does,
'   the outputs therefore read:
'
'       FailureCount = 0, list Empty      no failure was recorded
'       FailureCount > 0, list Empty      the first entry could not be
'                                         allocated
'       FailureCount > entries in list    the list is degraded or truncated
'
'   When list capture was not requested the list is never touched, so an
'   Empty list then says nothing about allocation.
'
' AUTHOR
'   Daniele Penza
'
' VERSION
'   1.3.0
'
' HISTORY
'   2026-12-17 - Added UI_RuntimeSetScrollBarsKeepingTabs: a Scroll Bars
'                write no longer changes the Workbook Tabs (#348).
'   2026-12-17 - The empty-list row says "could not be allocated", as README
'                and the Wiki do, and the text above it says that storing
'                the first array in the buffer is part of allocating it
'                (#318). No behavior change.
'   2026-12-14 - Writes the truncation marker in place through the
'                Variant instead of copying the failure list into a local
'                array and back (#277).
'   2026-12-13 - Added UI_RuntimePublishFailureList, which copies a failure
'                list into the caller's argument without raising (#276).
'   2026-12-13 - Module header reviewed against the v1.1.3 behavior: the
'                truncation marker copies the list, the quiet-scope caveats,
'                logging, degraded entries and platform (#36). No behavior
'                change.
'   2026-11-14 - A failed first failure-list allocation leaves the list Empty
'                instead of a non-array value. Added the
'                UI_InternalInjectFailureListFirstAllocationFailure seam (#38).
'   2026-11-06 - Header and comments aligned with the code (#114).
'   2026-08-29 - The quiet-update scope claims ownership only after a readback
'                confirms suppression. Added the
'                UI_InternalInjectQuietUpdateFault seam.
'   2026-08-19 - Failure accumulation made non-raising, so a diagnostic failure
'                can no longer replace the failure being diagnosed. Fixes
'                #17.
'   2026-08-18 - Reformatted to the project house style. No behavior change.
'
' UPDATED
'   2026-12-17
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE MODULE STATE
'------------------------------------------------------------------------------
    'Regression seam. When True the next failure-list growth reports failure without
    'allocating, so the diagnostic-degradation path can be exercised without a way
    'to exhaust memory on demand.
    Private m_InjectFailureListGrowthFailure    As Boolean

    'Regression seam. When True the next attempt to START a failure list - one made
    'while the buffer holds no array - reports failure without allocating. Growth
    'of an existing list neither fails nor consumes it, so a test can target the
    'first-allocation path exactly.
    Private m_InjectFailureListFirstAllocationFailure   As Boolean

    'Regression seam for the quiet-update scope. The failures it stands in for are
    'host refusals, which cannot be provoked on demand, so the ownership rule they
    'exercise would otherwise be unreachable. Kinds are private on purpose: the
    'seam takes a Long rather than exposing an enumeration, so the project-public
    'surface gains one procedure and no type.
    'Raised only by the seam, to stand in for a host refusal. The number is never
    'seen by a caller: both raises happen inside On Error Resume Next and are
    'consumed by the same procedure.
    Private Const UI_ERR_INJECTED_QUIET_FAULT   As Long = vbObjectError + 5400

    'Quiet-update fault kinds:
    '   0  no fault
    '   1  the entry read fails
    '   2  the write is ineffective - refused or silently ignored, which are
    '      indistinguishable from inside this procedure
    '   3  the readback fails, after a real write has already happened
    Private Const QUIET_FAULT_NONE      As Long = 0
    Private Const QUIET_FAULT_ENTRY     As Long = 1
    Private Const QUIET_FAULT_WRITE     As Long = 2
    Private Const QUIET_FAULT_READBACK  As Long = 3

    Private m_InjectQuietUpdateFault    As Long


Public Sub UI_RuntimeHandleFailure( _
    ByVal ProcName As String, _
    ByVal LogFailures As Boolean, _
    ByRef Succeeded As Boolean, _
    ByRef FailureCount As Long, _
    ByRef FailureList As Variant, _
    ByVal CaptureFailureList As Boolean, _
    ByVal Stage As String, _
    ByVal Detail As String)
'
'------------------------------------------------------------------------------
'                           RECORD AND LOG A FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   Records one best-effort operation failure and optionally logs it.
'
' WHY THIS EXISTS
'   Both the fire-and-forget path and the structured-result path must record a
'   failure identically; only the logging differs. Routing both through one
'   helper keeps the ordered diagnostic contract from drifting between them.
'
' INPUTS
'   ProcName
'     Public caller name used as the log prefix.
'
'   LogFailures
'     True to emit an Immediate Window line; False for result-only use.
'
'   Succeeded
'     ByRef success flag. Set to False by this call.
'
'   FailureCount
'     ByRef running failure count. Incremented by this call.
'
'   FailureList
'     ByRef failure-list buffer. Appended to only when CaptureFailureList.
'
'   CaptureFailureList
'     True when FailureList should be populated.
'
'   Stage
'     Managed element or phase that failed.
'
'   Detail
'     Host error text or explicit validation reason.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Appends the failure to the Boolean / count / list result contract.
'   - Emits one Immediate Window line when logging is requested.
'
' ERROR POLICY
'   - Does not raise, under any circumstances. This is a hard requirement, not
'     a best effort: the procedure is called from error handlers.
'   - Clears the success flag before anything that can fail is attempted.
'
' DEPENDENCIES
'   - UI_RuntimeAddFailure
'   - UI_RuntimeLogFailure
'
' NOTES
'   The procedure name parameter is retained for compatibility with the
'   established internal apply path; the helper is also used by snapshot
'   operations.
'
' CALLED FROM
'   - This module
'   - M_EXCEL_UI
'   - M_EXCEL_UI_SNAPSHOT
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeHandleFailure"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'This procedure runs inside the caller's error handler. Nothing it does may
    'propagate, or the failure being recorded is replaced by the failure to
    'record it.
        On Error GoTo ErrorHandler

    'Mark the operation unsuccessful FIRST. It is the one output that cannot
    'fail, and the one a caller must never be denied.
        Succeeded = False

'------------------------------------------------------------------------------
' RECORD FAILURE
'------------------------------------------------------------------------------
    'Append the failure to the standard result contract
        UI_RuntimeAddFailure _
            Succeeded:=Succeeded, _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            CaptureFailureList:=CaptureFailureList, _
            Stage:=Stage, _
            Detail:=Detail

'------------------------------------------------------------------------------
' LOG FAILURE
'------------------------------------------------------------------------------
    'Emit an Immediate Window line only for the fire-and-forget path
        If LogFailures Then
            UI_RuntimeLogFailure ProcName, Stage, Detail
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Exit before the error-handler block
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'A diagnostic path must never raise into an error handler. The success flag
    'was already cleared above, so the caller still learns that the operation
    'failed even when nothing else could be recorded.
        Resume SafeExit

End Sub

Public Sub UI_RuntimeClearResultBuffer( _
    ByRef FailureCount As Long, _
    ByRef FailureList As Variant, _
    ByVal CaptureFailureList As Boolean)
'
'------------------------------------------------------------------------------
'                             CLEAR RESULT BUFFERS
'------------------------------------------------------------------------------
' PURPOSE
'   Initializes the structured result buffers to a known empty state.
'
' WHY THIS EXISTS
'   Callers may reuse the same FailureCount and FailureList variables across
'   several operations. Clearing deterministically on entry means a later
'   success can never be read as carrying an earlier run's failures.
'
' INPUTS
'   FailureCount
'     ByRef failure count. Reset to zero.
'
'   FailureList
'     ByRef failure-list buffer. Reset to Empty only when CaptureFailureList.
'
'   CaptureFailureList
'     True when FailureList is in use.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Resets the count unconditionally.
'   - Resets the list only when the caller asked for one, leaving an unused
'     Optional argument untouched.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   A cleared list is Empty, not a zero-length array. Empty is the documented
'   result for "no failure was recorded" when list capture was requested.
'
' CALLED FROM
'   - M_EXCEL_UI
'   - M_EXCEL_UI_SNAPSHOT
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CLEAR RESULT BUFFERS
'------------------------------------------------------------------------------
    'Reset the running failure count
        FailureCount = 0

    'Reset the failure list only when the caller requested one
        If CaptureFailureList Then
            FailureList = Empty
        End If

End Sub

Public Sub UI_RuntimePublishFailureList( _
    ByRef Target As Variant, _
    ByRef Source As Variant, _
    ByRef Succeeded As Boolean, _
    ByRef FailureCount As Long)
'
'------------------------------------------------------------------------------
'                           PUBLISH THE FAILURE LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Copies an internal failure list into the caller's FailureList argument
'   without ever raising.
'
' WHY THIS EXISTS
'   The structured-result functions publish their list on the way out, where
'   the error handler would send a failed copy straight back to the same
'   copy. A caller can pass a variable that cannot hold the list: a scalar
'   String or Long cannot receive an array, and a typed String() array cannot
'   receive Empty. Copying here, under its own handler, ends that loop (#276).
'
' INPUTS
'   Target
'     ByRef. The caller's FailureList argument.
'
'   Source
'     ByRef. The internal list: Empty or a 1-based String array. Read only.
'
'   Succeeded
'     ByRef pass-level success flag. Set to False when the copy fails.
'
'   FailureCount
'     ByRef running failure count. Incremented when the copy fails.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Copies Source into Target.
'   - When the copy fails, Target keeps whatever it held, Succeeded becomes
'     False and FailureCount counts one more failure, so the count stays
'     authoritative and the result does not claim a list the caller never
'     received.
'
' ERROR POLICY
'   - Does not raise, under any circumstances: every caller runs it from its
'     exit path, after its own error handler.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   The copy failure adds no entry: the list it would go into is the list
'   that could not be delivered. A FailureList declared As Variant always
'   receives the list.
'
' CALLED FROM
'   - UI_SetExcelUI_WithResult
'   - UI_CaptureExcelUIState_WithResult
'   - UI_ResetExcelUIToSnapshot_WithResult
'
' HISTORY
'   2026-12-13 - Added (#276).
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Keep every failure local; this procedure runs after the caller's handler
        On Error Resume Next

'------------------------------------------------------------------------------
' PUBLISH LIST
'------------------------------------------------------------------------------
    'Copy the internal list into the caller's variable
        Err.Clear
        Target = Source

    'Count a copy the caller's variable could not take
        If Err.Number <> 0 Then
            Err.Clear
            Succeeded = False
            FailureCount = FailureCount + 1
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Leave no error state behind for the caller
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub UI_RuntimeAddFailure( _
    ByRef Succeeded As Boolean, _
    ByRef FailureCount As Long, _
    ByRef FailureList As Variant, _
    ByVal CaptureFailureList As Boolean, _
    ByVal Stage As String, _
    ByVal Detail As String)
'
'------------------------------------------------------------------------------
'                            ADD FAILURE TO RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Appends one failure to the standard Boolean / count / list result contract,
'   without ever raising.
'
' WHY THIS EXISTS
'   The three result outputs must move together, and updating them in one place
'   prevents a caller from seeing a False success flag with a zero count.
'
'   The three are not equally reliable, however, and pretending otherwise was a
'   defect. Clearing a Boolean and incrementing a Long cannot fail. Growing an
'   array can: under memory pressure, or when the buffer holds something other
'   than the expected array. Because this procedure is reached from error
'   handlers, a raise here does not merely lose one diagnostic entry - it
'   replaces the original failure with a failure to record it, and can abort a
'   pass that was designed to continue.
'
'   The order below is therefore deliberate: everything that cannot fail
'   happens before anything that can.
'
' INPUTS
'   Succeeded
'     ByRef success flag. Set to False before any fallible work is attempted.
'
'   FailureCount
'     ByRef running failure count. Incremented unconditionally, because a
'     failure occurred whether or not it could be described.
'
'   FailureList
'     ByRef failure-list buffer. Grown by one entry when captured and when
'     growth succeeds.
'
'   CaptureFailureList
'     True when FailureList should be populated.
'
'   Stage / Detail
'     Components of the ordered "Stage | Detail" diagnostic entry.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Marks the operation unsuccessful.
'   - Increments the failure count.
'   - Composes the entry text defensively, degrading to Stage alone and then to
'     a fixed marker rather than failing.
'   - Attempts to grow the list; on failure marks the list as truncated using a
'     slot that already exists, which needs no allocation.
'   - When the first entry cannot be allocated, leaves the list Empty. No slot
'     exists for a marker, and assigning Empty allocates nothing.
'
' ERROR POLICY
'   - Does not raise, under any circumstances.
'   - Diagnostic degradation is reported in the list rather than hidden.
'
' DEPENDENCIES
'   - UI_RuntimeTryAppendFailureEntry
'   - UI_RuntimeMarkFailureListTruncated
'
' NOTES
'   FailureCount is authoritative and FailureList is best effort. The list can
'   therefore hold fewer entries than the count. A truncation marker is written
'   whenever growth failed with a slot in place. A failed first allocation has
'   no slot, so it shows as a positive count with an Empty list, and an entry
'   recorded after it shows as a count above the number of entries. The buffers
'   are always cleared together by UI_RuntimeClearResultBuffer.
'
' CALLED FROM
'   - UI_RuntimeHandleFailure
'
' HISTORY
'   2026-11-14 - Leaves the list Empty when the first entry cannot be
'                allocated (#38).
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeAddFailure"

    Dim EntryText   As String   'Composed "Stage | Detail" entry

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' UPDATE STATUS
'------------------------------------------------------------------------------
    'Mark the overall operation unsuccessful. This assignment cannot fail and
    'is the single output a caller must never be denied.
        Succeeded = False

    'Advance the ordered failure position. A failure occurred whether or not it
    'can be described below, so the count is incremented unconditionally.
        FailureCount = FailureCount + 1

'------------------------------------------------------------------------------
' COMPOSE ENTRY TEXT
'------------------------------------------------------------------------------
    'Concatenation allocates and can therefore fail on a pathological Detail.
    'Degrade to the stage name, and then to a fixed marker, rather than losing
    'the entry altogether.
        On Error Resume Next

        EntryText = Stage & " | " & Detail

        If Err.Number <> 0 Then
            Err.Clear
            EntryText = Stage
        End If

        If Err.Number <> 0 Or Len(EntryText) = 0 Then
            Err.Clear
            EntryText = "Unknown | diagnostic text unavailable"
        End If

        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' APPEND DIAGNOSTIC ENTRY
'------------------------------------------------------------------------------
    'Grow and write the failure list only when the caller requested one
        If CaptureFailureList Then

        'A list that cannot grow must still say so. Marking an existing
        'slot needs no allocation, which is what makes the report survive
        'the very condition that caused the growth to fail.
            If Not UI_RuntimeTryAppendFailureEntry( _
                FailureList:=FailureList, _
                EntryText:=EntryText) Then

                If IsArray(FailureList) Then

                'Growth failed with slots in place: mark one
                    UI_RuntimeMarkFailureListTruncated _
                        FailureList:=FailureList, _
                        FailureCount:=FailureCount

                Else

                'The first entry could not be allocated, so there is
                'no slot for a marker. Leave the documented Empty
                'state, which allocates nothing, rather than whatever
                'non-array value the buffer held.
                    FailureList = Empty

                End If

            End If

        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Exit before the error-handler block
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'The status outputs were already set above, so the caller still learns that
    'the operation failed even when nothing could be recorded about it.
        Resume SafeExit

End Sub

Private Function UI_RuntimeTryAppendFailureEntry( _
    ByRef FailureList As Variant, _
    ByVal EntryText As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                          APPEND FAILURE LIST ENTRY
'------------------------------------------------------------------------------
' PURPOSE
'   Grows the failure-list buffer by one element and writes one entry into it.
'
' WHY THIS EXISTS
'   Isolating the allocation is what lets the caller treat it as fallible. It
'   also removes an assumption the previous implementation made: that the
'   buffer either was Empty or already held a String array whose bound agreed
'   with FailureCount. Neither is guaranteed. A buffer holding a Variant array,
'   a scalar, or an array whose bound has drifted would previously raise from
'   inside an error handler.
'
'   The new element index is taken from the array itself rather than from the
'   failure count, so the list stays internally consistent even if the count
'   and the buffer have diverged.
'
' INPUTS
'   FailureList
'     ByRef buffer. Replaced with the grown array on success, untouched on
'     failure.
'
'   EntryText
'     Pre-composed ordered entry to write.
'
' RETURNS
'   Boolean
'     True  => the entry was appended and published.
'     False => the buffer could not be grown; it is left as it was.
'
' BEHAVIOR
'   - Starts a new 1-based array when the buffer holds no array: Empty, or a
'     non-array value left in it.
'   - Extends an existing 1-based array by one element otherwise. An array
'     that cannot be copied into a 1-based String array and grown makes the
'     attempt fail rather than raise.
'   - Publishes the grown array only after the write has succeeded.
'
' ERROR POLICY
'   - Does not raise. Any failure is reported as False.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   Two regression seams can force this to report failure without
'   allocating: UI_InternalInjectFailureListGrowthFailure for the next
'   attempt of any kind, and UI_InternalInjectFailureListFirstAllocationFailure
'   for the next attempt that would start a new list.
'
' CALLED FROM
'   - UI_RuntimeAddFailure
'
' HISTORY
'   2026-11-14 - Honours the first-allocation seam (#38).
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeTryAppendFailureEntry"

    Dim Arr()       As String   'Working failure-list buffer
    Dim NewIndex    As Long     'Index the entry is written to

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the entry has been published
        UI_RuntimeTryAppendFailureEntry = False

'------------------------------------------------------------------------------
' CONSUME REGRESSION SEAM
'------------------------------------------------------------------------------
    'When armed, report failure without allocating. The seam is one-shot, so a
    'test that forgets to disarm it cannot suppress diagnostics indefinitely.
        If m_InjectFailureListGrowthFailure Then
            m_InjectFailureListGrowthFailure = False
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' CONSUME FIRST-ALLOCATION SEAM
'------------------------------------------------------------------------------
    'When armed, fail only an attempt that would start a new list, again
    'without allocating. Growing an existing list leaves the seam armed.
        If m_InjectFailureListFirstAllocationFailure Then
            If Not IsArray(FailureList) Then
                m_InjectFailureListFirstAllocationFailure = False
                GoTo SafeExit
            End If
        End If

'------------------------------------------------------------------------------
' GROW BUFFER
'------------------------------------------------------------------------------
    'Start a fresh array whenever the buffer holds nothing usable. Treating an
    'unusable buffer as empty is deliberate: losing earlier entries is bad, but
    'raising from inside an error handler is worse.
        If Not IsArray(FailureList) Then
            ReDim Arr(1 To 1)
            NewIndex = 1
        Else
            Arr = FailureList
            NewIndex = UBound(Arr) + 1
            ReDim Preserve Arr(1 To NewIndex)
        End If

'------------------------------------------------------------------------------
' WRITE ENTRY
'------------------------------------------------------------------------------
    'Write the ordered entry, then publish the grown array to the caller
        Arr(NewIndex) = EntryText

        FailureList = Arr

        UI_RuntimeTryAppendFailureEntry = True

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
    'Leave the caller's buffer exactly as it was found
        UI_RuntimeTryAppendFailureEntry = False

End Function

Private Sub UI_RuntimeMarkFailureListTruncated( _
    ByRef FailureList As Variant, _
    ByVal FailureCount As Long)
'
'------------------------------------------------------------------------------
'                         MARK FAILURE LIST TRUNCATED
'------------------------------------------------------------------------------
' PURPOSE
'   Records, inside the failure list itself, that the list could not be grown
'   and no longer describes every counted failure.
'
' WHY THIS EXISTS
'   A list that silently stops growing is worse than a short one, because a
'   caller comparing FailureCount with the number of entries has no way to tell
'   a truncated list from a bug in the count.
'
'   The marker is written into a slot that ALREADY EXISTS. That is the whole
'   point: the report has to survive the condition that caused the growth to
'   fail, so it must not copy or grow the list. Overwriting the final entry
'   costs one diagnostic and buys the knowledge that diagnostics were lost,
'   which is the better trade.
'
' INPUTS
'   FailureList
'     ByRef buffer to mark. Left untouched when it holds no usable slot.
'
'   FailureCount
'     Authoritative failure count, reported in the marker text.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Overwrites the last existing element with the truncation marker,
'     indexing the caller's Variant directly so that the list is not copied.
'   - Does nothing when the buffer holds no array to write into, or an array
'     whose upper bound is below 1.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   The marker text is a literal joined to one CStr call. If even that cannot
'   be composed the procedure leaves the list alone rather than raising, and
'   FailureCount remains the caller's signal that failures occurred.
'
'   Until 2026-12-14 the procedure copied the list into a local String array
'   and back, two full allocations under the memory pressure that had just
'   stopped the list from growing (#277).
'
' CALLED FROM
'   - UI_RuntimeAddFailure
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeMarkFailureListTruncated"

    Dim LastIndex   As Long 'Upper bound of the caller's failure list

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' VALIDATE BUFFER
'------------------------------------------------------------------------------
    'Without an existing slot there is nowhere to write without allocating,
    'which is precisely what must be avoided here
        If Not IsArray(FailureList) Then
            GoTo SafeExit
        End If

    'Read the bound from the Variant itself; an unallocated array raises here
    'and leaves through the error handler
        LastIndex = UBound(FailureList)

        If LastIndex < 1 Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' WRITE MARKER
'------------------------------------------------------------------------------
    'Overwrite the final entry in place through the Variant; the list is
    'neither copied nor grown
        FailureList(LastIndex) = _
            "Diagnostics | failure list could not be grown; " & _
            CStr(FailureCount) & " failures were counted and fewer are listed"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Exit before the error-handler block
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Leave the caller's buffer exactly as it was found
        Resume SafeExit

End Sub

Public Sub UI_InternalInjectFailureListGrowthFailure( _
    ByVal FailNextGrowth As Boolean)
'
'------------------------------------------------------------------------------
'                            ARM LIST GROWTH FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Arms or disarms a one-shot failure of the next failure-list growth.
'
' WHY THIS EXISTS
'   The degradation path exists for conditions that cannot be produced on
'   demand - exhausted memory, or a buffer corrupted by something outside this
'   component. Without a seam the path could be reasoned about but never
'   executed, which is indistinguishable from not having written it.
'
' INPUTS
'   FailNextGrowth
'     True arms the seam; False disarms it.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - The armed state is consumed by the next growth attempt and is not
'     re-armed, so a test cannot leave the component silently unable to record
'     diagnostics.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   - Public only for same-project regression access. Option Private Module
'     prevents exposure to external VBA projects.
'   - Production code must never call it.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_RUNTIME
'
' UPDATED
'   2026-08-19
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET SEAM
'------------------------------------------------------------------------------
    'Record the armed state for the next growth attempt to consume
        m_InjectFailureListGrowthFailure = FailNextGrowth

End Sub

Public Sub UI_InternalInjectFailureListFirstAllocationFailure( _
    ByVal FailNextFirstAllocation As Boolean)
'
'------------------------------------------------------------------------------
'                          ARM FIRST ALLOCATION FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Arms or disarms a one-shot failure of the next attempt to start a failure
'   list, that is, to allocate its first entry.
'
' WHY THIS EXISTS
'   A failed first allocation is the one degradation that cannot be reported
'   inside the list, because no slot exists to hold a marker. Its outcome - a
'   counted failure with an Empty list - is part of the documented result
'   contract, and memory cannot be exhausted on demand, so without a seam that
'   contract could not be tested.
'
'   The growth seam fails whichever append comes next. This one fails only an
'   append that would start a new list, so a test can drive a public WithResult
'   call, whose buffers are cleared on entry, and know which entry fails.
'
' INPUTS
'   FailNextFirstAllocation
'     True arms the seam; False disarms it.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - The armed state is consumed by the next append made while the buffer
'     holds no array, and is not re-armed.
'   - An append that grows an existing list neither fails nor consumes it.
'   - While disarmed it has no effect.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   - Public only for same-project regression access. Option Private Module
'     prevents exposure to external VBA projects.
'   - Production code must never call it.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_RUNTIME
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET SEAM
'------------------------------------------------------------------------------
    'Record the armed state for the next first allocation to consume
        m_InjectFailureListFirstAllocationFailure = FailNextFirstAllocation

End Sub

Public Sub UI_InternalInjectQuietUpdateFault( _
    ByVal FaultKind As Long)
'
'------------------------------------------------------------------------------
'                            ARM QUIET UPDATE FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Arms a one-shot fault for the next quiet-update scope entry.
'
' WHY THIS EXISTS
'   UI_RuntimeBeginQuietUpdate claims ownership only of a suppression it has
'   confirmed. The paths that refuse ownership are host refusals - an
'   unreadable entry state, a write the host declines or ignores, an unreadable
'   readback - and none can be provoked on demand. Without a seam the rule is
'   untestable, and an untested ownership rule is the defect this replaced.
'
' INPUTS
'   FaultKind
'     0  no fault
'     1  the entry read fails
'     2  the write is ineffective, covering both a refused write and one the
'        host silently ignores; the two are indistinguishable from inside the
'        scope and are deliberately not separated
'     3  the readback fails, after a real write has already happened
'
'     Values are plain Longs rather than an enumeration so that this seam adds
'     one procedure to the project-public surface and no type. The mapping is
'     mirrored by private constants in this module and in the regression
'     module; neither is exported.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Records the fault for the next scope entry to consume.
'   - The armed value is consumed whether or not it fires, so a test that
'     forgets to disarm cannot fault every later scope in the session.
'   - An unrecognised value is stored and behaves as no fault.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   - Public only for same-project regression access. Option Private Module
'     prevents exposure to external VBA projects, so this is project-public
'     surface and not part of the supported facade.
'   - Production code must never call it.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_RUNTIME
'
' UPDATED
'   2026-08-29
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET SEAM
'------------------------------------------------------------------------------
    'Record the armed state for the next scope entry to consume
        m_InjectQuietUpdateFault = FaultKind

End Sub

Public Sub UI_RuntimeBeginQuietUpdate( _
    ByRef OldScreenUpdating As Boolean, _
    ByRef QuietModeChanged As Boolean)
'
'------------------------------------------------------------------------------
'                           BEGIN QUIET UPDATE SCOPE
'------------------------------------------------------------------------------
' PURPOSE
'   Enters a best-effort Application.ScreenUpdating suppression scope, claiming
'   ownership only of a suppression it has confirmed.
'
' WHY THIS EXISTS
'   Applying several UI elements in sequence causes visible flicker. Suppressing
'   redraw for the duration of the pass removes most of it. Suppression must be
'   proved rather than assumed, because the matching End writes a value back on
'   the strength of the ownership flag, and a caller who had already disabled
'   redraw would not expect this module to re-enable it.
'
'   The flag previously recorded an attempt. Under On Error Resume Next a write
'   the host refused or ignored left no trace, so the scope claimed a
'   transition it had never made and End restored over state it did not own.
'
' INPUTS
'   OldScreenUpdating
'     ByRef. Receives the ScreenUpdating value observed on entry. Set to True
'     before the read, so a failed read leaves a defined value rather than
'     whatever the caller happened to pass in. It is not used for restoration
'     in that case, because ownership is not claimed either.
'
'   QuietModeChanged
'     ByRef. True only when a readback confirmed suppression that this scope
'     caused.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   entry read fails                 no ownership, Changed False
'   entry already False              no write, no ownership, Changed False
'   write attempted, readback False  ownership confirmed, Changed True
'   write attempted, readback True   no ownership, Changed False
'   readback fails                   no ownership, Changed False
'
' ERROR POLICY
'   - Suppresses errors locally and never raises.
'   - Every failure leaves QuietModeChanged False.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   ScreenUpdating suppression cannot fully eliminate Ribbon or non-client
'   frame repaint; those surfaces are redrawn by the host.
'
'   A write that fails and a write the host silently ignores are the same
'   observation from here: the readback still reports True. They are not
'   distinguished, and the seam models them as one fault kind.
'
'   A failed readback is not a quiet outcome. The write has already happened,
'   so redraw may well be suppressed - but that cannot be proved from here, so
'   ownership is refused and the matching End restores nothing. The host can
'   therefore be left suppressed with nothing owning it.
'
'   No rollback is attempted even so. A rollback would be a second write this
'   scope could not verify either, which is the behavior being removed.
'   Detecting a leftover of this kind at the end of a run belongs to
'   certification.
'
' CALLED FROM
'   - M_EXCEL_UI
'   - M_EXCEL_UI_SNAPSHOT
'
' UPDATED
'   2026-08-29
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeBeginQuietUpdate"

    Dim EntryValue  As Boolean  'ScreenUpdating seen on entry
    Dim ReadNumber  As Long     'Error from the entry read
    Dim BackValue   As Boolean  'ScreenUpdating seen after write
    Dim BackNumber  As Long     'Error from the readback
    Dim Fault       As Long     'Armed regression fault, if any

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Deterministic before anything can fail. A ByRef output left untouched
    'carries the caller's incoming value, which is not an observation.
        OldScreenUpdating = True
        QuietModeChanged = False

    'One-shot: consumed here whether or not it fires, so a test that forgets to
    'disarm cannot fault every later scope in the session
        Fault = m_InjectQuietUpdateFault
        m_InjectQuietUpdateFault = QUIET_FAULT_NONE

'------------------------------------------------------------------------------
' READ ENTRY STATE
'------------------------------------------------------------------------------
    'Never let a host refusal escape this scope
        On Error Resume Next

        Err.Clear

        If Fault = QUIET_FAULT_ENTRY Then
            Err.Raise UI_ERR_INJECTED_QUIET_FAULT
        Else
            EntryValue = Application.ScreenUpdating
        End If

        ReadNumber = Err.Number
        Err.Clear

        On Error GoTo 0

    'An unreadable entry state cannot be restored to, so nothing is owned
        If ReadNumber <> 0 Then
            Exit Sub
        End If

        OldScreenUpdating = EntryValue

'------------------------------------------------------------------------------
' SUPPRESS REDRAW
'------------------------------------------------------------------------------
    'Already suppressed by someone else. Writing would change nothing and
    'claiming it would make End restore over a caller's setting.
        If Not EntryValue Then
            Exit Sub
        End If

        On Error Resume Next

        Err.Clear

        If Fault <> QUIET_FAULT_WRITE Then
            Application.ScreenUpdating = False
        End If

        Err.Clear

'------------------------------------------------------------------------------
' CONFIRM OWNERSHIP
'------------------------------------------------------------------------------
    'The write is not evidence. Only the readback is.
        If Fault = QUIET_FAULT_READBACK Then
            Err.Raise UI_ERR_INJECTED_QUIET_FAULT
        Else
            BackValue = Application.ScreenUpdating
        End If

        BackNumber = Err.Number
        Err.Clear

        On Error GoTo 0

        If BackNumber <> 0 Then
            Exit Sub
        End If

        If BackValue Then
            Exit Sub
        End If

        QuietModeChanged = True

End Sub

Public Sub UI_RuntimeEndQuietUpdate( _
    ByVal OldScreenUpdating As Boolean, _
    ByVal QuietModeChanged As Boolean)
'
'------------------------------------------------------------------------------
'                            END QUIET UPDATE SCOPE
'------------------------------------------------------------------------------
' PURPOSE
'   Restores Application.ScreenUpdating when this module changed it.
'
' WHY THIS EXISTS
'   Restoring unconditionally would re-enable redraw for a caller that had
'   deliberately disabled it before calling in. Only the change this module
'   made is undone.
'
' INPUTS
'   OldScreenUpdating
'     Value captured by UI_RuntimeBeginQuietUpdate.
'
'   QuietModeChanged
'     True only when this module actually suppressed redraw.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Restores the captured value only when this module changed it.
'   - Is safe to call on paths where Begin was never reached, because
'     QuietModeChanged is then False.
'
' ERROR POLICY
'   - Suppresses errors locally.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   Errors are suppressed for the whole body, so a restore the host refuses
'   is silent and nothing is reported to the caller.
'
' CALLED FROM
'   - M_EXCEL_UI
'   - M_EXCEL_UI_SNAPSHOT
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Never let a host refusal escape this scope
        On Error Resume Next

'------------------------------------------------------------------------------
' EXIT QUIET SCOPE
'------------------------------------------------------------------------------
    'Undo only the change this module made
        If QuietModeChanged Then
            Application.ScreenUpdating = OldScreenUpdating
        End If

End Sub

Public Function UI_RuntimeTrySetRibbonVisibleIfNeeded( _
    ByVal IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                       SET RIBBON VISIBILITY IF CHANGED
'------------------------------------------------------------------------------
' PURPOSE
'   Sets Ribbon visibility only when the current state differs from the request.
'
' WHY THIS EXISTS
'   Showing or hiding the Ribbon forces a full repaint of the command surface.
'   Skipping the write when the Ribbon already holds the requested state removes
'   that flicker entirely for the common no-op case.
'
' INPUTS
'   IsVisible
'     Requested Ribbon visibility.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => already correct, or successfully updated.
'     False => the write was attempted and failed.
'
' BEHAVIOR
'   - Attempts a read and short-circuits when the state already matches.
'   - Falls through to the write when the state differs OR cannot be read.
'   - Clears any read diagnostic before writing, so a successful write never
'     leaves a stale message behind.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_RuntimeTryGetRibbonVisible
'   - UI_RuntimeTrySetRibbonVisible
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   A failed read is not itself a failure of this routine. It only disables the
'   no-op short circuit, and the write is still attempted.
'
' CALLED FROM
'   - M_EXCEL_UI
'   - M_EXCEL_UI_SNAPSHOT
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeTrySetRibbonVisibleIfNeeded"

    Dim CurrentVisible  As Boolean  'Ribbon state observed on entry

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the operation completes
        UI_RuntimeTrySetRibbonVisibleIfNeeded = False

    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' SHORT-CIRCUIT
'------------------------------------------------------------------------------
    'Skip the write when the Ribbon can be read and already matches
        If UI_RuntimeTryGetRibbonVisible(CurrentVisible, FailMsg) Then
            If CurrentVisible = IsVisible Then
                UI_RuntimeTrySetRibbonVisibleIfNeeded = True
                GoTo SafeExit
            End If
        End If

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
    'Discard any read diagnostic; the write result is what matters now
        FailMsg = vbNullString

    'Apply the requested Ribbon state
        UI_RuntimeTrySetRibbonVisibleIfNeeded = _
            UI_RuntimeTrySetRibbonVisible(IsVisible, FailMsg)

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
    'Report the unexpected runtime error as the failure reason
        FailMsg = UI_RuntimeBuildErrorText

End Function

Public Function UI_RuntimeTrySetBooleanPropertyIfNeeded( _
    ByVal Target As Object, _
    ByVal PropertyName As String, _
    ByVal NewValue As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                       SET BOOLEAN PROPERTY IF CHANGED
'------------------------------------------------------------------------------
' PURPOSE
'   Sets a Boolean object-model property only when its value differs from the
'   requested value.
'
' WHY THIS EXISTS
'   This is the single write path for every managed Application-level and
'   Window-level property. Late binding through CallByName keeps one
'   implementation for all of them instead of one branch per property name, and
'   the read-before-write step gives every managed element the same no-op
'   suppression behavior.
'
' INPUTS
'   Target
'     Application or Window object carrying the property.
'
'   PropertyName
'     Name of the Boolean property, for example "DisplayHeadings".
'
'   NewValue
'     Requested value.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => already correct, or successfully updated.
'     False => the write was attempted and failed.
'
' BEHAVIOR
'   - Attempts a read and short-circuits when the value already matches.
'   - Falls through to the write when the value differs OR cannot be read.
'   - Clears any read diagnostic before writing.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_RuntimeTryGetBooleanProperty
'   - UI_RuntimeTrySetBooleanProperty
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   A failed read is discarded before the write, so FailMsg describes the
'   write only. A write is never skipped because the read failed.
'
' CALLED FROM
'   - This module
'   - M_EXCEL_UI
'   - M_EXCEL_UI_SNAPSHOT
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeTrySetBooleanPropertyIfNeeded"

    Dim CurrentValue    As Boolean  'Property value observed on entry

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the operation completes
        UI_RuntimeTrySetBooleanPropertyIfNeeded = False

    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' SHORT-CIRCUIT
'------------------------------------------------------------------------------
    'Skip the write when the property can be read and already matches
        If UI_RuntimeTryGetBooleanProperty( _
            Target, PropertyName, CurrentValue, FailMsg) Then

            If CurrentValue = NewValue Then
                UI_RuntimeTrySetBooleanPropertyIfNeeded = True
                GoTo SafeExit
            End If
        End If

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
    'Discard any read diagnostic; the write result is what matters now
        FailMsg = vbNullString

    'Apply the requested property value
        UI_RuntimeTrySetBooleanPropertyIfNeeded = _
            UI_RuntimeTrySetBooleanProperty(Target, PropertyName, NewValue, FailMsg)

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
    'Report the unexpected runtime error as the failure reason
        FailMsg = UI_RuntimeBuildErrorText

End Function

Public Sub UI_RuntimeSetScrollBarsKeepingTabs( _
    ByVal ProcName As String, _
    ByVal ShowScrollBars As Boolean, _
    ByVal LogFailures As Boolean, _
    ByRef Succeeded As Boolean, _
    ByRef FailureCount As Long, _
    ByRef FailureList As Variant, _
    ByVal CaptureFailureList As Boolean)
'
'------------------------------------------------------------------------------
'            SET THE SCROLL BARS AND KEEP EACH WINDOW'S SHEET TABS
'------------------------------------------------------------------------------
' PURPOSE
'   Writes Application.DisplayScrollBars and then writes back the
'   DisplayWorkbookTabs value each window had before that write.
'
' WHY THIS EXISTS
'   Excel also changes DisplayWorkbookTabs when DisplayScrollBars changes:
'   showing the Scroll Bars showed the sheet tabs, and hiding them hid the
'   tabs. A caller who changes the Scroll Bars and leaves the Workbook Tabs
'   unchanged must find the tabs as they were (#348).
'
' INPUTS
'   ProcName
'     Public caller name used for diagnostics.
'
'   ShowScrollBars
'     Requested Application.DisplayScrollBars value.
'
'   LogFailures
'     True to emit Immediate Window diagnostics.
'
'   Succeeded / FailureCount / FailureList / CaptureFailureList
'     The caller's result contract, passed to UI_RuntimeHandleFailure.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads DisplayWorkbookTabs of every window in Application.Windows.
'   - Writes DisplayScrollBars only when it differs from ShowScrollBars.
'   - Writes back DisplayWorkbookTabs of each window whose value it read and
'     whose value is now different; a window it could not read is left alone.
'
' ERROR POLICY
'   - Does not raise.
'   - Records a failed Scroll Bars write as "ScrollBars" and a failed write
'     back as "WorkbookTabs [<window>]", and goes on with the other windows.
'   - An unexpected error is recorded as "ScrollBars".
'
' DEPENDENCIES
'   - UI_RuntimeTryGetBooleanProperty
'   - UI_RuntimeTrySetBooleanPropertyIfNeeded
'   - UI_RuntimeHandleFailure
'   - UI_RuntimeBuildWindowLabel
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   The callers write the requested Workbook Tabs after the application-level
'   elements, so a request that sets both still gets the requested tabs.
'
' CALLED FROM
'   - M_EXCEL_UI
'   - M_EXCEL_UI_SNAPSHOT
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeSetScrollBarsKeepingTabs"

    Dim WindowCount     As Long     'Windows open before the write
    Dim TabWindows()    As Object   'Those windows
    Dim TabValues()     As Boolean  'Their Workbook Tabs before the write
    Dim TabKnown()      As Boolean  'The value above could be read
    Dim WindowIndex     As Long     'Window being read or written
    Dim Msg             As String   'Per-step failure reason

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RECORD THE WORKBOOK TABS
'------------------------------------------------------------------------------
    'Read the sheet-tab state of every window before Excel can change it
        WindowCount = Application.Windows.Count

        If WindowCount > 0 Then
            ReDim TabWindows(1 To WindowCount)
            ReDim TabValues(1 To WindowCount)
            ReDim TabKnown(1 To WindowCount)

            For WindowIndex = 1 To WindowCount
                Set TabWindows(WindowIndex) = Application.Windows(WindowIndex)
                TabKnown(WindowIndex) = UI_RuntimeTryGetBooleanProperty( _
                    TabWindows(WindowIndex), "DisplayWorkbookTabs", _
                    TabValues(WindowIndex), Msg)
            Next WindowIndex
        End If

'------------------------------------------------------------------------------
' WRITE THE SCROLL BARS
'------------------------------------------------------------------------------
    'Write the requested value; a value already correct is not written
        If Not UI_RuntimeTrySetBooleanPropertyIfNeeded( _
            Application, "DisplayScrollBars", ShowScrollBars, Msg) Then

            UI_RuntimeHandleFailure _
                ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                CaptureFailureList, "ScrollBars", Msg
        End If

'------------------------------------------------------------------------------
' WRITE BACK THE WORKBOOK TABS
'------------------------------------------------------------------------------
    'Write back each recorded value that Excel changed
        For WindowIndex = 1 To WindowCount
            If TabKnown(WindowIndex) Then
                If Not UI_RuntimeTrySetBooleanPropertyIfNeeded( _
                    TabWindows(WindowIndex), "DisplayWorkbookTabs", _
                    TabValues(WindowIndex), Msg) Then

                    UI_RuntimeHandleFailure _
                        ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
                        CaptureFailureList, _
                        "WorkbookTabs [" & UI_RuntimeBuildWindowLabel(TabWindows(WindowIndex)) & "]", _
                        Msg
                End If
            End If
        Next WindowIndex

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Exit before the error-handler block
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error text before any other call
        Msg = UI_RuntimeBuildErrorText

    'Record it against the Scroll Bars and stop
        UI_RuntimeHandleFailure _
            ProcName, LogFailures, Succeeded, FailureCount, FailureList, _
            CaptureFailureList, "ScrollBars", Msg
        Resume SafeExit

End Sub

Public Function UI_RuntimeTryGetRibbonVisible( _
    ByRef IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                            READ RIBBON VISIBILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the current Ribbon visibility, preferring the CommandBars object model
'   and falling back to a legacy Excel 4 macro query.
'
' WHY THIS EXISTS
'   Excel exposes no first-class Ribbon visibility property. CommandBars("Ribbon")
'   works in most desktop builds; where it does not, the legacy Get.ToolBar query
'   usually still answers. Trying both gives no-op suppression the best chance of
'   working without ever failing the surrounding operation.
'
' INPUTS
'   IsVisible
'     ByRef. Receives the observed Ribbon visibility.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the state was read by one of the two mechanisms.
'     False => neither mechanism answered; IsVisible is not meaningful.
'
' BEHAVIOR
'   - Tries the CommandBars read first.
'   - Falls back to Get.ToolBar(7, "Ribbon") when that read raises.
'   - Reports the fallback error text when both mechanisms fail.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   Ribbon reads are explicitly best effort. A False return is not an error in
'   the surrounding operation; it only means no-op suppression is unavailable.
'
' CALLED FROM
'   - UI_RuntimeTrySetRibbonVisibleIfNeeded
'   - M_EXCEL_UI_SNAPSHOT
'   - M_EXCEL_UI_ADDIN
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeTryGetRibbonVisible"

    Dim V   As Variant  'Raw Excel 4 macro result

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until one mechanism answers
        UI_RuntimeTryGetRibbonVisible = False

    'Initialize the output and the failure message buffer
        IsVisible = False
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' TRY COMMANDBARS
'------------------------------------------------------------------------------
    'Probe the object model without letting a missing CommandBar raise
        On Error Resume Next
        IsVisible = Application.CommandBars("Ribbon").Visible

    'Accept the object-model answer when the probe did not raise
        If Err.Number = 0 Then
            On Error GoTo ErrorHandler
            UI_RuntimeTryGetRibbonVisible = True
            GoTo SafeExit
        End If

    'Discard the probe error and continue to the fallback
        Err.Clear
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' TRY EXCEL 4 FALLBACK
'------------------------------------------------------------------------------
    'Probe the legacy toolbar query without letting a disabled host raise
        On Error Resume Next
        V = Application.ExecuteExcel4Macro("Get.ToolBar(7,""Ribbon"")")

    'Accept the legacy answer when the probe did not raise
        If Err.Number = 0 Then
            On Error GoTo ErrorHandler
            IsVisible = CBool(V)
            UI_RuntimeTryGetRibbonVisible = True
            GoTo SafeExit
        End If

    'Both mechanisms failed; report the fallback reason
        FailMsg = CStr(Err.Number) & ": " & Err.Description
        Err.Clear
        On Error GoTo ErrorHandler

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
    'Report the unexpected runtime error as the failure reason
        FailMsg = UI_RuntimeBuildErrorText

End Function

Public Function UI_RuntimeTryGetBooleanProperty( _
    ByVal Target As Object, _
    ByVal PropertyName As String, _
    ByRef ValueOut As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                            READ BOOLEAN PROPERTY
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a Boolean object-model property through CallByName.
'
' WHY THIS EXISTS
'   One late-bound read serves every managed Application-level and Window-level
'   property. It is also the liveness probe used by the snapshot engine to test
'   whether a retained Window object is still usable, because a dead COM wrapper
'   raises here rather than returning a value.
'
' INPUTS
'   Target
'     Application or Window object carrying the property.
'
'   PropertyName
'     Name of the Boolean property.
'
'   ValueOut
'     ByRef. Receives the observed value. False when the read fails.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the read succeeded and ValueOut is meaningful.
'     False => the read failed and ValueOut is not meaningful.
'
' BEHAVIOR
'   - Rejects a Nothing target and an empty property name explicitly, so those
'     two cases produce a readable reason rather than a raw COM error.
'   - Reads through CallByName and coerces the result to Boolean.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   The CallByName result is coerced with CBool. A value that cannot be
'   converted raises, and is reported as a failure with ValueOut False.
'
' CALLED FROM
'   - UI_RuntimeTrySetBooleanPropertyIfNeeded
'   - UI_RuntimeSetScrollBarsKeepingTabs
'   - M_EXCEL_UI_SNAPSHOT
'   - M_EXCEL_UI_ADDIN
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeTryGetBooleanProperty"

    Dim V   As Variant  'Raw CallByName result

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the read completes
        UI_RuntimeTryGetBooleanProperty = False

    'Initialize the output and the failure message buffer
        ValueOut = False
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate the target object
        If Target Is Nothing Then
            FailMsg = "target object is Nothing"
            GoTo SafeExit
        End If

    'Validate the property name
        If Len(PropertyName) = 0 Then
            FailMsg = "property name is empty"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' READ PROPERTY
'------------------------------------------------------------------------------
    'Read the property through late binding
        V = CallByName(Target, PropertyName, VbGet)

    'Coerce and publish the observed value
        ValueOut = CBool(V)
        UI_RuntimeTryGetBooleanProperty = True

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
    'Report the unexpected runtime error as the failure reason
        FailMsg = UI_RuntimeBuildErrorText

End Function

Private Function UI_RuntimeTrySetRibbonVisible( _
    ByVal IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                           WRITE RIBBON VISIBILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Shows or hides the Ribbon using legacy Excel 4 macro execution.
'
' WHY THIS EXISTS
'   Excel exposes no supported object-model call that hides the Ribbon outright.
'   Show.TOOLBAR remains the only mechanism available from VBA without a COM
'   add-in, which is why Ribbon control is documented as best effort.
'
' INPUTS
'   IsVisible
'     Requested Ribbon visibility.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the macro executed.
'     False => the host refused or the macro raised.
'
' BEHAVIOR
'   - Builds the Show.TOOLBAR command text for the requested state.
'   - Executes it through Application.ExecuteExcel4Macro.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   True means ExecuteExcel4Macro returned without raising. The Ribbon is not
'   read back here, so a write the host silently ignores is not detected.
'
' CALLED FROM
'   - UI_RuntimeTrySetRibbonVisibleIfNeeded
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeTrySetRibbonVisible"

    Dim MacroText   As String   'Excel 4 command to execute

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the macro executes
        UI_RuntimeTrySetRibbonVisible = False

    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
    'Build the command text for the requested state
        If IsVisible Then
            MacroText = "Show.TOOLBAR(""Ribbon"",True)"
        Else
            MacroText = "Show.TOOLBAR(""Ribbon"",False)"
        End If

    'Execute the legacy command
        Application.ExecuteExcel4Macro MacroText

    'Report success
        UI_RuntimeTrySetRibbonVisible = True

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
    'Report the unexpected runtime error as the failure reason
        FailMsg = UI_RuntimeBuildErrorText

End Function

Private Function UI_RuntimeTrySetBooleanProperty( _
    ByVal Target As Object, _
    ByVal PropertyName As String, _
    ByVal NewValue As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                            WRITE BOOLEAN PROPERTY
'------------------------------------------------------------------------------
' PURPOSE
'   Writes a Boolean object-model property through CallByName.
'
' WHY THIS EXISTS
'   One late-bound write serves every managed Application-level and
'   Window-level property, so a new managed element needs no new write branch.
'
' INPUTS
'   Target
'     Application or Window object carrying the property.
'
'   PropertyName
'     Name of the Boolean property.
'
'   NewValue
'     Value to write.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the write succeeded.
'     False => the host refused the write.
'
' BEHAVIOR
'   - Rejects a Nothing target and an empty property name explicitly.
'   - Writes through CallByName.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_RuntimeBuildErrorText
'
' NOTES
'   True means CallByName returned without raising. The property is not read
'   back, so a write the host silently ignores is not detected.
'
' CALLED FROM
'   - UI_RuntimeTrySetBooleanPropertyIfNeeded
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeTrySetBooleanProperty"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the write completes
        UI_RuntimeTrySetBooleanProperty = False

    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate the target object
        If Target Is Nothing Then
            FailMsg = "target object is Nothing"
            GoTo SafeExit
        End If

    'Validate the property name
        If Len(PropertyName) = 0 Then
            FailMsg = "property name is empty"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
    'Write the property through late binding
        CallByName Target, PropertyName, VbLet, NewValue

    'Report success
        UI_RuntimeTrySetBooleanProperty = True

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
    'Report the unexpected runtime error as the failure reason
        FailMsg = UI_RuntimeBuildErrorText

End Function

Public Function UI_RuntimeBuildErrorText() _
    As String
'
'------------------------------------------------------------------------------
'                               BUILD ERROR TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Builds a consistent diagnostic string from the active Err object.
'
' WHY THIS EXISTS
'   Every error handler in the package reports through the same Detail format,
'   so a failure list is readable without knowing which module produced it.
'
' INPUTS
'   None
'
' RETURNS
'   String
'     Best-effort error number, description, source and Erl text.
'
' BEHAVIOR
'   - Always emits number and description.
'   - Appends Source and Line only when they carry information.
'
' ERROR POLICY
'   - Suppresses formatting errors locally.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   Erl returns zero unless the procedure carries line numbers, so the Line
'   fragment is omitted for the unnumbered source used throughout this project.
'
' CALLED FROM
'   - This module
'   - M_EXCEL_UI
'   - M_EXCEL_UI_SNAPSHOT
'   - M_EXCEL_UI_ADDIN
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeBuildErrorText"

    Dim ErrNumber       As Long     'Err.Number captured on entry
    Dim ErrDescription  As String   'Err.Description captured on entry
    Dim ErrSource       As String   'Err.Source captured on entry
    Dim ErrLine         As Long     'Erl captured on entry

'------------------------------------------------------------------------------
' CAPTURE ERR STATE
'------------------------------------------------------------------------------
    'Read the Err object BEFORE any On Error statement. Any form of On Error
    'resets Err, so protecting this routine first would blank the very values
    'it exists to report and every diagnostic would read "0: ".
        ErrNumber = Err.Number
        ErrDescription = Err.Description
        ErrSource = Err.Source
        ErrLine = Erl

'------------------------------------------------------------------------------
' BUILD DIAGNOSTIC TEXT
'------------------------------------------------------------------------------
    'Never let diagnostic formatting raise inside an error handler
        On Error Resume Next

    'Compose number, description, and the optional source and line fragments
        UI_RuntimeBuildErrorText = _
            CStr(ErrNumber) & ": " & ErrDescription & _
            IIf(Len(ErrSource) > 0, _
                " | Source: " & ErrSource, _
                vbNullString) & _
            IIf(ErrLine <> 0, _
                " | Line: " & CStr(ErrLine), _
                vbNullString)

End Function

Public Function UI_RuntimeBuildWindowLabel( _
    ByVal TargetWindow As Object) _
    As String
'
'------------------------------------------------------------------------------
'                              BUILD WINDOW LABEL
'------------------------------------------------------------------------------
' PURPOSE
'   Builds a stable best-effort diagnostic label for one Excel Window.
'
' WHY THIS EXISTS
'   Failure entries must name the window they refer to, and both the apply path
'   and the snapshot path need that label. Building it here means the two agree
'   on the format, and means neither has to read Window.Caption while composing
'   a failure message: that read can itself raise on a window that is closing
'   or otherwise unusable, turning one property failure into an unexpected
'   error for the whole pass.
'
' INPUTS
'   TargetWindow
'     Window to describe. May be Nothing or unusable.
'
' RETURNS
'   String
'     A diagnostic label. Never used for identity matching.
'
' BEHAVIOR
'   - Prefers "Workbook :: Caption".
'   - Falls back to whichever of the two is readable.
'   - Falls back to a generic label when Excel exposes neither.
'
' ERROR POLICY
'   - Does not raise. A label is always produced.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   Every read runs with errors suppressed. An unreadable workbook name or
'   caption is left empty and the label falls back to the other field, then
'   to the fixed text "Excel window".
'
' CALLED FROM
'   - This module
'   - M_EXCEL_UI
'   - M_EXCEL_UI_SNAPSHOT
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_RUNTIME.UI_RuntimeBuildWindowLabel"

    Dim WorkbookName    As String   'Parent workbook name, if readable
    Dim WindowCaption   As String   'Window caption, if readable

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'A label must always be produced, so no read may raise
        On Error Resume Next

'------------------------------------------------------------------------------
' READ IDENTIFYING FIELDS
'------------------------------------------------------------------------------
    'Read both descriptive fields on a best-effort basis
        If Not TargetWindow Is Nothing Then
            WorkbookName = TargetWindow.Parent.Name
            WindowCaption = TargetWindow.Caption
        End If

'------------------------------------------------------------------------------
' BUILD LABEL
'------------------------------------------------------------------------------
    'Prefer the fullest description Excel was able to supply
        If Len(WorkbookName) > 0 And Len(WindowCaption) > 0 Then
            UI_RuntimeBuildWindowLabel = WorkbookName & " :: " & WindowCaption
        ElseIf Len(WindowCaption) > 0 Then
            UI_RuntimeBuildWindowLabel = WindowCaption
        ElseIf Len(WorkbookName) > 0 Then
            UI_RuntimeBuildWindowLabel = WorkbookName
        Else
            UI_RuntimeBuildWindowLabel = "Excel window"
        End If

End Function

Public Sub UI_RuntimeLogFailure( _
    ByVal ProcName As String, _
    ByVal Stage As String, _
    ByVal Detail As String)
'
'------------------------------------------------------------------------------
'                       LOG FAILURE TO IMMEDIATE WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Writes one consistent diagnostic line to the Immediate Window.
'
' WHY THIS EXISTS
'   The fire-and-forget public procedures return nothing, so the Immediate
'   Window is their only diagnostic channel. Keeping the line format in one
'   place makes those lines greppable across the whole package.
'
' INPUTS
'   ProcName
'     Public caller name used as the line prefix.
'
'   Stage
'     Managed element or phase that failed.
'
'   Detail
'     Host error text or explicit validation reason.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Emits "ProcName failed @ Stage | Detail".
'
' ERROR POLICY
'   - Suppresses logging errors locally.
'   - Raises no user-interface message.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   The line goes to the Immediate Window through Debug.Print only. Nothing is
'   written to a file or shown in a dialog.
'
' CALLED FROM
'   - UI_RuntimeHandleFailure
'   - M_EXCEL_UI
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE DIAGNOSTIC LINE
'------------------------------------------------------------------------------
    'Never let logging raise inside an error handler
        On Error Resume Next

    'Emit the standard diagnostic line
        Debug.Print ProcName & " failed @ " & Stage & " | " & Detail

End Sub
