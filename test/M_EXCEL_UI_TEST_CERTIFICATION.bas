Attribute VB_Name = "M_EXCEL_UI_TEST_CERTIFICATION"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: M_EXCEL_UI_TEST_CERTIFICATION
'==============================================================================
' PURPOSE
'   Run the release certification and the combined regression pack, and hold
'   the cases that check the certification and the destructive runners
'
' WHY THIS EXISTS
'   Certification runs every mandatory unit in one pass and writes one
'   complete/incomplete and pass/fail verdict with machine-readable evidence.
'   It and the combined pack are the only runners that span every suite, so
'   they live above the suite modules rather than in any one of them
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Test_EXCEL_UI_RunReleaseCertification runs every mandatory unit and
'     reports one verdict with its evidence. Test_EXCEL_UI_RunAll and
'     Test_EXCEL_UI_RunCore run the regression pack on its own.
'   - TST_RunRegressionPack snapshots the UI state, runs the cases through
'     TST_CertRunCase and restores the state afterwards.
'   - TST_CertRunCase and TST_CertDispatchCase run one case by its stable
'     identifier, and record its start and one terminal status while
'     certification is active.
'   - The other TST_Cert* procedures capture the host baseline, compare the
'     exit state with it, run and record the units, and hold the case
'     manifest.
'   - The TST_Case_* procedures and their TST_CertCheck* helpers check the
'     certification machinery itself.
'
' ERROR POLICY
'   - The runners raise after cleanup: release certification once, at the
'     end, when the verdict is not PASS | COMPLETE, with the verdict and the
'     findings in the error; the packs after restoration, on a failed
'     assertion, an unexpected error or an incomplete restoration.
'   - The capture, comparison and recording procedures do not raise: a failure
'     is a finding, or flags the record, which forces FAIL | INCOMPLETE.
'
' DEPENDENCIES
'   - M_EXCEL_UI_TEST_HARNESS
'   - M_EXCEL_UI_TEST_RUNTIME
'   - M_EXCEL_UI_TEST_SNAPSHOT
'   - M_EXCEL_UI_TEST_TITLEBAR
'   - M_EXCEL_UI_TEST_ACHIEVED
'   - M_EXCEL_UI: the public API under test
'   - M_EXCEL_UI_RUNTIME: UI_InternalInjectQuietUpdateFault,
'     UI_RuntimeBeginQuietUpdate and UI_RuntimeEndQuietUpdate
'   - M_EXCEL_UI_TITLEBAR: UI_InternalInjectFramePairFault and
'     UI_InternalTryReadFrameState
'
' NOTES
'   The runners are destructive: they create and close temporary workbooks and
'   toggle every managed UI element, so save unsaved work before running them.
'   Run them with no explicit EXCEL_UI snapshot held.
'
' PUBLIC SURFACE
'   - Test_EXCEL_UI_RunAll
'   - Test_EXCEL_UI_RunCore
'   - Test_EXCEL_UI_RunReleaseCertification
'   - Test_EXCEL_UI_RunCertificationSelfTest
'   - Test_EXCEL_UI_RunOwnershipCleanupChecks
'   - TST_CertRunCase, which a pack or a runner calls to run one mandatory
'     case under its stable identifier
'   - TST_RunRunnerWithLog, which runs one public runner of the suites
'     with the log sink set and returns its verdict instead of raising;
'     tools\Check-EXCEL_UI.ps1 calls it
'
' TEST SCOPE
'   Public runners
'     - Test_EXCEL_UI_RunReleaseCertification: release certification, the
'       six units below in one pass, with the case inventory and evidence
'     - Test_EXCEL_UI_RunCertificationSelfTest: the CertificationSelfTest
'       unit; a failure inside certification reaches its caller
'     - Test_EXCEL_UI_RunOwnershipCleanupChecks: the OwnershipCleanupChecks
'       unit; runner-owned snapshots are released and failures survive
'     - Test_EXCEL_UI_RunSnapshotIdentity (M_EXCEL_UI_TEST_SNAPSHOT): the
'       SnapshotIdentity unit
'     - Test_EXCEL_UI_RunTitleBarSdiIdentity (M_EXCEL_UI_TEST_TITLEBAR): the
'       TitleBarSdiIdentity unit, its six cases through TST_CertRunCase
'     - Test_EXCEL_UI_RunAchievedStateVerification (M_EXCEL_UI_TEST_ACHIEVED):
'       the AchievedStateVerification unit, its eight cases through
'       TST_CertRunCase
'     - Test_EXCEL_UI_RunAll and Test_EXCEL_UI_RunCore: interactive; the
'       regression pack with and without the title-bar cases
'     - Test_EXCEL_UI_RunTitleBarOnly (M_EXCEL_UI_TEST_TITLEBAR): interactive;
'       the twelve title-bar cases of the pack
'     - Test_EXCEL_UI_RunRibbonSdiProbe (M_EXCEL_UI_TEST_SNAPSHOT):
'       interactive; a characterization that asserts nothing
'
'   Release certification units, in the order tools/certification-manifest.json
'   lists them
'     - CertificationSelfTest and OwnershipCleanupChecks: isolated units. Each
'       calls certification itself, so each runs before the live record
'       opens, with its outcome held outside it, and is recorded once the
'       record is open
'     - RegressionPack: the full regression pack, title-bar cases included
'     - SnapshotIdentity
'     - TitleBarSdiIdentity
'     - AchievedStateVerification: reads back the state every managed element
'       reaches after a write (#28)
'
'   Case inventory
'     - every mandatory case is a procedure the manifest names, and runs
'       through TST_CertRunCase, which records its start and its one terminal
'       status under its identifier
'     - TST_CertManifestCase registers the manifest, TST_CertDispatchCase runs
'       each case, and tools/certification_manifest.py, run by
'       tools/verify.py, holds the two, the call sites and
'       tools/certification-manifest.json to each other; every TST_Case_
'       procedure and every public Test_EXCEL_UI_ runner must be classified
'       in the manifest
'     - TEST_CERT_MANIFEST_VERSION in the harness, manifest_version and the
'       manifestVersion of the evidence must be equal
'     - at the end of the run the expected cases are compared with the cases
'       that ran; a missing, duplicate, unexpected or result-less case gives
'       FAIL | INCOMPLETE however many assertions passed
'     - the interactive runners (Test_EXCEL_UI_RunAll, Test_EXCEL_UI_RunCore,
'       Test_EXCEL_UI_RunTitleBarOnly and Test_EXCEL_UI_RunRibbonSdiProbe)
'       record no inventory; they are not release certification
'
'   Certification and ownership cases
'     - the cleanup verdict compares the host with a baseline of its entry
'       state that certification owns: the workbook and window counts, every
'       window by retained object, the application and window properties, the
'       title bar and frame registry of each window, the active window and the
'       Ribbon of its owner; a leaked or replaced window, an altered property,
'       a title-bar mismatch, a failing cleanup helper and the residue of a
'       failed quiet-update readback are each reported as a finding
'     - a forced cleanup failure fails the outer certification call, with its
'       verdict and findings in the error it raises
'     - the self-test makes certification reject its precondition and asserts
'       that the error number and description reach the caller
'     - the ownership checks show that a runner-owned snapshot, and the
'       identity runner's temporary window, are released on every exit with
'       the failure preserved (cases A to D), and run the real certification
'       call under one-shot run faults: a forced cleanup failure, a failed
'       unit, an inventory gap and a change left by an isolated unit each
'       fail the outer call with the verdict and findings in its error
'       (cases E to H)
'     - a unit that fails after a capture reports the failure list it
'       asserted on and leaves no snapshot for the next unit
'     - the four destructive runners that capture a snapshot of their own
'       (the self-test, the Ribbon probe, snapshot identity and SDI title-bar
'       identity) refuse a caller-owned snapshot and leave it restorable
'     - a certification record that cannot store an entry, or whose
'       buffers disagree with its counts, gives FAIL | INCOMPLETE evidence
'       that names the recording failure, and a reset starts clean
'
' STATE MANAGEMENT
'   - The packs snapshot the current managed Excel UI state before testing
'     and attempt a restore after success or failure; a restoration step that
'     fails or does not stick fails the pack
'   - Certification captures its own baseline on entry, held in a local
'     variable and independent of the snapshot subsystem, and judges the exit
'     state against it. Every difference is a finding in the run's record
'   - The packs leave a pre-existing explicit EXCEL_UI snapshot untouched by
'     skipping the snapshot-destructive lifecycle cases, and record the skip,
'     which fails a certification run. Certification itself refuses to start
'     while an explicit snapshot exists
'   - The packs put the entry frame style back through the harness WinAPI
'     helpers, never through the API under test, and fail when they cannot
'   - Certification releases a snapshot a unit left behind before the next
'     unit runs, and reports it as a cleanup failure
'
' AUTHOR
'   Daniele Penza
'
' VERSION
'   1.2.0
'
' HISTORY
'   2026-12-17 - Registers, dispatches and runs
'                TST_Case_ScrollBarsKeepWorkbookTabs in the RegressionPack unit
'                (#348).
'   2026-12-13 - Registers, dispatches and runs
'                TST_Case_WithResult_ListPublishFailure in the RegressionPack
'                unit; manifest version 3 (#276).
'   2026-12-13 - Module header reviewed against the v1.1.3 behavior: every
'                public runner, the case-inventory rules, the self-test and
'                ownership cases, the snapshot refusals and the production
'                dependencies (#36). No behavior change.
'   2026-12-11 - Certification names its run in the JSON evidence with the
'                identifier tools\Certify-EXCEL_UI.ps1 hands over (#46).
'   2026-11-28 - Certification runs the AchievedStateVerification unit, and the
'                error it raises names every achieved-state observation that
'                failed (#28).
'   2026-11-28 - The entry baseline is captured before the isolated units, so
'                what they leave behind is judged against it and reported as
'                an isolated finding, and the entry window is restored before
'                the live units run (#42).
'   2026-11-27 - Certification runs every mandatory case through one wrapper
'                that records its start and terminal status, compares the
'                expected and observed cases, runs the self-test and the
'                ownership checks as isolated units, and fails the outer call
'                for a failed unit and for an inexact inventory alike (#42).
'   2026-11-18 - Certification cleanup compares a baseline it owns instead of
'                four conditions, reports every difference as a finding, and
'                fails the outer call when cleanup fails; added the cleanup
'                regression cases and the forced-failure ownership check (#35).
'   2026-11-16 - Added TST_RunRunnerWithLog for the scripted Excel checks
'                (#197).
'   2026-11-16 - Certification composes its verdict and evidence through
'                the harness, failing closed when a unit or skip could not
'                be recorded; added the certification-record case (#50).
'   2026-11-15 - Split out of the single regression module; the runners and
'                cases moved here unchanged apart from visibility (#90).
'   2026-11-06 - Certification releases a snapshot a unit left behind before
'                the next unit runs, reporting it as a cleanup failure (#135).
'   2026-08-21 - Registered every frame-state case in the pack certification
'                runs, added the stale-frame-entry and certification-cleanup
'                cases, and stopped certification destroying the error it
'                re-raises.
'   2026-08-19 - Added the certification runner.
'
' UPDATED
'   2026-12-13
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const TST_CERT_APP_COUNT        As Long = 4         'Application-level properties the baseline compares
    Private Const TST_CERT_APP_STATUSBAR    As Long = 1         'Baseline index: DisplayStatusBar
    Private Const TST_CERT_APP_SCREEN       As Long = 4         'Baseline index: ScreenUpdating
    Private Const TST_CERT_WINPROP_COUNT    As Long = 3         'Window-level properties the baseline compares
    Private Const TST_CERT_WINPROP_TABS     As Long = 2         'Baseline index: DisplayWorkbookTabs
    Private Const TST_CERT_WS_SYSMENU       As Long = &H80000   'WS_SYSMENU, an owned frame bit other than the caption

    'Cleanup helper faults (TST_CertInjectHelperFault)
    Private Const TST_CERT_HELPER_FAULT_NONE    As Long = 0 'Helper fault: none armed
    Private Const TST_CERT_HELPER_FAULT_READ    As Long = 1 'Helper fault: the next property read fails
    Private Const TST_CERT_HELPER_FAULT_STAGE   As Long = 2 'Helper fault: the next window comparison raises

    'Unknown case raised by the dispatcher
    Private Const TST_CERT_ERR_UNKNOWN_CASE As Long = 11    'Offset from TEST_CERT_ERR_BASE

    'Quiet-update fault kinds of UI_InternalInjectQuietUpdateFault, mirrored here
    'as the runtime regression module mirrors them
    Private Const TST_CERT_QUIET_FAULT_NONE     As Long = 0 'Quiet scope: no fault
    Private Const TST_CERT_QUIET_FAULT_READBACK As Long = 3 'Quiet scope: readback fails

'------------------------------------------------------------------------------
' PRIVATE TYPES
'------------------------------------------------------------------------------
    'The certification-owned baseline of the Excel host. It is held in the caller's
    'variable, written only by TST_CertCaptureBaseline, and shares no state with the
    'production snapshot subsystem (#35). Every window present on entry is retained
    'as an object: it is the proof, on exit, that the same window still responds.
    'Windows are matched by the handle each object reports, never with Is, because
    'Excel returns a new wrapper from every read of Application.ActiveWindow.
    Private Type tCertBaseline
        Captured            As Boolean             'TRUE once every capture stage ran
        BookCount           As Long                'Workbooks.Count on entry
        WindowCount         As Long                'Application.Windows.Count on entry
        AppKnown(1 To 4)    As Boolean             'Application property was read
        AppValue(1 To 4)    As Boolean             'Application property value
        Win()               As Object              'Every window present on entry
        WinLabel()          As String              'Caption label, diagnostic only
        WinHwndKnown()      As Boolean             'The window's hWnd was read
        WinPropKnown()      As Boolean             'Window property was read (window, property)
        WinPropValue()      As Boolean             'Window property value (window, property)
        WinTitleKnown()     As Boolean             'The frame style was read
        WinRegFound()       As Boolean             'A frame-registry slot held the hWnd
        WinRegRefresh()     As Boolean             'Registry: a frame refresh was owed
        WinRegHidden()      As Boolean             'Registry: the component hid the frame
        ActiveKnown         As Boolean             'The active window was identified
        ActiveIndex         As Long                'Index of the active window in Win
        RibbonKnown         As Boolean             'The Ribbon was attributed to the active window
        RibbonVisible       As Boolean             'Ribbon visibility of the active window
#If VBA7 Then
    WinHwnd()           As LongPtr             'hWnd each window reported
    WinStyle()          As LongPtr             'Complete GWL_STYLE of each frame
    ActiveHwnd          As LongPtr             'hWnd of the active window
#Else
    WinHwnd()           As Long                'hWnd each window reported
    WinStyle()          As Long                'Complete GWL_STYLE of each frame
    ActiveHwnd          As Long                'hWnd of the active window
#End If
    End Type

    'The outcome of one isolated unit, held outside the certification record until
    'that record is open. The unit runs while no certification is active, because
    'it calls certification itself; the record it would otherwise write to is
    'cleared by that call.
    Private Type tCertIsolated
        Ran                 As Boolean             'TRUE once the unit was dispatched
        Passed              As Boolean             'TRUE when it completed without raising
        Detail              As String              'Failure text, and any release of a leaked snapshot
        LeftSnapshot        As Boolean             'TRUE when it left a snapshot behind
    End Type

'------------------------------------------------------------------------------
' PRIVATE MODULE STATE
'------------------------------------------------------------------------------
    'One-shot cleanup helper fault, consumed by the first helper it matches. Only
    'TST_CertInjectHelperFault arms it, and only the helper-failure case calls that.
    Private m_CertHelperFault   As Long


'
'------------------------------------------------------------------------------
'
'                                PUBLIC RUNNERS
'
'------------------------------------------------------------------------------
'

Public Sub Test_EXCEL_UI_RunCertificationSelfTest()

'
'------------------------------------------------------------------------------
'                 VERIFY CERTIFICATION FAILURE REACHES CALLER
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that a failure inside release certification reaches the caller with
'   its error number and description intact.
'
' WHY THIS EXISTS
'   The certification error handler calls TST_Log, which contains
'   On Error Resume Next and therefore clears Err. Reading Err after that call
'   yields zero, and Err.Raise 0 does not raise: a failed certification returned
'   silently, and a programmatic caller saw a normal return.
'
'   The log line still said FAIL, which is why the defect survived a real failed
'   run without being noticed. Only the raise was missing, and nothing asserted
'   the raise.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Refuses to run while an explicit snapshot exists.
'   - Establishes a snapshot so that certification rejects its precondition.
'   - Invokes certification and captures what it raises.
'   - Asserts the error number and a non-empty description survived.
'   - Clears the snapshot it created.
'
' ERROR POLICY
'   - Raises on assertion failure, after cleanup.
'
' DEPENDENCIES
'   - Test_EXCEL_UI_RunReleaseCertification
'   - UI_HasExcelUIStateSnapshot
'   - UI_CaptureExcelUIState
'   - UI_ClearExcelUIStateSnapshot
'   - TST_TakePostCaptureFault
'   - TST_AssertTrue
'   - TST_WaitUI
'   - TST_Log
'
' NOTES
'   Asserting a non-empty description matters as much as the number. The
'   original defect produced zero and an empty string together, so a test
'   checking only that something was raised would have passed once the number
'   was fixed and the text still lost.
'
'   The snapshot this runner captures replaces any existing one outright, and
'   the cleanup discards what it captured, so running while the caller held a
'   snapshot would destroy it silently. The precondition is refused instead,
'   which is what every other destructive runner in this module does.
'
' WHY IT IS NOT PART OF THE PACK
'   The only errors that travel through the certification handler are raised
'   after the handler is armed, which means the run has already reset the
'   counters and set m_CertActive. Triggering one from inside the regression
'   pack would corrupt the accounting of the very run executing it, and the
'   re-entrancy guard deliberately refuses a nested invocation before the
'   handler is reached, so the handler path cannot be exercised from within a
'   certification run at all.
'
'   It is therefore not a case of the regression pack. It stays a runner that
'   can be invoked directly, and release certification runs it exactly once,
'   as the isolated unit CertificationSelfTest: before the live record opens,
'   while no certification is active, with its outcome recorded afterwards.
'
' HISTORY
'   2026-11-27 - Release certification runs it once, as an isolated unit (#42).
'   2026-08-21 - Refused to run while an explicit snapshot exists, rather than
'                replacing and then discarding it.
'   2026-08-21 - Added: checks that a failure inside release certification
'                reaches the caller with its error number and description
'                (#34).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Test_EXCEL_UI_RunCertificationSelfTest"

    Dim RaisedNumber        As Long     'Error number reaching the caller
    Dim RaisedDescription   As String   'Error text reaching the caller

    Dim HasFailure      As Boolean  'TRUE when a test failure occurred
    Dim FailNumber      As Long     'Captured failure number
    Dim FailSource      As String   'Captured failure source
    Dim FailDescription As String   'Captured failure description

    Dim CreatedSnapshot As Boolean  'TRUE once this run owns one

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Refuse to destroy a snapshot the caller is relying on. Capturing below
    'replaces any existing snapshot outright, and the cleanup discards what it
    'captured, so a caller who already held one would lose it with nothing said.
    '
    'This runs before the handler is armed, deliberately. Armed first, the
    'refusal travelled Err_Handler, resumed at Safe_Exit, and the unconditional
    'clear there deleted the very snapshot being refused - the caller received
    'the refusal and lost the state anyway. Raising here propagates the number,
    'source and description to the caller untouched, and nothing has been
    'acquired yet that would need releasing.
        If UI_HasExcelUIStateSnapshot Then
            Err.Raise _
                TEST_CERT_ERR_BASE + 21, _
                PROC_NAME, _
                "an explicit EXCEL_UI snapshot already exists; clear or " & _
                "restore it before running this destructive test"
        End If

        CreatedSnapshot = False

        On Error GoTo ErrorHandler

        TST_Log PROC_NAME, "START", _
            "Validating that a certification failure reaches the caller"

'------------------------------------------------------------------------------
' ESTABLISH A REJECTED PRECONDITION
'------------------------------------------------------------------------------
    'Certification refuses to start when an explicit snapshot exists. That
    'refusal is raised after the handler is armed, so it travels the path under
    'test.
        UI_CaptureExcelUIState
        TST_WaitUI TEST_WAIT_SECONDS

    'Ownership is taken from an observed post-capture state, not from the call
    'having returned. A capture that silently left no snapshot must not make
    'this run believe it owns one.
        CreatedSnapshot = UI_HasExcelUIStateSnapshot

        If Not CreatedSnapshot Then
            Err.Raise _
                TEST_CERT_ERR_BASE + 20, _
                PROC_NAME, _
                "unable to establish a snapshot; the precondition under test " & _
                "cannot be triggered"
        End If

    'Post-capture fault injection. Nothing arms this during an ordinary run, so
    'the ordinary run is unchanged. Armed, it exercises the one path that
    'cannot otherwise be reached: a failure between owning a snapshot and
    'releasing it.
        Select Case TST_TakePostCaptureFault()

            Case TEST_FAULT_ASSERTION
                TST_AssertTrue _
                    ActualValue:=False, _
                    AssertionName:=PROC_NAME & ".InjectedAssertion"

            Case TEST_FAULT_UNEXPECTED
                Err.Raise _
                    TEST_OWNERSHIP_ERR_BASE + 1, _
                    PROC_NAME & ".InjectedUnexpected", _
                    "injected unexpected post-capture failure"

            Case Else
            'Continue the ordinary run when no fault is armed

        End Select

'------------------------------------------------------------------------------
' INVOKE AND CAPTURE
'------------------------------------------------------------------------------
    'Capture immediately, before anything else can clear Err
        On Error Resume Next

        Test_EXCEL_UI_RunReleaseCertification

        RaisedNumber = Err.Number
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ASSERT THE FAILURE SURVIVED
'------------------------------------------------------------------------------
    'A silent return is the defect this case exists to catch
        TST_AssertTrue _
            (RaisedNumber = TEST_CERT_ERR_BASE + 1), _
            "CertificationSelfTest.ErrorNumberPreserved"

    'Zero and an empty description were produced together by the original
    'defect, so the text is asserted as well as the number
        TST_AssertTrue _
            (Len(RaisedDescription) > 0), _
            "CertificationSelfTest.ErrorDescriptionPreserved"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "Certification failure reached the caller as " & _
            CStr(RaisedNumber)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Release only a snapshot this run created. A caller-owned snapshot reaches
    'this label whenever an early failure resumes here, and clearing it would
    'destroy state this runner never owned.
        On Error Resume Next
        If CreatedSnapshot Then
            UI_ClearExcelUIStateSnapshot
        End If
        On Error GoTo 0

    'Raise the captured failure after cleanup when needed
        If HasFailure Then
            Err.Raise FailNumber, FailSource, FailDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        HasFailure = True

        Resume SafeExit

End Sub

Public Sub Test_EXCEL_UI_RunReleaseCertification()

'
'------------------------------------------------------------------------------
'                          RUN RELEASE CERTIFICATION
'------------------------------------------------------------------------------
' PURPOSE
'   Execute every mandatory regression unit in one pass and emit an unambiguous
'   complete/incomplete and pass/fail verdict with machine-readable evidence.
'
' WHY THIS EXISTS
'   The existing runners cannot certify a release. Test_EXCEL_UI_RunAll does
'   not run the snapshot-identity and SDI identity units, silently skips the
'   snapshot cases when a snapshot already exists, and reports its outcome
'   only as Immediate Window prose. A
'   reader of that output cannot distinguish
'
'       a complete pass
'       a pass with snapshot cases skipped
'       a pass on one environment only
'
'   which means a green result carries far less information than it appears to.
'
'   This runner makes the difference explicit. Every unit is counted, a skipped
'   mandatory unit is a failure rather than a quiet log line, the host state is
'   verified after the run rather than assumed, and the environment the result
'   was obtained on is recorded alongside it.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Refuses to start when an explicit EXCEL_UI snapshot already exists, rather
'     than degrading into a partial run.
'   - Captures a baseline of the host that certification owns, independent of
'     UI_CaptureExcelUIState: every window by object, the workbook and window
'     counts, the managed application and window properties, each window's
'     title bar and frame registry state, the active window, and the Ribbon of
'     its owner. A surface that cannot be read or addressed is named as
'     unverified, not treated as clean.
'   - Runs the certification self-test and the ownership checks first, as
'     isolated units: each calls certification itself, so each runs before the
'     live record opens and is recorded once it is open.
'   - Runs the full regression pack, the snapshot-identity runner, the SDI
'     title-bar identity runner and the achieved-state verification runner,
'     each under its own error boundary so one failing unit does not conceal
'     the rest. Every mandatory case records its start and one terminal status
'     under its identifier.
'   - Releases a snapshot a unit left behind before the next unit runs, so the
'     next unit is not refused because of it, and records the leak.
'   - Verifies cleanup by comparing the exit state with that baseline, and
'     records every difference as a finding: a snapshot left behind, a changed
'     workbook or window count, a missing, replaced or unexpected window, an
'     altered application or window property, a title bar or frame registry
'     that differs, a different active window, a different Ribbon. Then makes
'     the entry active window active again, and reports a failure to.
'   - Compares the cases the manifest expects with the cases that started and
'     recorded a status. A missing, duplicate, unexpected or result-less case
'     is an inventory finding, and gives FAIL | INCOMPLETE even when every
'     assertion passed.
'   - Emits a JSON evidence document and a text summary, and writes both to the
'     temporary folder on a best-effort basis. The JSON names the run with the
'     identifier TST_CertSetRunId handed over, or with a local one.
'   - Reports FAIL | INCOMPLETE, and names the failure in both documents,
'     when a unit or skip could not be recorded.
'   - Raises when the verdict is anything other than a complete pass, with the
'     verdict, every cleanup finding, the failed units, the inventory findings
'     and every achieved-state observation that failed in the error it raises.
'
' ERROR POLICY
'   - Individual unit failures are captured, not propagated.
'   - Raises once at the end when the verdict is not PASS/COMPLETE.
'
' DEPENDENCIES
'   - TST_CertTakeRunId
'   - TST_CertResetCounters
'   - TST_CertRunIsolatedUnit
'   - TST_CertRecordIsolatedUnit
'   - TST_CertCaptureBaseline
'   - TST_CertRunUnit
'   - TST_CertEvaluateCleanup
'   - TST_CertLoadExpected
'   - TST_CertEvaluateInventory
'   - TST_CertRestoreActiveWindow
'   - TST_CertComposeEvidence
'   - TST_CertTryWriteEvidence
'
' NOTES
'   Destructive: creates and closes temporary workbooks and toggles every
'   managed UI element. Save unsaved work before running it.
'
'   A one-shot run fault, armed only by Test_EXCEL_UI_RunOwnershipCleanupChecks,
'   changes what the run does, and writes no evidence file, so that each way
'   the call can fail is seen to fail it: a forced cleanup failure (no unit
'   runs and the status bar is inverted), a forced failed unit, a forced gap
'   in the case inventory, and a synthetic isolated unit that leaves a change
'   behind. A faulted run expects a synthetic inventory in place of the
'   manifest; only the isolated-unit fault runs an isolated unit, the
'   synthetic one in place of the real ones.
'
'   The isolated units run with no certification active, so each may call
'   certification itself. Their outcome is held in local variables, because
'   that nested call clears the record.
'
' HISTORY
'   2026-12-11 - Takes the run identifier on entry and names the run with it
'                in the evidence (#46).
'   2026-11-28 - Runs the AchievedStateVerification unit and names the failed
'                achieved-state observations in the error it raises (#28).
'   2026-11-27 - Runs the isolated units, records and compares the case
'                inventory, and adds the failed-unit and inventory-gap run
'                faults (#42).
'   2026-11-18 - Cleanup compares a baseline certification owns and records
'                every difference as a finding (#35).
'   2026-11-16 - The verdict and both documents come from
'                TST_CertComposeEvidence, which fails closed when the record
'                could not be stored (#50).
'   2026-11-06 - A snapshot a unit left behind fails cleanup, although it is
'                released before the next unit runs (#135).
'   2026-08-19
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Test_EXCEL_UI_RunReleaseCertification"

    Dim Baseline            As tCertBaseline    'Host state captured on entry
    Dim EntryRec            As tCertRecord      'What the entry capture recorded, held across the isolated units
    Dim IsolatedRec         As tCertRecord      'What the isolated units left behind
    Dim RunIsolated         As Boolean          'TRUE when the isolated units run
    Dim FaultKind           As Long             'Run fault taken for this call
    Dim RunId               As String           'Identifier of this run, written into its evidence
    Dim IsolatedSelfTest    As tCertIsolated    'Outcome of the self-test unit, held outside the record
    Dim IsolatedOwnership   As tCertIsolated    'Outcome of the ownership unit, held outside the record
    Dim InventoryOK         As Boolean          'TRUE when the expected and observed cases agree
    Dim UnitDetail          As String           'Failed units, for the error raised
    Dim InventoryDetail     As String           'Inventory findings, for the error raised
    Dim AchievedDetail      As String           'Failed achieved-state observations, for the error raised

    Dim UnitsFailed     As Long     'Units that reported failure
    Dim CleanupOK       As Boolean  'TRUE when no state leaked
    Dim CleanupDetail   As String   'Detail of cleanup outside the record

    Dim Complete    As Boolean  'TRUE when nothing was skipped
    Dim Passed      As Boolean  'TRUE when the verdict is a pass
    Dim Verdict     As String   'Human-readable verdict line

    Dim JsonText        As String   'Machine-readable evidence
    Dim ReportText      As String   'Human-readable evidence
    Dim JsonPath        As String   'Path the JSON was written to
    Dim ReportPath      As String   'Path the report was written to
    Dim RecordingDetail As String   'Names a recording failure

    Dim FailNumber      As Long     'Error number captured on entry
    Dim FailSource      As String   'Error source captured on entry
    Dim FailDescription As String   'Error text captured on entry
    Dim FailLine        As Long     'Error line captured on entry

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Refuse a nested run BEFORE arming the handler or touching any counter. A
    'nested invocation would reset the outer run's unit records and clear
    'm_CertActive on exit, leaving the outer verdict describing work it never
    'did. Raising here, ahead of On Error, sends the refusal straight to the
    'caller without disturbing anything.
        If m_CertActive Then
            Err.Raise _
                TEST_CERT_ERR_BASE + 4, _
                PROC_NAME, _
                "release certification is already running; nested invocation " & _
                "is not supported"
        End If

    'Take the run fault here, so that a fault armed for this call is consumed by
    'it, however the call ends
        FaultKind = TST_CertTakeRunFault()

    'Take the run identifier the same way: the script hands one to this call
        RunId = TST_CertTakeRunId()

        On Error GoTo ErrorHandler

        TST_CertResetCounters

        m_CertActive = True

        TST_Log PROC_NAME, "START", "Release certification started"

'------------------------------------------------------------------------------
' VALIDATE PRECONDITIONS
'------------------------------------------------------------------------------
    'A pre-existing snapshot cannot be preserved across these units, so it is
    'rejected rather than compared. That asymmetry with the other cleanup checks
    'is deliberate: ScreenUpdating and the workbook count can be observed on
    'entry and restored, whereas a snapshot the caller depends on would be
    'destroyed by the first unit that captures one.
        If UI_HasExcelUIStateSnapshot Then
            Err.Raise _
                TEST_CERT_ERR_BASE + 1, _
                PROC_NAME, _
                "an explicit EXCEL_UI snapshot already exists; clear or " & _
                "restore it before certifying a release"
        End If

        If Application.ActiveWindow Is Nothing Then
            Err.Raise _
                TEST_CERT_ERR_BASE + 2, _
                PROC_NAME, _
                "no active Excel window is available"
        End If

'------------------------------------------------------------------------------
' CAPTURE THE ENTRY BASELINE
'------------------------------------------------------------------------------
    'What cleanup is judged against, held here and read by nothing else. It is
    'captured before anything else runs, the isolated units included, because
    'they change the host: with another workbook active on entry, they leave
    'their own workbook active, and a baseline taken afterwards would call that
    'the entry state. What the capture records goes to a record of its own, as
    'the isolated units clear the live one, and is carried into it below. A
    'stage that could not capture is a finding in the record, which fails
    'cleanup, so the run goes on and says so rather than stopping on an
    'unproved baseline.
        If Not TST_CertCaptureBaseline(Baseline, EntryRec) Then
            TST_Log PROC_NAME, "BASELINE", _
                "The entry baseline was not captured completely; cleanup will " & _
                "be reported as FAILED"
        End If

'------------------------------------------------------------------------------
' RUN THE ISOLATED UNITS
'------------------------------------------------------------------------------
    'The self-test and the ownership checks call certification, and each call
    'clears the record. They therefore run while no certification is active,
    'with their outcomes held in locals, and are recorded once the record has
    'been cleared for the live run. A faulted run does not run them: it is
    'itself the nested call those units make. The one exception is the fault
    'that proves the isolated phase is judged, which runs one synthetic unit
    'that alters the host in their place.
        RunIsolated = (FaultKind = TEST_CERT_RUN_FAULT_NONE) Or _
            (FaultKind = TEST_CERT_RUN_FAULT_ISOLATED)

        If RunIsolated Then

            m_CertActive = False

            If FaultKind = TEST_CERT_RUN_FAULT_NONE Then
                TST_CertRunIsolatedUnit "CertificationSelfTest", IsolatedSelfTest
                TST_CertRunIsolatedUnit "OwnershipCleanupChecks", IsolatedOwnership
            Else
                TST_CertRunIsolatedUnit "SelfTest.IsolatedChange", IsolatedSelfTest
            End If

            TST_CertResetCounters

            m_CertActive = True

        End If

    'The capture's findings and unverified surfaces survive the reset above
        TST_CertCarryEntries EntryRec, m_CertRecord, vbNullString, True

        If RunIsolated Then

            If FaultKind = TEST_CERT_RUN_FAULT_NONE Then
                TST_CertRecordIsolatedUnit "CertificationSelfTest", _
                    "Test_EXCEL_UI_RunCertificationSelfTest", IsolatedSelfTest

                TST_CertRecordIsolatedUnit "OwnershipCleanupChecks", _
                    "Test_EXCEL_UI_RunOwnershipCleanupChecks", IsolatedOwnership
            Else
                TST_CertRecordIsolatedUnit "SelfTest.IsolatedChange", _
                    "SelfTest.IsolatedCase", IsolatedSelfTest
            End If

        'Whatever those units left behind is compared with the entry state now,
        'before the live units can change it again, and reported as theirs.
        'Then the entry window is made active again, so the live units start
        'where the caller was.
            TST_CertEvaluateCleanup Baseline, IsolatedRec

            TST_CertCarryEntries IsolatedRec, m_CertRecord, "isolated.", False

            TST_CertRestoreActiveWindow Baseline, m_CertRecord

        End If

'------------------------------------------------------------------------------
' RUN MANDATORY UNITS
'------------------------------------------------------------------------------
    'Each unit is run under its own boundary so that one failure does not hide
    'the state of everything after it. An armed run fault runs none of them:
    'it alters the host, or runs one synthetic unit, in their place.
        Select Case FaultKind

            Case TEST_CERT_RUN_FAULT_CLEANUP
                TST_CertApplyRunFault

            Case TEST_CERT_RUN_FAULT_UNIT
                TST_CertRunUnit "SelfTest.ForcedFailure"

            Case TEST_CERT_RUN_FAULT_INVENTORY
                TST_CertRunUnit "SelfTest.InventoryGap"

            Case TEST_CERT_RUN_FAULT_ISOLATED
            'The synthetic isolated unit inverted the status bar. Putting it
            'back here leaves the isolated phase as the only difference
                Application.DisplayStatusBar = Not Application.DisplayStatusBar

            Case Else
                TST_CertRunUnit "RegressionPack"
                TST_CertRunUnit "SnapshotIdentity"
                TST_CertRunUnit "TitleBarSdiIdentity"
                TST_CertRunUnit "AchievedStateVerification"

        End Select

'------------------------------------------------------------------------------
' VERIFY CLEANUP
'------------------------------------------------------------------------------
    'Cleanup failure is a run failure. A suite that leaves a snapshot, a stray
    'or replaced window, an altered host setting or a different active window
    'behind has not finished, however many assertions passed on the way. Every
    'difference is a finding in the record; a snapshot a unit left behind was
    'recorded as one when that unit ended, because the release before the next
    'unit means the exit state can no longer show it.
        CleanupOK = TST_CertEvaluateCleanup(Baseline, m_CertRecord)

    'The comparison changed nothing. Putting the entry window back is a
    'separate, test-owned step, and a failure of it is a finding of its own.
        TST_CertRestoreActiveWindow Baseline, m_CertRecord

'------------------------------------------------------------------------------
' COMPARE THE CASE INVENTORY
'------------------------------------------------------------------------------
    'Unit counters say how the dispatched units ended. They cannot say that the
    'required cases were present, unique and executed, so the manifest's cases
    'are stored as expected and compared with the cases that recorded a start
    'and a status. A difference is an inventory finding, and the run is then
    'incomplete however many assertions passed.
        TST_CertLoadExpected FaultKind

        InventoryOK = TST_CertEvaluateInventory(m_CertRecord)

        If Not InventoryOK Then
            TST_Log PROC_NAME, "INVENTORY", _
                "The expected and observed cases differ; the verdict will be FAIL | INCOMPLETE"
        End If

'------------------------------------------------------------------------------
' DETERMINE VERDICT AND COMPOSE EVIDENCE
'------------------------------------------------------------------------------
    'Completeness and correctness are separate questions and are reported as
    'such. A run that skipped a mandatory unit, or could not record one, is
    'not a pass, whatever the assertions that did execute reported.
    '
    'The composer checks the record before reading it and decides the verdict
    'after, so a unit, skip or finding that could not be stored makes the run
    'FAIL | INCOMPLETE and is named in both documents, and any finding makes
    'cleanup FAILED whatever CleanupOK says. Passed and Complete are
    'authoritative; both forms are built before either is written, so a
    'file-system failure cannot cost the Immediate Window record as well.
    '
    'The run is named here, not on entry, because the isolated units call
    'certification themselves and each names its own run.
        m_CertRunId = RunId

        TST_CertComposeEvidence _
            Rec:=m_CertRecord, _
            CleanupOK:=CleanupOK, _
            CleanupDetail:=CleanupDetail, _
            UnitsFailed:=UnitsFailed, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            RecordingDetail:=RecordingDetail, _
            JsonText:=JsonText, _
            ReportText:=ReportText

'------------------------------------------------------------------------------
' EMIT EVIDENCE
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "EVIDENCE", vbNewLine & ReportText
        TST_Log PROC_NAME, "JSON", JsonText

    'File output is a convenience, never a gate on the verdict. A run under a
    'run fault writes none: its evidence is a deliberate failure, and the
    'collection of a real run must not find it.
        If FaultKind = TEST_CERT_RUN_FAULT_NONE Then

            If TST_CertTryWriteEvidence(JsonText, "json", JsonPath) Then
                TST_Log PROC_NAME, "WROTE", JsonPath
            End If

            If TST_CertTryWriteEvidence(ReportText, "txt", ReportPath) Then
                TST_Log PROC_NAME, "WROTE", ReportPath
            End If

        End If

        TST_Log PROC_NAME, IIf(Passed, "PASS", "FAIL"), Verdict

'------------------------------------------------------------------------------
' RAISE ON A NON-PASSING VERDICT
'------------------------------------------------------------------------------
    'Raise only after the evidence exists, so a failed run is still documented.
    'The error carries what failed, not only that something did: the verdict,
    'the cleanup findings, the recording failure, the units that failed and the
    'differences in the case inventory.
        If Not Passed Then

            UnitDetail = TST_CertSummarize( _
                m_CertRecord, TEST_CERT_ENTRY_UNIT, True, 3)

            InventoryDetail = TST_CertSummarize( _
                m_CertRecord, TEST_CERT_ENTRY_INVENTORY, False, 3)

            If Not m_CertRecord.InventoryChecked Then
                InventoryDetail = TST_CertAppendDetail( _
                    InventoryDetail, "the case inventory was not compared")
            End If

            AchievedDetail = TST_CertAchievedSummary(m_CertRecord)

            Err.Raise _
                TEST_CERT_ERR_BASE + 3, _
                PROC_NAME, _
                Verdict & _
                IIf(Len(CleanupDetail) > 0, " | " & CleanupDetail, vbNullString) & _
                IIf(Len(RecordingDetail) > 0, " | " & RecordingDetail, vbNullString) & _
                IIf(Len(UnitDetail) > 0, " | failed units: " & UnitDetail, vbNullString) & _
                IIf(Len(InventoryDetail) > 0, " | inventory: " & InventoryDetail, vbNullString) & _
                IIf(Len(AchievedDetail) > 0, " | achieved state: " & AchievedDetail, vbNullString)

        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Certification accounting must not leak into a later legacy run
        m_CertActive = False

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture every error field BEFORE calling anything. TST_Log contains
    'On Error Resume Next, which clears Err, so a read taken after it returns
    'yields zero and an empty description. Raising from that reports no failure
    'at all, and the caller sees a normal return from a certification that
    'failed.
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        FailLine = Erl

    'Certification accounting must not leak into a later legacy run
        m_CertActive = False

    'Log from the captured values, never from Err
        TST_Log PROC_NAME, "FAIL", _
            CStr(FailNumber) & ": " & FailDescription & _
            IIf(FailLine <> 0, " | Line: " & CStr(FailLine), vbNullString)

    'Re-raise from the captured values, so the failure keeps its identity
        Err.Raise FailNumber, FailSource, FailDescription

End Sub

Private Sub TST_CertRunUnit( _
    ByVal UnitName As String)
'
'------------------------------------------------------------------------------
'                          RUN ONE CERTIFICATION UNIT
'------------------------------------------------------------------------------
' PURPOSE
'   Execute one mandatory certification unit and record its outcome without
'   propagating a failure.
'
' WHY THIS EXISTS
'   The legacy runners raise on the first assertion failure, which is right for
'   interactive debugging and wrong for certification: it reports one defect and
'   conceals the state of everything after it. Trapping per unit means a single
'   run tells you everything that is broken, not merely the first thing.
'
' INPUTS
'   UnitName
'     Identifier of the unit to execute.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Executes the unit through TST_CertExecuteUnit, which traps its failure
'     and releases any snapshot it left behind.
'   - Records the outcome through TST_CertRecordOutcome.
'
' ERROR POLICY
'   - Does not raise. A failing unit is recorded and the run continues.
'
' DEPENDENCIES
'   - TST_CertExecuteUnit
'   - TST_CertRecordOutcome
'
' CALLED FROM
'   - Test_EXCEL_UI_RunReleaseCertification
'
' HISTORY
'   2026-11-27 - Recording moved to TST_CertRecordOutcome, which the isolated
'                units share (#42).
'   2026-11-18 - The leak is recorded as a cleanup finding (#35).
'   2026-11-06 - Execution moved to TST_CertExecuteUnit; a snapshot the unit
'                left behind is recorded for the cleanup verdict (#135).
'   2026-08-19
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertRunUnit"

    Dim Passed          As Boolean  'TRUE when the unit completed
    Dim Detail          As String   'Failure and release detail
    Dim LeftSnapshot    As Boolean  'TRUE when the unit left one

'------------------------------------------------------------------------------
' EXECUTE UNIT
'------------------------------------------------------------------------------
        TST_Log "TST_CertRunUnit", "UNIT", "Running " & UnitName

        TST_CertExecuteUnit _
            UnitName:=UnitName, _
            Passed:=Passed, _
            Detail:=Detail, _
            LeftSnapshot:=LeftSnapshot

'------------------------------------------------------------------------------
' RECORD OUTCOME
'------------------------------------------------------------------------------
        TST_CertRecordOutcome UnitName, Passed, Detail, LeftSnapshot

End Sub

Private Sub TST_CertRecordOutcome( _
    ByVal UnitName As String, _
    ByVal Passed As Boolean, _
    ByVal Detail As String, _
    ByVal LeftSnapshot As Boolean)
'
'------------------------------------------------------------------------------
'                            RECORD A UNIT OUTCOME
'------------------------------------------------------------------------------
' PURPOSE
'   Record the outcome of one unit and, when it left a snapshot behind, record
'   a cleanup finding that names the unit.
'
' WHY THIS EXISTS
'   A unit that runs in the live record and a unit that runs outside it
'   (TST_CertRunIsolatedUnit) are recorded the same way, so they cannot drift.
'
' INPUTS
'   UnitName / Passed / Detail / LeftSnapshot
'     As TST_CertExecuteUnit reported them.
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   - Does not raise. A record that cannot be stored is flagged, which forces
'     FAIL | INCOMPLETE.
'
' DEPENDENCIES
'   - TST_CertRecordUnit
'   - TST_CertAddFinding
'   - TST_CertAppendDetail
'
' CALLED FROM
'   - TST_CertRunUnit
'   - TST_CertRecordIsolatedUnit
'
' HISTORY
'   2026-11-27 - Extracted from TST_CertRunUnit (#42).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD OUTCOME
'------------------------------------------------------------------------------
    'Recording must never be the thing that breaks a run
        On Error Resume Next

        TST_CertRecordUnit UnitName, Passed, Detail

    'The release hid the leak from the exit state, so it is recorded here as a
    'cleanup finding; the baseline comparison could not find it afterwards
        If LeftSnapshot Then
            m_CertLeakDetail = TST_CertAppendDetail( _
                m_CertLeakDetail, _
                UnitName & " left an EXCEL_UI snapshot behind")

            TST_CertAddFinding m_CertRecord, "unit.snapshotLeft", _
                UnitName & " left an EXCEL_UI snapshot behind"
        End If

End Sub

Private Sub TST_CertRunIsolatedUnit( _
    ByVal UnitName As String, _
    ByRef Outcome As tCertIsolated)
'
'------------------------------------------------------------------------------
'                        RUN A UNIT OUTSIDE THE RECORD
'------------------------------------------------------------------------------
' PURPOSE
'   Execute one unit outside the live certification record and hold its
'   outcome in the caller's variable.
'
' WHY THIS EXISTS
'   The self-test and the ownership checks call certification, which clears the
'   record and the active flag. Run inside a live run, they would corrupt the
'   accounting of the run that executes them, and the re-entrancy guard would
'   refuse them. The caller therefore runs them while no certification is
'   active, so they cannot reach the live record, and records them afterwards
'   (#42).
'
' INPUTS
'   UnitName
'     Identifier of the unit to execute.
'
'   Outcome
'     ByRef. Receives whether the unit ran, whether it passed, its detail and
'     whether it left a snapshot behind.
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   - Does not raise. A failing unit is reported through Outcome.
'
' DEPENDENCIES
'   - TST_CertExecuteUnit
'
' CALLED FROM
'   - Test_EXCEL_UI_RunReleaseCertification
'
' HISTORY
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' EXECUTE UNIT
'------------------------------------------------------------------------------
        Outcome.Ran = False
        Outcome.Passed = False
        Outcome.Detail = vbNullString
        Outcome.LeftSnapshot = False

        TST_Log "TST_CertRunIsolatedUnit", "UNIT", _
            "Running " & UnitName & " outside the live record"

        TST_CertExecuteUnit _
            UnitName:=UnitName, _
            Passed:=Outcome.Passed, _
            Detail:=Outcome.Detail, _
            LeftSnapshot:=Outcome.LeftSnapshot

        Outcome.Ran = True

End Sub

Private Sub TST_CertRecordIsolatedUnit( _
    ByVal UnitName As String, _
    ByVal CaseId As String, _
    ByRef Outcome As tCertIsolated)
'
'------------------------------------------------------------------------------
'                           RECORD AN ISOLATED UNIT
'------------------------------------------------------------------------------
' PURPOSE
'   Record an isolated unit and its one case in the live record, once that
'   record is open.
'
' WHY THIS EXISTS
'   The unit ran before the record opened, so its start and status are written
'   here, one after the other, from what TST_CertRunIsolatedUnit held. A unit
'   that never ran records nothing, so its case is missing from the inventory
'   and the run is incomplete.
'
' INPUTS
'   UnitName / CaseId
'     The unit and the identifier of its one case.
'
'   Outcome
'     ByRef. What TST_CertRunIsolatedUnit held.
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   - Does not raise. A record that cannot be stored is flagged, which forces
'     FAIL | INCOMPLETE.
'
' DEPENDENCIES
'   - TST_CertCaseStart
'   - TST_CertCaseEnd
'   - TST_CertRecordOutcome
'
' CALLED FROM
'   - Test_EXCEL_UI_RunReleaseCertification
'
' HISTORY
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD UNIT AND CASE
'------------------------------------------------------------------------------
    'Recording must never be the thing that breaks a run
        On Error Resume Next

        If Outcome.Ran Then

            TST_CertCaseStart CaseId

            TST_CertCaseEnd CaseId, Outcome.Passed, Outcome.Detail

            TST_CertRecordOutcome UnitName, Outcome.Passed, Outcome.Detail, _
                Outcome.LeftSnapshot

        End If

End Sub

Private Sub TST_CertExecuteUnit( _
    ByVal UnitName As String, _
    ByRef Passed As Boolean, _
    ByRef Detail As String, _
    ByRef LeftSnapshot As Boolean)
'
'------------------------------------------------------------------------------
'                   EXECUTE A UNIT AND RELEASE ITS SNAPSHOT
'------------------------------------------------------------------------------
' PURPOSE
'   Run one unit under its own error boundary and release any snapshot it left
'   behind, without recording anything.
'
' WHY THIS EXISTS
'   A unit that fails after a capture can leave the snapshot behind. Every later
'   destructive unit then refuses to run over it, so one defect was reported as
'   every unit after it failing, plus a cleanup failure.
'
'   The release belongs here rather than in each case. Only this level knows
'   that the snapshot is the unit's own: certification refuses to start over a
'   snapshot and every earlier unit is released here, so the slot is empty
'   when a unit starts. A case-level release would need an error handler in
'   every case that captures, and would still not cover the identity runners.
'
'   Recording is left to the caller so that a regression case can drive the
'   same boundary without adding units to the certification run executing it.
'
' INPUTS
'   UnitName
'     Identifier of the unit to execute.
'
'   Passed
'     ByRef. Receives TRUE when the unit completed without raising.
'
'   Detail
'     ByRef. Receives the failure text, followed by the release, if any.
'     Empty when the unit passed and left nothing behind.
'
'   LeftSnapshot
'     ByRef. Receives TRUE when the unit left a snapshot behind.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Records whether a snapshot existed before the unit ran. When one did, it
'     is not the unit's, and it is left alone whatever happens.
'   - Dispatches the unit. An unknown identifier is a failure, not a pass.
'   - Releases a snapshot that exists after the unit when none existed before,
'     whether the unit passed or failed, and says so in Detail.
'
' ERROR POLICY
'   - Does not raise. A failing unit is reported through Passed and Detail.
'
' DEPENDENCIES
'   - TST_CertRunCase
'   - TST_RunRegressionPack
'   - Test_EXCEL_UI_RunTitleBarSdiIdentity
'   - Test_EXCEL_UI_RunAchievedStateVerification
'   - TST_CertSelfTestCaptureFailureUnit
'   - TST_CertSelfTestFollowingUnit
'   - TST_CertSelfTestForcedFailureUnit
'   - TST_CertSelfTestInventoryGapUnit
'   - TST_CertSelfTestIsolatedChangeUnit
'   - TST_CertAppendDetail
'
' NOTES
'   Dispatch is an explicit Select Case rather than Application.Run because the
'   units include Private procedures and a name-based call would fail silently
'   or bind to the wrong project. A compile-time reference cannot rot.
'
'   The SelfTest.CaptureFailure and SelfTest.FollowingUnit units are
'   dispatched only by TST_Case_CertUnitIsolatesCaptureFailure. The
'   SelfTest.ForcedFailure, SelfTest.InventoryGap and SelfTest.IsolatedChange
'   units are dispatched only by a certification run under a run fault. Certification never runs any of
'   them otherwise.
'
'   A unit with one case runs it through TST_CertRunCase, so the case records
'   its start and status when the run is live and nothing when the unit runs
'   in isolation. TST_CertDispatchCase holds the dispatch of every case.
'
' CALLED FROM
'   - TST_CertRunUnit
'   - TST_CertRunIsolatedUnit
'   - TST_Case_CertUnitIsolatesCaptureFailure
'
' HISTORY
'   2026-11-27 - Dispatches the isolated units and the run-fault units, and
'                runs single-case units through TST_CertRunCase (#42).
'   2026-11-06
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertExecuteUnit"

    Dim HadSnapshot As Boolean  'TRUE when the slot was occupied

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        Passed = False
        Detail = vbNullString
        LeftSnapshot = False

    'Assume the slot is not this unit's until it has been read as empty. A read
    'that failed must never license clearing a snapshot someone else owns.
        HadSnapshot = True

        On Error GoTo ErrorHandler

        HadSnapshot = UI_HasExcelUIStateSnapshot

'------------------------------------------------------------------------------
' DISPATCH UNIT
'------------------------------------------------------------------------------
    'An unknown identifier is a defect in the registry, not a pass
        Select Case UnitName

            Case "CertificationSelfTest"
                TST_CertRunCase "Test_EXCEL_UI_RunCertificationSelfTest", True

            Case "OwnershipCleanupChecks"
                TST_CertRunCase "Test_EXCEL_UI_RunOwnershipCleanupChecks", True

            Case "RegressionPack"
                TST_RunRegressionPack _
                    IncludeTitleBarTests:=True, _
                    CallerProc:="Certification.RegressionPack"

            Case "SnapshotIdentity"
                TST_CertRunCase "Test_EXCEL_UI_RunSnapshotIdentity", True

            Case "TitleBarSdiIdentity"
                Test_EXCEL_UI_RunTitleBarSdiIdentity

            Case "AchievedStateVerification"
                Test_EXCEL_UI_RunAchievedStateVerification

            Case "SelfTest.CaptureFailure"
                TST_CertSelfTestCaptureFailureUnit

            Case "SelfTest.FollowingUnit"
                TST_CertSelfTestFollowingUnit

            Case "SelfTest.ForcedFailure"
                TST_CertSelfTestForcedFailureUnit

            Case "SelfTest.InventoryGap"
                TST_CertSelfTestInventoryGapUnit

            Case "SelfTest.IsolatedChange"
                TST_CertSelfTestIsolatedChangeUnit

            Case Else
                Err.Raise _
                    TEST_CERT_ERR_BASE + 10, _
                    "TST_CertExecuteUnit", _
                    "unknown certification unit: " & UnitName

        End Select

'------------------------------------------------------------------------------
' RECORD PASS
'------------------------------------------------------------------------------
    'The unit completed without raising
        Passed = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Release a snapshot this unit created, on every path. The next unit would
    'otherwise refuse to run over it, and its failure would be this unit's.
        On Error Resume Next

        If Not HadSnapshot Then

            If UI_HasExcelUIStateSnapshot Then

                LeftSnapshot = True

                UI_ClearExcelUIStateSnapshot

                Detail = TST_CertAppendDetail(Detail, _
                    "left an EXCEL_UI snapshot behind; " & _
                    IIf(UI_HasExcelUIStateSnapshot, _
                        "it could not be released", _
                        "released before the next unit"))

            End If

        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the failure before anything else can clear Err
        Detail = CStr(Err.Number) & ": " & Err.Description

        Resume SafeExit

End Sub

Private Sub TST_CertSelfTestCaptureFailureUnit()

'
'------------------------------------------------------------------------------
'                             FAIL AFTER A CAPTURE
'------------------------------------------------------------------------------
' PURPOSE
'   Fail the way the first real-host certification run failed: an assertion
'   on a capture that reported failure, after that capture had created a
'   snapshot, with nothing on the path to release it.
'
' WHY THIS EXISTS
'   TST_Case_CertUnitIsolatesCaptureFailure needs a unit that fails in that
'   shape on demand. A capture fails only when the host refuses a read, which
'   cannot be provoked, so the active-frame pair seam forces the TitleBar
'   element to fail. The capture still completes and still leaves a snapshot,
'   exactly as a host refusal does.
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   - Raises the TST_AssertResultSuccess failure, on purpose.
'   - Leaves the snapshot behind, on purpose. Releasing it is the job of the
'     boundary under test.
'
' DEPENDENCIES
'   - UI_InternalInjectFramePairFault
'   - UI_CaptureExcelUIState_WithResult
'   - TST_AssertResultSuccess
'
' CALLED FROM
'   - TST_CertExecuteUnit
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_CertSelfTestCaptureFailureUnit"

    Dim OK              As Boolean  'Structured capture result
    Dim FailureCount    As Long     'Structured failure count
    Dim FailureList     As Variant  'Structured failure list

'------------------------------------------------------------------------------
' CAPTURE WITH AN INJECTED FAILURE
'------------------------------------------------------------------------------
    'The seam is one-shot and the capture resolves the frame pair once, so
    'exactly the TitleBar element fails
        UI_InternalInjectFramePairFault TEST_PAIR_FAULT_MISMATCH

        OK = UI_CaptureExcelUIState_WithResult( _
            FailureCount:=FailureCount, _
            FailureList:=FailureList)

    'Disarm in case the capture never reached the resolution
        UI_InternalInjectFramePairFault TEST_PAIR_FAULT_NONE

'------------------------------------------------------------------------------
' ASSERT AS THE CLEAN-SUCCESS CASE DOES
'------------------------------------------------------------------------------
    'Raises, carrying the failure list the capture returned
        TST_AssertResultSuccess _
            Succeeded:=OK, _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            AssertionName:=PROC_NAME & ".Result"

End Sub

Private Sub TST_CertSelfTestFollowingUnit()

'
'------------------------------------------------------------------------------
'                       STAND IN FOR THE FOLLOWING UNIT
'------------------------------------------------------------------------------
' PURPOSE
'   Stand in for the unit that runs after a failed one.
'
' WHY THIS EXISTS
'   The snapshot-identity and SDI identity units begin by refusing to run over
'   an existing snapshot, and that refusal is what turned one failed unit into
'   three. This unit applies the same refusal and nothing else, so it passes
'   exactly when a real following unit would get past its precondition,
'   without running a full destructive unit a second time.
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   - Raises when an explicit EXCEL_UI snapshot exists.
'
' CALLED FROM
'   - TST_CertExecuteUnit
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE PRECONDITIONS
'------------------------------------------------------------------------------
    'The refusal the destructive units apply before anything else
        If UI_HasExcelUIStateSnapshot Then
            Err.Raise _
                TEST_CERT_ERR_BASE + 30, _
                "TST_CertSelfTestFollowingUnit", _
                "an explicit EXCEL_UI snapshot already exists; clear or " & _
                "restore it before running this destructive test"
        End If

        TST_Log "TST_CertSelfTestFollowingUnit", "PASS", _
            "No snapshot was left for this unit to refuse"

End Sub

Private Sub TST_CertSelfTestForcedFailureUnit()

'
'------------------------------------------------------------------------------
'                           FAIL AS A MANDATORY UNIT
'------------------------------------------------------------------------------
' PURPOSE
'   Fail as a mandatory unit does, so that the failure can be seen to fail the
'   outer certification call.
'
' WHY THIS EXISTS
'   A failed mandatory unit must make Test_EXCEL_UI_RunReleaseCertification
'   fail observably with its error details, not only print a FAIL line (#42).
'   A real unit does not fail on demand, so the run fault
'   TEST_CERT_RUN_FAULT_UNIT runs this one in its place.
'
'   It runs its one case through TST_CertRunCase. The identifier is not in the
'   dispatcher, so the wrapper records the start, the dispatcher's refusal as
'   the failed status, and raises it, which is the path a failing case takes.
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   - Raises the dispatcher's refusal, on purpose.
'
' DEPENDENCIES
'   - TST_CertRunCase
'
' CALLED FROM
'   - TST_CertExecuteUnit
'
' HISTORY
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

        TST_CertRunCase "SelfTest.ForcedCase", True

End Sub

Private Sub TST_CertSelfTestInventoryGapUnit()

'
'------------------------------------------------------------------------------
'                      PASS WITH ONE EXPECTED CASE ABSENT
'------------------------------------------------------------------------------
' PURPOSE
'   Pass as a unit while one case that the run expects is never started, so
'   that the gap in the inventory can be seen to fail the outer certification
'   call on its own.
'
' WHY THIS EXISTS
'   An incomplete inventory is a different failure from a failed unit, and the
'   verdict must say so (#42). The run fault TEST_CERT_RUN_FAULT_INVENTORY
'   expects SelfTest.PresentCase and SelfTest.AbsentCase, and runs this unit,
'   which starts and passes only the first.
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - TST_CertCaseStart
'   - TST_CertCaseEnd
'
' CALLED FROM
'   - TST_CertExecuteUnit
'
' HISTORY
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

        TST_CertCaseStart "SelfTest.PresentCase"

        TST_CertCaseEnd "SelfTest.PresentCase", True, vbNullString

End Sub

Private Sub TST_CertSelfTestIsolatedChangeUnit()

'
'------------------------------------------------------------------------------
'                      ALTER THE HOST AS AN ISOLATED UNIT
'------------------------------------------------------------------------------
' PURPOSE
'   Alter the host the way an isolated unit may, and leave it altered.
'
' WHY THIS EXISTS
'   What an isolated unit leaves behind must be judged against the entry state
'   of the run, not against a state taken after the unit ran (#42). Inverting
'   Application.DisplayStatusBar stands in for the change a real isolated unit
'   can make, such as leaving another workbook active. The run fault
'   TEST_CERT_RUN_FAULT_ISOLATED runs this unit in place of the isolated units.
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   - Raises what the write raises.
'
' CALLED FROM
'   - TST_CertExecuteUnit
'
' HISTORY
'   2026-11-28 - Added (#42).
'
' UPDATED
'   2026-11-28
'------------------------------------------------------------------------------

        Application.DisplayStatusBar = Not Application.DisplayStatusBar

End Sub

'
'------------------------------------------------------------------------------
'
'                           MANDATORY CASE MANIFEST
'
'------------------------------------------------------------------------------
'

Private Function TST_CertManifestCase( _
    ByVal Index As Long, _
    ByRef UnitName As String, _
    ByRef CaseId As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                           LOOK UP A MANIFEST CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Register the mandatory cases of release certification, one per index, with
'   the unit each belongs to.
'
' WHY THIS EXISTS
'   Certification compares the cases that ran with the cases it expects. This
'   is where it learns what it expects. tools/certification-manifest.json is
'   the release contract this registry mirrors: the static gate fails when the
'   two differ, when a case is not dispatched or is dispatched twice, and when
'   a case is wired into a pack that the manifest does not list (#42).
'
' INPUTS
'   Index
'     1-based position in the manifest, in the order the cases run.
'
'   UnitName / CaseId
'     ByRef. Receive the unit and the stable identifier of the case.
'
' RETURNS
'   Boolean
'     TRUE when Index names a case; FALSE after the last one.
'
' BEHAVIOR
'   - Clears UnitName and CaseId and sets the result to FALSE.
'   - Looks Index up in a Select Case. Cases 1 and 2 are the two isolated
'     units, 3 to 49 belong to the RegressionPack unit, 50 to the
'     SnapshotIdentity unit, 51 to 61 to the TitleBarSdiIdentity unit and 62 to
'     69 to the AchievedStateVerification unit.
'   - For a listed Index it sets UnitName and CaseId and returns TRUE. Any
'     other Index leaves both empty and returns FALSE.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None
'
' NOTES
'   A case identifier is the name of the procedure that runs it. Version 1 of
'   the manifest names TST_Case_TitleBarSameHwndGenerationReuse where #42 named
'   TST_Case_TitleBarSameStyleHandleReuse: #32 replaced that case.
'
' CALLED FROM
'   - TST_CertLoadExpected
'
' HISTORY
'   2026-12-17 - Registers TST_Case_ScrollBarsKeepWorkbookTabs (#348).
'   2026-12-17 - Registers the four Ribbon restore policy cases (#44).
'   2026-12-13 - Registers TST_Case_WithResult_ListPublishFailure (#276).
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' LOOK UP THE CASE
'------------------------------------------------------------------------------
        UnitName = vbNullString
        CaseId = vbNullString
        TST_CertManifestCase = False

        Select Case Index

            Case 1
                UnitName = "CertificationSelfTest"
                CaseId = "Test_EXCEL_UI_RunCertificationSelfTest"

            Case 2
                UnitName = "OwnershipCleanupChecks"
                CaseId = "Test_EXCEL_UI_RunOwnershipCleanupChecks"

            Case 3
                UnitName = "RegressionPack"
                CaseId = "TST_Case_ShowAllBaseline"

            Case 4
                UnitName = "RegressionPack"
                CaseId = "TST_Case_SelectiveHide"

            Case 5
                UnitName = "RegressionPack"
                CaseId = "TST_Case_SelectiveShow"

            Case 6
                UnitName = "RegressionPack"
                CaseId = "TST_Case_NoOpLeaveUnchanged"

            Case 7
                UnitName = "RegressionPack"
                CaseId = "TST_Case_ScrollBarsKeepWorkbookTabs"

            Case 8
                UnitName = "RegressionPack"
                CaseId = "TST_Case_WithResult_AllSuccess"

            Case 9
                UnitName = "RegressionPack"
                CaseId = "TST_Case_WithResult_NoOpSuccess"

            Case 10
                UnitName = "RegressionPack"
                CaseId = "TST_Case_WithResult_SuccessWithoutFailureList"

            Case 11
                UnitName = "RegressionPack"
                CaseId = "TST_Case_WithResult_InvalidVisibility"

            Case 12
                UnitName = "RegressionPack"
                CaseId = "TST_Case_WithResult_ListPublishFailure"

            Case 13
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TargetScope_ActiveWindow"

            Case 14
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TargetScope_ActiveWorkbookWindows"

            Case 15
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TargetScope_InvalidValue"

            Case 16
                UnitName = "RegressionPack"
                CaseId = "TST_Case_ScreenUpdatingPreserved"

            Case 17
                UnitName = "RegressionPack"
                CaseId = "TST_Case_FailureAccumulatorDegradesSafely"

            Case 18
                UnitName = "RegressionPack"
                CaseId = "TST_Case_FirstFailureAllocationKeepsContract"

            Case 19
                UnitName = "RegressionPack"
                CaseId = "TST_Case_CertificationCleanupUsesBaseline"

            Case 20
                UnitName = "RegressionPack"
                CaseId = "TST_Case_CertBaselineMatchesUntouchedHost"

            Case 21
                UnitName = "RegressionPack"
                CaseId = "TST_Case_CertCleanupDetectsLeakedAndReplacedWindows"

            Case 22
                UnitName = "RegressionPack"
                CaseId = "TST_Case_CertCleanupDetectsPropertyDrift"

            Case 23
                UnitName = "RegressionPack"
                CaseId = "TST_Case_CertCleanupDetectsTitleBarMismatch"

            Case 24
                UnitName = "RegressionPack"
                CaseId = "TST_Case_CertCleanupHelperFailureIsFinding"

            Case 25
                UnitName = "RegressionPack"
                CaseId = "TST_Case_CertCleanupReportsQuietUpdateResidue"

            Case 26
                UnitName = "RegressionPack"
                CaseId = "TST_Case_CertRecordFailsClosed"

            Case 27
                UnitName = "RegressionPack"
                CaseId = "TST_Case_CertInventoryDetectsDrift"

            Case 28
                UnitName = "RegressionPack"
                CaseId = "TST_Case_SnapshotCaptureResultSuccess"

            Case 29
                UnitName = "RegressionPack"
                CaseId = "TST_Case_SnapshotResetResultSuccess"

            Case 30
                UnitName = "RegressionPack"
                CaseId = "TST_Case_SnapshotResetResultNoSnapshot"

            Case 31
                UnitName = "RegressionPack"
                CaseId = "TST_Case_SnapshotCapturePartialApplicationRead"

            Case 32
                UnitName = "RegressionPack"
                CaseId = "TST_Case_SnapshotLifecycle"

            Case 33
                UnitName = "RegressionPack"
                CaseId = "TST_Case_ResetWithoutSnapshot_NoOp"

            Case 34
                UnitName = "RegressionPack"
                CaseId = "TST_Case_DestructiveRunnersPreserveCallerSnapshot"

            Case 35
                UnitName = "RegressionPack"
                CaseId = "TST_Case_CertUnitIsolatesCaptureFailure"

            Case 36
                UnitName = "RegressionPack"
                CaseId = "TST_Case_QuietScopeOwnershipIsVerified"

            Case 37
                UnitName = "RegressionPack"
                CaseId = "TST_Case_ConvenienceWrappers"

            Case 38
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarRoundTrip"

            Case 39
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarOwnedBitPreservation"

            Case 40
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarShowRecoversWithoutBaseline"

            Case 41
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarShowRejectsCaptionlessBaseline"

            Case 42
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarVisibilityRequiresCompleteCaption"

            Case 43
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarShowRejectsPartialCaptionBaseline"

            Case 44
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarShowPublicPaths"

            Case 45
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarFrameRefreshDebtRetried"

            Case 46
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarStaleFrameEntryNotReused"

            Case 47
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarSameHwndGenerationReuse"

            Case 48
                UnitName = "RegressionPack"
                CaseId = "TST_Case_ActiveFramePairRefusesMismatch"

            Case 49
                UnitName = "RegressionPack"
                CaseId = "TST_Case_TitleBarApiErrorCapture"

            Case 50
                UnitName = "SnapshotIdentity"
                CaseId = "Test_EXCEL_UI_RunSnapshotIdentity"

            Case 51
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_TitleBarSdiRestoreTargetsCapturedFrame"

            Case 52
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_TitleBarCapturedFrameClosedIsReported"

            Case 53
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_RibbonRestoreRefusesOtherActiveWindow"

            Case 54
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_RibbonRestoreRefusesClosedWindow"

            Case 55
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_TitleBarPairRefusalLeavesFrameUntouched"

            Case 56
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_TitleBarClosedFrameReopenedIsRefused"

            Case 57
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_RibbonActivatePolicyRestoresCapturedWindow"

            Case 58
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_RibbonActivatePolicyRefusesClosedWindow"

            Case 59
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_RibbonActivatePolicyReportsEachFailure"

            Case 60
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_RibbonPolicyLeaveUnchangedAndInvalid"

            Case 61
                UnitName = "TitleBarSdiIdentity"
                CaseId = "TST_Case_RibbonActivatePolicyGuardsReentry"

            Case 62
                UnitName = "AchievedStateVerification"
                CaseId = "TST_Case_AchievedAppLevelState"

            Case 63
                UnitName = "AchievedStateVerification"
                CaseId = "TST_Case_AchievedWindowStateAllWindows"

            Case 64
                UnitName = "AchievedStateVerification"
                CaseId = "TST_Case_AchievedWindowStateActiveWindow"

            Case 65
                UnitName = "AchievedStateVerification"
                CaseId = "TST_Case_AchievedWindowStateActiveWorkbookWindows"

            Case 66
                UnitName = "AchievedStateVerification"
                CaseId = "TST_Case_AchievedTitleBarFrameState"

            Case 67
                UnitName = "AchievedStateVerification"
                CaseId = "TST_Case_AchievedRibbonOwningWindow"

            Case 68
                UnitName = "AchievedStateVerification"
                CaseId = "TST_Case_AchievedOutcomesAreDistinct"

            Case 69
                UnitName = "AchievedStateVerification"
                CaseId = "TST_Case_AchievedMismatchFailsTheUnit"

            Case Else
                Exit Function

        End Select

        TST_CertManifestCase = True

End Function

Private Sub TST_CertLoadExpected( _
    ByVal FaultKind As Long)
'
'------------------------------------------------------------------------------
'                           STORE THE EXPECTED CASES
'------------------------------------------------------------------------------
' PURPOSE
'   Store the cases the run expects in the certification record.
'
' WHY THIS EXISTS
'   The expected cases travel in the record they are compared with, so the
'   evidence lists both from one place and a case that cannot be stored fails
'   the run (#42).
'
' INPUTS
'   FaultKind
'     The run fault taken for this call. A run without one expects every case
'     of the manifest. A faulted run expects a synthetic inventory instead:
'     none for a forced cleanup failure, one case for a forced failed unit, one
'     for a forced isolated change, and two cases for a forced gap, of which
'     the run starts one.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Suppresses errors, because a case that cannot be stored flags the record
'     itself.
'   - A forced cleanup failure stores nothing. A forced failed unit stores
'     SelfTest.ForcedCase under SelfTest.ForcedFailure, and a forced isolated
'     change stores SelfTest.IsolatedCase under SelfTest.IsolatedChange. A
'     forced gap stores SelfTest.PresentCase and SelfTest.AbsentCase under
'     SelfTest.InventoryGap.
'   - With no fault, reads TST_CertManifestCase from index 1 until it returns
'     FALSE and stores each unit and case with TST_CertAddExpected.
'
' ERROR POLICY
'   - Does not raise. A case that cannot be stored flags the record, which
'     forces FAIL | INCOMPLETE.
'
' DEPENDENCIES
'   - TST_CertManifestCase
'   - TST_CertAddExpected
'
' NOTES
'   None
'
' CALLED FROM
'   - Test_EXCEL_UI_RunReleaseCertification
'
' HISTORY
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertLoadExpected"

    Dim Index       As Long     'Position in the manifest
    Dim UnitName    As String   'Unit of the case
    Dim CaseId      As String   'Identifier of the case

'------------------------------------------------------------------------------
' STORE EXPECTED CASES
'------------------------------------------------------------------------------
    'A failure to store is flagged by the record itself
        On Error Resume Next

        Select Case FaultKind

            Case TEST_CERT_RUN_FAULT_CLEANUP
            'No unit runs, so no case is expected

            Case TEST_CERT_RUN_FAULT_UNIT
                TST_CertAddExpected m_CertRecord, _
                    "SelfTest.ForcedFailure", "SelfTest.ForcedCase"

            Case TEST_CERT_RUN_FAULT_ISOLATED
                TST_CertAddExpected m_CertRecord, _
                    "SelfTest.IsolatedChange", "SelfTest.IsolatedCase"

            Case TEST_CERT_RUN_FAULT_INVENTORY
                TST_CertAddExpected m_CertRecord, _
                    "SelfTest.InventoryGap", "SelfTest.PresentCase"

                TST_CertAddExpected m_CertRecord, _
                    "SelfTest.InventoryGap", "SelfTest.AbsentCase"

            Case Else
                Index = 1

                Do While TST_CertManifestCase(Index, UnitName, CaseId)
                    TST_CertAddExpected m_CertRecord, UnitName, CaseId
                    Index = Index + 1
                Loop

        End Select

End Sub

Private Sub TST_CertDispatchCase( _
    ByVal CaseId As String, _
    ByVal IncludeTitleBarTests As Boolean)
'
'------------------------------------------------------------------------------
'                        DISPATCH A CASE BY IDENTIFIER
'------------------------------------------------------------------------------
' PURPOSE
'   Run one mandatory case by its stable identifier.
'
' WHY THIS EXISTS
'   The cases include Private procedures, so a name-based Application.Run would
'   fail silently or bind to the wrong project. An explicit Select Case is a
'   compile-time reference that cannot rot. It is the only place a case is run
'   by identifier, and the static gate holds its labels to the manifest: one
'   per case, none repeated, and each calling the procedure it names (#42).
'
' INPUTS
'   CaseId
'     Stable identifier of the case.
'
'   IncludeTitleBarTests
'     The title-bar switch of the pack, for the cases that take it.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Selects on CaseId, with one label for each case of the manifest.
'   - Calls the procedure the label names, passing IncludeTitleBarTests to the
'     cases that take it.
'   - Raises TEST_CERT_ERR_BASE + TST_CERT_ERR_UNKNOWN_CASE for any other
'     identifier.
'
' ERROR POLICY
'   - Raises the failure of the case, unchanged.
'   - Raises TEST_CERT_ERR_BASE + 11 for an identifier it does not dispatch.
'
' DEPENDENCIES
'   - The Test_EXCEL_UI_* runners and the TST_Case_* procedures of the suites,
'     one for each case the manifest lists
'
' NOTES
'   A case is added here, in TST_CertManifestCase and in
'   tools/certification-manifest.json together, because the static gate holds
'   the three to each other.
'
' CALLED FROM
'   - TST_CertRunCase
'
' HISTORY
'   2026-12-17 - Dispatches the four Ribbon restore policy cases (#44).
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DISPATCH CASE
'------------------------------------------------------------------------------
    'An unknown identifier is a defect in the registry, not a pass
        Select Case CaseId

            Case "Test_EXCEL_UI_RunCertificationSelfTest"
                Test_EXCEL_UI_RunCertificationSelfTest

            Case "Test_EXCEL_UI_RunOwnershipCleanupChecks"
                Test_EXCEL_UI_RunOwnershipCleanupChecks

            Case "TST_Case_ShowAllBaseline"
                TST_Case_ShowAllBaseline IncludeTitleBarTests

            Case "TST_Case_SelectiveHide"
                TST_Case_SelectiveHide IncludeTitleBarTests

            Case "TST_Case_SelectiveShow"
                TST_Case_SelectiveShow IncludeTitleBarTests

            Case "TST_Case_NoOpLeaveUnchanged"
                TST_Case_NoOpLeaveUnchanged IncludeTitleBarTests

            Case "TST_Case_ScrollBarsKeepWorkbookTabs"
                TST_Case_ScrollBarsKeepWorkbookTabs

            Case "TST_Case_WithResult_AllSuccess"
                TST_Case_WithResult_AllSuccess IncludeTitleBarTests

            Case "TST_Case_WithResult_NoOpSuccess"
                TST_Case_WithResult_NoOpSuccess IncludeTitleBarTests

            Case "TST_Case_WithResult_SuccessWithoutFailureList"
                TST_Case_WithResult_SuccessWithoutFailureList IncludeTitleBarTests

            Case "TST_Case_WithResult_InvalidVisibility"
                TST_Case_WithResult_InvalidVisibility

            Case "TST_Case_WithResult_ListPublishFailure"
                TST_Case_WithResult_ListPublishFailure

            Case "TST_Case_TargetScope_ActiveWindow"
                TST_Case_TargetScope_ActiveWindow

            Case "TST_Case_TargetScope_ActiveWorkbookWindows"
                TST_Case_TargetScope_ActiveWorkbookWindows

            Case "TST_Case_TargetScope_InvalidValue"
                TST_Case_TargetScope_InvalidValue

            Case "TST_Case_ScreenUpdatingPreserved"
                TST_Case_ScreenUpdatingPreserved

            Case "TST_Case_FailureAccumulatorDegradesSafely"
                TST_Case_FailureAccumulatorDegradesSafely

            Case "TST_Case_FirstFailureAllocationKeepsContract"
                TST_Case_FirstFailureAllocationKeepsContract

            Case "TST_Case_CertificationCleanupUsesBaseline"
                TST_Case_CertificationCleanupUsesBaseline

            Case "TST_Case_CertBaselineMatchesUntouchedHost"
                TST_Case_CertBaselineMatchesUntouchedHost

            Case "TST_Case_CertCleanupDetectsLeakedAndReplacedWindows"
                TST_Case_CertCleanupDetectsLeakedAndReplacedWindows

            Case "TST_Case_CertCleanupDetectsPropertyDrift"
                TST_Case_CertCleanupDetectsPropertyDrift

            Case "TST_Case_CertCleanupDetectsTitleBarMismatch"
                TST_Case_CertCleanupDetectsTitleBarMismatch

            Case "TST_Case_CertCleanupHelperFailureIsFinding"
                TST_Case_CertCleanupHelperFailureIsFinding

            Case "TST_Case_CertCleanupReportsQuietUpdateResidue"
                TST_Case_CertCleanupReportsQuietUpdateResidue

            Case "TST_Case_CertRecordFailsClosed"
                TST_Case_CertRecordFailsClosed

            Case "TST_Case_CertInventoryDetectsDrift"
                TST_Case_CertInventoryDetectsDrift

            Case "TST_Case_SnapshotCaptureResultSuccess"
                TST_Case_SnapshotCaptureResultSuccess IncludeTitleBarTests

            Case "TST_Case_SnapshotResetResultSuccess"
                TST_Case_SnapshotResetResultSuccess IncludeTitleBarTests

            Case "TST_Case_SnapshotResetResultNoSnapshot"
                TST_Case_SnapshotResetResultNoSnapshot IncludeTitleBarTests

            Case "TST_Case_SnapshotCapturePartialApplicationRead"
                TST_Case_SnapshotCapturePartialApplicationRead

            Case "TST_Case_SnapshotLifecycle"
                TST_Case_SnapshotLifecycle IncludeTitleBarTests

            Case "TST_Case_ResetWithoutSnapshot_NoOp"
                TST_Case_ResetWithoutSnapshot_NoOp IncludeTitleBarTests

            Case "TST_Case_DestructiveRunnersPreserveCallerSnapshot"
                TST_Case_DestructiveRunnersPreserveCallerSnapshot

            Case "TST_Case_CertUnitIsolatesCaptureFailure"
                TST_Case_CertUnitIsolatesCaptureFailure

            Case "TST_Case_QuietScopeOwnershipIsVerified"
                TST_Case_QuietScopeOwnershipIsVerified

            Case "TST_Case_ConvenienceWrappers"
                TST_Case_ConvenienceWrappers IncludeTitleBarTests

            Case "TST_Case_TitleBarRoundTrip"
                TST_Case_TitleBarRoundTrip

            Case "TST_Case_TitleBarOwnedBitPreservation"
                TST_Case_TitleBarOwnedBitPreservation

            Case "TST_Case_TitleBarShowRecoversWithoutBaseline"
                TST_Case_TitleBarShowRecoversWithoutBaseline

            Case "TST_Case_TitleBarShowRejectsCaptionlessBaseline"
                TST_Case_TitleBarShowRejectsCaptionlessBaseline

            Case "TST_Case_TitleBarVisibilityRequiresCompleteCaption"
                TST_Case_TitleBarVisibilityRequiresCompleteCaption

            Case "TST_Case_TitleBarShowRejectsPartialCaptionBaseline"
                TST_Case_TitleBarShowRejectsPartialCaptionBaseline

            Case "TST_Case_TitleBarShowPublicPaths"
                TST_Case_TitleBarShowPublicPaths

            Case "TST_Case_TitleBarFrameRefreshDebtRetried"
                TST_Case_TitleBarFrameRefreshDebtRetried

            Case "TST_Case_TitleBarStaleFrameEntryNotReused"
                TST_Case_TitleBarStaleFrameEntryNotReused

            Case "TST_Case_TitleBarSameHwndGenerationReuse"
                TST_Case_TitleBarSameHwndGenerationReuse

            Case "TST_Case_ActiveFramePairRefusesMismatch"
                TST_Case_ActiveFramePairRefusesMismatch

            Case "TST_Case_TitleBarApiErrorCapture"
                TST_Case_TitleBarApiErrorCapture

            Case "Test_EXCEL_UI_RunSnapshotIdentity"
                Test_EXCEL_UI_RunSnapshotIdentity

            Case "TST_Case_TitleBarSdiRestoreTargetsCapturedFrame"
                TST_Case_TitleBarSdiRestoreTargetsCapturedFrame

            Case "TST_Case_TitleBarCapturedFrameClosedIsReported"
                TST_Case_TitleBarCapturedFrameClosedIsReported

            Case "TST_Case_RibbonRestoreRefusesOtherActiveWindow"
                TST_Case_RibbonRestoreRefusesOtherActiveWindow

            Case "TST_Case_RibbonRestoreRefusesClosedWindow"
                TST_Case_RibbonRestoreRefusesClosedWindow

            Case "TST_Case_TitleBarPairRefusalLeavesFrameUntouched"
                TST_Case_TitleBarPairRefusalLeavesFrameUntouched

            Case "TST_Case_TitleBarClosedFrameReopenedIsRefused"
                TST_Case_TitleBarClosedFrameReopenedIsRefused

            Case "TST_Case_RibbonActivatePolicyRestoresCapturedWindow"
                TST_Case_RibbonActivatePolicyRestoresCapturedWindow

            Case "TST_Case_RibbonActivatePolicyRefusesClosedWindow"
                TST_Case_RibbonActivatePolicyRefusesClosedWindow

            Case "TST_Case_RibbonActivatePolicyReportsEachFailure"
                TST_Case_RibbonActivatePolicyReportsEachFailure

            Case "TST_Case_RibbonPolicyLeaveUnchangedAndInvalid"
                TST_Case_RibbonPolicyLeaveUnchangedAndInvalid
            Case "TST_Case_RibbonActivatePolicyGuardsReentry"
                TST_Case_RibbonActivatePolicyGuardsReentry

            Case "TST_Case_AchievedAppLevelState"
                TST_Case_AchievedAppLevelState

            Case "TST_Case_AchievedWindowStateAllWindows"
                TST_Case_AchievedWindowStateAllWindows

            Case "TST_Case_AchievedWindowStateActiveWindow"
                TST_Case_AchievedWindowStateActiveWindow

            Case "TST_Case_AchievedWindowStateActiveWorkbookWindows"
                TST_Case_AchievedWindowStateActiveWorkbookWindows

            Case "TST_Case_AchievedTitleBarFrameState"
                TST_Case_AchievedTitleBarFrameState

            Case "TST_Case_AchievedRibbonOwningWindow"
                TST_Case_AchievedRibbonOwningWindow

            Case "TST_Case_AchievedOutcomesAreDistinct"
                TST_Case_AchievedOutcomesAreDistinct

            Case "TST_Case_AchievedMismatchFailsTheUnit"
                TST_Case_AchievedMismatchFailsTheUnit

            Case Else
                Err.Raise _
                    TEST_CERT_ERR_BASE + TST_CERT_ERR_UNKNOWN_CASE, _
                    "TST_CertDispatchCase", _
                    "unknown certification case: " & CaseId

        End Select

End Sub

Public Sub TST_CertRunCase( _
    ByVal CaseId As String, _
    ByVal IncludeTitleBarTests As Boolean)
'
'------------------------------------------------------------------------------
'                           RUN AND RECORD ONE CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Run one mandatory case and record its start and its one terminal status
'   under its stable identifier.
'
' WHY THIS EXISTS
'   A case that is dispatched but never recorded cannot be told apart from a
'   case that never ran. Every mandatory case runs through here, so a case
'   cannot report PASS without a start and one terminal status in the record
'   (#42).
'
' INPUTS
'   CaseId
'     Stable identifier of the case, which TST_CertDispatchCase dispatches.
'
'   IncludeTitleBarTests
'     The title-bar switch of the pack.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - While no certification is active, runs the case and records nothing, so
'     the legacy runners and the interactive packs behave as they did.
'   - While one is active, records the start, runs the case, and records PASS;
'     when the case raises, records FAIL with the failure text and raises the
'     same error, unchanged.
'
' ERROR POLICY
'   - Raises the failure of the case with its number, source and description,
'     after the status is recorded.
'
' DEPENDENCIES
'   - TST_CertDispatchCase
'   - TST_CertCaseStart
'   - TST_CertCaseEnd
'
' NOTES
'   Public so that the other test modules, such as M_EXCEL_UI_TEST_TITLEBAR,
'   can run their cases through it.
'
' CALLED FROM
'   - TST_RunRegressionPack
'   - TST_CertExecuteUnit
'   - Test_EXCEL_UI_RunTitleBarSdiIdentity
'   - TST_CertSelfTestForcedFailureUnit
'
' HISTORY
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertRunCase"

    Dim FailNumber      As Long     'Error number of a failed case
    Dim FailSource      As String   'Error source of a failed case
    Dim FailDescription As String   'Error text of a failed case

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Outside a certification run the case behaves exactly as it always did
        If Not m_CertActive Then
            TST_CertDispatchCase CaseId, IncludeTitleBarTests
            Exit Sub
        End If

    'Record the start of the case, then arm the handler for the run
        TST_CertCaseStart CaseId

        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RUN AND RECORD STATUS
'------------------------------------------------------------------------------
        TST_CertDispatchCase CaseId, IncludeTitleBarTests

        On Error GoTo 0

        TST_CertCaseEnd CaseId, True, vbNullString

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture every error field BEFORE calling anything, then disable the
    'handler so that the raise below leaves this procedure
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description

        On Error GoTo 0

        TST_CertCaseEnd CaseId, False, CStr(FailNumber) & ": " & FailDescription

    'Re-raise from the captured values, so the failure keeps its identity
        Err.Raise FailNumber, FailSource, FailDescription

End Sub

'
'------------------------------------------------------------------------------
'
'                        CERTIFICATION CLEANUP BASELINE
'
'------------------------------------------------------------------------------
'

Private Function TST_CertCaptureBaseline( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord) _
    As Boolean
'
'------------------------------------------------------------------------------
'                          CAPTURE THE HOST BASELINE
'------------------------------------------------------------------------------
' PURPOSE
'   Capture the certification-owned baseline of the Excel host, which cleanup
'   judges the exit state against.
'
' WHY THIS EXISTS
'   Cleanup compared four conditions, so a leaked window, a replaced window or
'   an altered status bar, scroll bar, formula bar, heading, tab, gridline or
'   title bar could coexist with cleanup=OK (#35). The baseline is independent
'   of UI_CaptureExcelUIState: testing the component with its own snapshot
'   would repeat its implementation assumptions, and would collide with the
'   no-snapshot precondition.
'
'   It shares no mutable state with the production snapshot subsystem. It
'   lives in the caller's variable, reads the host through the harness helpers,
'   and touches the production modules only through the read-only
'   UI_InternalTryReadFrameState seam.
'
' INPUTS
'   Base
'     ByRef. Receives the baseline. It is cleared first.
'
'   Rec
'     ByRef. The record that receives a finding for a stage that raised and an
'     unverified entry for every surface that cannot be compared.
'
' RETURNS
'   Boolean
'     TRUE  => every stage ran to its end; Base.Captured is TRUE.
'     FALSE => a stage raised; Base.Captured is FALSE, Rec holds a finding for
'              it, and cleanup cannot be proved.
'
' BEHAVIOR
'   - Retains every Window present on entry by object, with its hWnd, caption,
'     Headings, WorkbookTabs and Gridlines, title-bar style and frame-registry
'     state.
'   - Records Workbooks.Count, Application.Windows.Count, the four
'     application-level properties, and the active window.
'   - Reads the Ribbon with the active window as its owner.
'   - Names every surface it could not read or address as unverified, and the
'     two scopes that no read can widen: the Ribbon of any other window, and
'     the frame-registry entries of windows opened during the run.
'
' ERROR POLICY
'   - Does not raise. A failure is a finding, never a clean baseline.
'
' DEPENDENCIES
'   - TST_CertCaptureCounts
'   - TST_CertCaptureAppProps
'   - TST_CertCaptureWindows
'   - TST_CertCaptureActive
'   - TST_CertCaptureRibbon
'   - TST_CertAddUnverified
'
' NOTES
'   Base is overwritten with an unwritten tCertBaseline first, so a second
'   capture into the same variable starts from nothing. The stages run in a
'   fixed order, because the active-window and Ribbon stages read what the
'   earlier stages stored.
'
' CALLED FROM
'   - Test_EXCEL_UI_RunReleaseCertification
'   - the cleanup regression cases
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCaptureBaseline"

    Dim Blank       As tCertBaseline    'Never written: the cleared value
    Dim Complete    As Boolean          'TRUE while every stage completed
    Dim StageDone   As Boolean          'Outcome of the stage just run

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        TST_CertCaptureBaseline = False

        Base = Blank
        Complete = True

'------------------------------------------------------------------------------
' CAPTURE STAGES
'------------------------------------------------------------------------------
    'Every stage runs, so one report names every surface that failed
        StageDone = TST_CertCaptureCounts(Base, Rec)
        Complete = Complete And StageDone

        StageDone = TST_CertCaptureAppProps(Base, Rec)
        Complete = Complete And StageDone

        StageDone = TST_CertCaptureWindows(Base, Rec)
        Complete = Complete And StageDone

        StageDone = TST_CertCaptureActive(Base, Rec)
        Complete = Complete And StageDone

        StageDone = TST_CertCaptureRibbon(Base, Rec)
        Complete = Complete And StageDone

'------------------------------------------------------------------------------
' NAME WHAT NO READ CAN COVER
'------------------------------------------------------------------------------
    'Stated on every run, so a clean verdict says what it excludes
        TST_CertAddUnverified Rec, "ribbon.scope", _
            "the Ribbon is per window and every read acts on the active " & _
            "window, so only the Ribbon of the entry active window is " & _
            "compared, and only while that window is active again on exit; " & _
            "the Ribbon of any other window is not verified"

        TST_CertAddUnverified Rec, "frameRegistry.scope", _
            "frame refresh debt and component ownership are compared for the " & _
            "windows present on entry; the read-only seam cannot enumerate " & _
            "the registry entries of windows opened and closed during the run"

'------------------------------------------------------------------------------
' PUBLISH
'------------------------------------------------------------------------------
        Base.Captured = Complete

        TST_CertCaptureBaseline = Complete

End Function

Private Function TST_CertCaptureCounts( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord) _
    As Boolean
'
'------------------------------------------------------------------------------
'                      CAPTURE WORKBOOK AND WINDOW COUNTS
'------------------------------------------------------------------------------
' PURPOSE
'   Record Workbooks.Count and Application.Windows.Count on entry.
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline to fill and the record to report a failure to.
'
' RETURNS
'   Boolean
'     TRUE when both counts were read; otherwise FALSE with a finding.
'
' ERROR POLICY
'   - Does not raise.
'
' CALLED FROM
'   - TST_CertCaptureBaseline
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCaptureCounts"

    Dim Msg As String   'Diagnostic from an error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' CAPTURE
'------------------------------------------------------------------------------
        TST_CertCaptureCounts = False

        Base.BookCount = Application.Workbooks.Count
        Base.WindowCount = Application.Windows.Count

        TST_CertCaptureCounts = True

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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "baseline.counts", _
            "the workbook and window counts could not be read on entry | " & Msg

        TST_CertCaptureCounts = False

        Resume SafeExit

End Function

Private Function TST_CertCaptureAppProps( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord) _
    As Boolean
'
'------------------------------------------------------------------------------
'                        CAPTURE APPLICATION PROPERTIES
'------------------------------------------------------------------------------
' PURPOSE
'   Record the four application-level properties the component manages on
'   entry.
'
' WHY THIS EXISTS
'   Cleanup compares the application properties with their value on entry
'   (#35). This stage holds those values, one property at a time, so that a
'   property that cannot be read is named as unverified without stopping the
'   others.
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline to fill and the record to report to.
'
' RETURNS
'   Boolean
'     TRUE when the stage ran to its end; a property that cannot be read is
'     named as unverified, not as a failure.
'
' BEHAVIOR
'   - Reads each of the TST_CERT_APP_COUNT properties of Application by name,
'     through TST_CertReadProp.
'   - Stores a value that was read in Base.AppKnown and Base.AppValue.
'   - Names a property that could not be read as unverified, with the reason.
'   - Returns TRUE after the last property. An error raised on the way is a
'     baseline.appProperties finding, and the result is FALSE.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - TST_CertReadProp
'
' NOTES
'   None
'
' CALLED FROM
'   - TST_CertCaptureBaseline
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCaptureAppProps"

    Dim PropIdx     As Long     'Cursor over the properties
    Dim PropValue   As Boolean  'Value read
    Dim Msg         As String   'Diagnostic from a read or error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' CAPTURE
'------------------------------------------------------------------------------
        TST_CertCaptureAppProps = False

        For PropIdx = 1 To TST_CERT_APP_COUNT

            If TST_CertReadProp(Application, TST_CertAppPropName(PropIdx), _
                PropValue, Msg) Then

                Base.AppKnown(PropIdx) = True
                Base.AppValue(PropIdx) = PropValue

            Else

                TST_CertAddUnverified Rec, _
                    "app." & TST_CertAppPropName(PropIdx) & ".entry", _
                    "Application." & TST_CertAppPropName(PropIdx) & _
                    " could not be read on entry, so it is not compared | " & Msg

            End If

        Next PropIdx

        TST_CertCaptureAppProps = True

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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "baseline.appProperties", _
            "the application properties could not be captured on entry | " & Msg

        TST_CertCaptureAppProps = False

        Resume SafeExit

End Function

Private Function TST_CertCaptureWindows( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord) _
    As Boolean
'
'------------------------------------------------------------------------------
'                          CAPTURE THE ENTRY WINDOWS
'------------------------------------------------------------------------------
' PURPOSE
'   Retain every Window present on entry and record its managed state.
'
' WHY THIS EXISTS
'   A window count cannot tell a closed window that another replaced from an
'   untouched one. Retaining the Window object proves, on exit, that the same
'   window still responds; its hWnd, read from that same object, names the
'   frame that carries its title bar (#45).
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline to fill and the record to report to.
'
' RETURNS
'   Boolean
'     TRUE when the stage ran to its end; a value that cannot be read is named
'     as unverified, not as a failure.
'
' BEHAVIOR
'   - Records, per window: the object, a caption label, hWnd, Headings,
'     WorkbookTabs, Gridlines, the complete GWL_STYLE, and the frame-registry
'     fields (refresh pending, component hidden).
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - TST_CertTryReadHwnd
'   - TST_CertReadProp
'   - TST_TryGetWindowStyle
'   - UI_InternalTryReadFrameState
'
' NOTES
'   The frame registry also holds the owned bits, the written bits and whether
'   a baseline exists. They are read and not kept: only the refresh debt and
'   the component-hidden flag are compared.
'
' CALLED FROM
'   - TST_CertCaptureBaseline
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCaptureWindows"

    Dim WinIdx          As Long     'Cursor over the windows
    Dim PropIdx         As Long     'Cursor over the window properties
    Dim TargetWindow    As Object   'Window being captured
    Dim PropValue       As Boolean  'Property value read
    Dim Label           As String   'Diagnostic label of the window
    Dim Msg             As String   'Diagnostic from a read or error

    Dim HasBaseline As Boolean  'Registry field, not compared
    Dim HiddenNow   As Boolean  'Registry: component hid the frame
    Dim PendingNow  As Boolean  'Registry: frame refresh owed

#If VBA7 Then
    Dim StyleValue  As LongPtr  'GWL_STYLE read
    Dim OwnedBits   As LongPtr  'Registry field, not compared
    Dim WrittenBits As LongPtr  'Registry field, not compared
#Else
    Dim StyleValue  As Long 'GWL_STYLE read
    Dim OwnedBits   As Long 'Registry field, not compared
    Dim WrittenBits As Long 'Registry field, not compared
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

        TST_CertCaptureWindows = False

    'No window, nothing to retain
        If Base.WindowCount < 1 Then
            TST_CertCaptureWindows = True
            GoTo SafeExit
        End If

        ReDim Base.Win(1 To Base.WindowCount)
        ReDim Base.WinLabel(1 To Base.WindowCount)
        ReDim Base.WinHwnd(1 To Base.WindowCount)
        ReDim Base.WinHwndKnown(1 To Base.WindowCount)
        ReDim Base.WinPropKnown(1 To Base.WindowCount, 1 To TST_CERT_WINPROP_COUNT)
        ReDim Base.WinPropValue(1 To Base.WindowCount, 1 To TST_CERT_WINPROP_COUNT)
        ReDim Base.WinStyle(1 To Base.WindowCount)
        ReDim Base.WinTitleKnown(1 To Base.WindowCount)
        ReDim Base.WinRegFound(1 To Base.WindowCount)
        ReDim Base.WinRegRefresh(1 To Base.WindowCount)
        ReDim Base.WinRegHidden(1 To Base.WindowCount)

'------------------------------------------------------------------------------
' CAPTURE EACH WINDOW
'------------------------------------------------------------------------------
        For WinIdx = 1 To Base.WindowCount

            Set TargetWindow = Application.Windows(WinIdx)
            Set Base.Win(WinIdx) = TargetWindow

            Label = TST_CertWindowLabel(TargetWindow, WinIdx)
            Base.WinLabel(WinIdx) = Label

        'The frame handle, read from the same object
            If TST_CertTryReadHwnd(TargetWindow, Base.WinHwnd(WinIdx), Msg) Then
                Base.WinHwndKnown(WinIdx) = True
            Else
                TST_CertAddUnverified Rec, "window.hWnd.entry", _
                    "entry " & Label & " hWnd could not be read, so its title " & _
                    "bar and frame state are not compared | " & Msg
            End If

        'The window-level properties
            For PropIdx = 1 To TST_CERT_WINPROP_COUNT

                If TST_CertReadProp(TargetWindow, _
                    TST_CertWindowPropName(PropIdx), PropValue, Msg) Then

                    Base.WinPropKnown(WinIdx, PropIdx) = True
                    Base.WinPropValue(WinIdx, PropIdx) = PropValue

                Else

                    TST_CertAddUnverified Rec, _
                        "window." & TST_CertWindowPropName(PropIdx) & ".entry", _
                        "entry " & Label & " " & _
                        TST_CertWindowPropName(PropIdx) & _
                        " could not be read, so it is not compared | " & Msg

                End If

            Next PropIdx

        'The frame style and the registry state need the handle
            If Base.WinHwndKnown(WinIdx) Then

                If TST_TryGetWindowStyle(Base.WinHwnd(WinIdx), StyleValue, Msg) Then
                    Base.WinTitleKnown(WinIdx) = True
                    Base.WinStyle(WinIdx) = StyleValue
                Else
                    TST_CertAddUnverified Rec, "titleBar.entry", _
                        "entry " & Label & " frame style could not be read, " & _
                        "so its title bar is not compared | " & Msg
                End If

                Base.WinRegFound(WinIdx) = UI_InternalTryReadFrameState( _
                    Base.WinHwnd(WinIdx), OwnedBits, HasBaseline, _
                    HiddenNow, PendingNow, WrittenBits)

                Base.WinRegHidden(WinIdx) = HiddenNow
                Base.WinRegRefresh(WinIdx) = PendingNow

            End If

        Next WinIdx

        TST_CertCaptureWindows = True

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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "baseline.windows", _
            "the windows could not be captured on entry | " & Msg

        TST_CertCaptureWindows = False

        Resume SafeExit

End Function

Private Function TST_CertCaptureActive( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord) _
    As Boolean
'
'------------------------------------------------------------------------------
'                          CAPTURE THE ACTIVE WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Record which retained window was active on entry.
'
' WHY THIS EXISTS
'   Windows are compared by handle, not with Is: Excel returns a new wrapper
'   from every read of Application.ActiveWindow, so two reads of the same
'   window are not Is-equal on a real host. The handle read from the object,
'   matched to a retained window, is the identity.
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline to fill and the record to report to.
'
' RETURNS
'   Boolean
'     TRUE when the stage ran to its end; an active window that cannot be
'     identified is named as unverified, not as a failure.
'
' BEHAVIOR
'   - Reads Application.ActiveWindow. When there is none, names the active
'     window as unverified.
'   - Reads its hWnd with TST_CertTryReadHwnd. When that fails, names it as
'     unverified.
'   - Stores the hWnd in Base.ActiveHwnd and looks for it among the retained
'     windows; the first match sets Base.ActiveIndex.
'   - Sets Base.ActiveKnown when a window matched. Otherwise names the active
'     window as unverified.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - TST_CertTryReadHwnd
'
' NOTES
'   Reads Base.WindowCount, Base.WinHwnd and Base.WinHwndKnown, so it runs
'   after TST_CertCaptureWindows.
'
' CALLED FROM
'   - TST_CertCaptureBaseline
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCaptureActive"

    Dim WinIdx      As Long     'Cursor over the retained windows
    Dim ActiveWin   As Object   'The active window
    Dim Msg         As String   'Diagnostic from a read or error

#If VBA7 Then
    Dim ActiveHwnd  As LongPtr  'Handle of the active window
#Else
    Dim ActiveHwnd  As Long 'Handle of the active window
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' CAPTURE
'------------------------------------------------------------------------------
        TST_CertCaptureActive = False

        Set ActiveWin = Application.ActiveWindow

        If ActiveWin Is Nothing Then

            TST_CertAddUnverified Rec, "activeWindow.entry", _
                "no window was active on entry, so the active window is " & _
                "not compared"

        ElseIf Not TST_CertTryReadHwnd(ActiveWin, ActiveHwnd, Msg) Then

            TST_CertAddUnverified Rec, "activeWindow.entry", _
                "the active window's hWnd could not be read on entry, so " & _
                "the active window is not compared | " & Msg

        Else

            Base.ActiveHwnd = ActiveHwnd

            For WinIdx = 1 To Base.WindowCount

                If Base.WinHwndKnown(WinIdx) Then
                    If Base.WinHwnd(WinIdx) = ActiveHwnd Then
                        Base.ActiveIndex = WinIdx
                        Exit For
                    End If
                End If

            Next WinIdx

            If Base.ActiveIndex = 0 Then
                TST_CertAddUnverified Rec, "activeWindow.entry", _
                    "the active window's hWnd is not that of any window in " & _
                    "Application.Windows, so the active window is not compared"
            Else
                Base.ActiveKnown = True
            End If

        End If

        TST_CertCaptureActive = True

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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "baseline.activeWindow", _
            "the active window could not be captured on entry | " & Msg

        TST_CertCaptureActive = False

        Resume SafeExit

End Function

Private Function TST_CertCaptureRibbon( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord) _
    As Boolean
'
'------------------------------------------------------------------------------
'                           CAPTURE THE RIBBON STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Record the Ribbon of the entry active window, when that window can be
'   identified as its owner.
'
' WHY THIS EXISTS
'   The Ribbon is per window and every mechanism that reads it acts on the
'   active window and accepts no target. A value is therefore attributable only
'   to the window that was active when it was read, and only if that window did
'   not change during the read.
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline to fill and the record to report to.
'
' RETURNS
'   Boolean
'     TRUE when the stage ran to its end; a Ribbon that cannot be attributed
'     is named as unverified, not as a failure.
'
' BEHAVIOR
'   - Names the Ribbon as unverified when no active window was identified on
'     entry (Base.ActiveKnown is FALSE).
'   - Reads the Ribbon visibility with TST_TryGetRibbonVisible. When that
'     fails, names the Ribbon as unverified.
'   - Reads the active window and its hWnd again, and accepts the value only
'     when that hWnd is still Base.ActiveHwnd. Otherwise names the Ribbon as
'     unverified, with the reason.
'   - Stores Base.RibbonKnown and Base.RibbonVisible for an accepted value.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - TST_TryGetRibbonVisible
'   - TST_CertTryReadHwnd
'
' NOTES
'   Reads Base.ActiveKnown and Base.ActiveHwnd, so it runs after
'   TST_CertCaptureActive.
'
' CALLED FROM
'   - TST_CertCaptureBaseline
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCaptureRibbon"

    Dim RibbonValue As Boolean  'Ribbon visibility read
    Dim ActiveWin   As Object   'The active window after the read
    Dim Msg         As String   'Diagnostic from a read or error

#If VBA7 Then
    Dim HwndAfter   As LongPtr  'Active handle after the read
#Else
    Dim HwndAfter   As Long 'Active handle after the read
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' CAPTURE
'------------------------------------------------------------------------------
        TST_CertCaptureRibbon = False

        If Not Base.ActiveKnown Then

            TST_CertAddUnverified Rec, "ribbon.entry", _
                "no identified window owned the Ribbon on entry, so it is " & _
                "not compared"

        ElseIf Not TST_TryGetRibbonVisible(RibbonValue, Msg) Then

            TST_CertAddUnverified Rec, "ribbon.entry", _
                "the Ribbon could not be read on entry, so it is not " & _
                "compared | " & Msg

        Else

        'The owner must be the same window after the read as before it
            Set ActiveWin = Application.ActiveWindow

            If ActiveWin Is Nothing Then
                Msg = "no window was active after the read"
            ElseIf Not TST_CertTryReadHwnd(ActiveWin, HwndAfter, Msg) Then
                Msg = "the active hWnd could not be read after the read | " & Msg
            ElseIf HwndAfter <> Base.ActiveHwnd Then
                Msg = "the active window changed while the Ribbon was read"
            Else
                Msg = vbNullString
            End If

            If Len(Msg) = 0 Then
                Base.RibbonKnown = True
                Base.RibbonVisible = RibbonValue
            Else
                TST_CertAddUnverified Rec, "ribbon.entry", _
                    "the Ribbon cannot be attributed to the entry active " & _
                    "window, so it is not compared | " & Msg
            End If

        End If

        TST_CertCaptureRibbon = True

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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "baseline.ribbon", _
            "the Ribbon could not be captured on entry | " & Msg

        TST_CertCaptureRibbon = False

        Resume SafeExit

End Function

Private Function TST_CertEvaluateCleanup( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord) _
    As Boolean
'
'------------------------------------------------------------------------------
'                   COMPARE THE EXIT STATE WITH THE BASELINE
'------------------------------------------------------------------------------
' PURPOSE
'   Compare the exit state of the host with the entry baseline, and record
'   every difference as a finding.
'
' WHY THIS EXISTS
'   Every check compares the exit state with the state observed on ENTRY, never
'   with an assumed ideal. Requiring ScreenUpdating to be True reported a false
'   failure for any run started from within a quiet-update scope, where
'   restoring the suppressed value it found is correct behavior rather than
'   leakage.
'
'   A counter that fires when nothing is wrong is a counter a reader learns to
'   discount, which defeats the verdict from the opposite direction to a missed
'   failure. A comparison that fails to run must not look like one that found
'   nothing either, so a stage that raises is itself a finding (#35).
'
' INPUTS
'   Base
'     ByRef. The baseline captured on entry.
'
'   Rec
'     ByRef. The record that receives every finding, every unverified surface
'     named on exit, and the count of comparisons completed.
'
' RETURNS
'   Boolean
'     True  => this call added no finding and the record stored all it was
'              given.
'     False => at least one difference or failed comparison was recorded.
'
' BEHAVIOR
'   - Compares, in a fixed order: the snapshot slot, the workbook and window
'     counts, the application properties, every entry window (identity,
'     properties, title bar, frame registry) and every window that was not
'     there on entry, the active window, and the Ribbon.
'   - Runs every stage, so one run reports every way cleanup failed.
'   - Reports the snapshot check absolutely, because a snapshot is rejected as a
'     precondition rather than preserved.
'   - Changes nothing in the host. Recovery is a separate, test-owned step.
'
' ERROR POLICY
'   - Does not raise. Each stage has its own handler, which records the error
'     as a finding.
'
' DEPENDENCIES
'   - TST_CertCmpSnapshot
'   - TST_CertCmpCounts
'   - TST_CertCmpAppProps
'   - TST_CertCmpWindows
'   - TST_CertCmpActive
'   - TST_CertCmpRibbon
'
' NOTES
'   The result is relative to the findings Rec held on entry: findings added
'   earlier do not make this call return FALSE, but a record that failed to
'   store an entry does.
'
' CALLED FROM
'   - Test_EXCEL_UI_RunReleaseCertification
'   - the cleanup regression cases
'
' HISTORY
'   2026-11-18 - Compares the retained entry windows, every managed property,
'                the title bar and the frame registry, and records findings
'                instead of joining text (#35).
'   2026-08-21
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertEvaluateCleanup"

    Dim FindingsBefore  As Long 'Findings before this call

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        FindingsBefore = Rec.FindingCount

'------------------------------------------------------------------------------
' COMPARE AGAINST ENTRY STATE
'------------------------------------------------------------------------------
    'A baseline that is not complete cannot prove anything, so the comparison
    'is replaced by a finding. The snapshot check needs no baseline.
        TST_CertCmpSnapshot Rec

        If Base.Captured Then

            TST_CertCmpCounts Base, Rec
            TST_CertCmpAppProps Base, Rec
            TST_CertCmpWindows Base, Rec
            TST_CertCmpActive Base, Rec
            TST_CertCmpRibbon Base, Rec

        Else

            TST_CertAddFinding Rec, "baseline.unavailable", _
                "the entry baseline was not captured completely, so the " & _
                "exit state cannot be proved equal to it"

        End If

        TST_CertEvaluateCleanup = _
            (Rec.FindingCount = FindingsBefore) And Not Rec.RecordFailed

End Function

Private Sub TST_CertCmpSnapshot( _
    ByRef Rec As tCertRecord)
'
'------------------------------------------------------------------------------
'                          CHECK FOR A LEFT SNAPSHOT
'------------------------------------------------------------------------------
' PURPOSE
'   Report an EXCEL_UI snapshot left in the snapshot slot.
'
' WHY THIS EXISTS
'   A snapshot is rejected on entry rather than preserved, so any snapshot on
'   exit was left by the run itself.
'
' INPUTS
'   Rec
'     ByRef. The record that receives the finding.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - UI_HasExcelUIStateSnapshot
'
' CALLED FROM
'   - TST_CertEvaluateCleanup
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCmpSnapshot"

    Dim Msg As String   'Diagnostic from an error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        TST_CertCountCheck Rec

        If UI_HasExcelUIStateSnapshot Then
            TST_CertAddFinding Rec, "snapshot.leftBehind", _
                "an EXCEL_UI snapshot was left behind"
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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "cleanup.snapshot", _
            "the snapshot comparison raised | " & Msg

        Resume SafeExit

End Sub

Private Sub TST_CertCmpCounts( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord)
'
'------------------------------------------------------------------------------
'                      COMPARE WORKBOOK AND WINDOW COUNTS
'------------------------------------------------------------------------------
' PURPOSE
'   Compare Workbooks.Count and Application.Windows.Count with their entry
'   values.
'
' WHY THIS EXISTS
'   The counts catch what identity cannot name: a workbook or window the run
'   added or removed. They do not catch a substitution that keeps the count,
'   which is why the windows are compared by identity as well.
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline and the record that receives the findings.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads Application.Workbooks.Count and counts the comparison.
'   - Records workbooks.count when it differs from Base.BookCount.
'   - Reads Application.Windows.Count and counts the comparison.
'   - Records windows.count when it differs from Base.WindowCount.
'   - An error raised on the way is a cleanup.counts finding.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - Application.Workbooks.Count
'   - Application.Windows.Count
'   - TST_CertCountCheck
'   - TST_CertAddFinding
'   - TST_BuildRuntimeErrorText
'
' NOTES
'   None
'
' CALLED FROM
'   - TST_CertEvaluateCleanup
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCmpCounts"

    Dim CountNow    As Long     'Count read on exit
    Dim Msg         As String   'Diagnostic from an error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        CountNow = Application.Workbooks.Count
        TST_CertCountCheck Rec

        If CountNow <> Base.BookCount Then
            TST_CertAddFinding Rec, "workbooks.count", _
                "workbook count changed from " & CStr(Base.BookCount) & _
                " to " & CStr(CountNow)
        End If

        CountNow = Application.Windows.Count
        TST_CertCountCheck Rec

        If CountNow <> Base.WindowCount Then
            TST_CertAddFinding Rec, "windows.count", _
                "window count changed from " & CStr(Base.WindowCount) & _
                " to " & CStr(CountNow)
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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "cleanup.counts", _
            "the count comparison raised | " & Msg

        Resume SafeExit

End Sub

Private Sub TST_CertCmpAppProps( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord)
'
'------------------------------------------------------------------------------
'                        COMPARE APPLICATION PROPERTIES
'------------------------------------------------------------------------------
' PURPOSE
'   Compare DisplayStatusBar, DisplayScrollBars, DisplayFormulaBar and
'   ScreenUpdating with their entry values.
'
' WHY THIS EXISTS
'   These are the application-level elements the component manages. A property
'   left altered is a finding that names both values, so a real leak can be
'   diagnosed from the evidence file alone.
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline and the record that receives the findings.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - A property read on entry and not on exit is a finding. One not read on
'     entry was named as unverified when the baseline was captured.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - TST_CertReadProp
'
' NOTES
'   None
'
' CALLED FROM
'   - TST_CertEvaluateCleanup
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCmpAppProps"

    Dim PropIdx As Long     'Cursor over the properties
    Dim PropNow As Boolean  'Value read on exit
    Dim Msg     As String   'Diagnostic from a read or error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        For PropIdx = 1 To TST_CERT_APP_COUNT

            If Base.AppKnown(PropIdx) Then

                If TST_CertReadProp(Application, _
                    TST_CertAppPropName(PropIdx), PropNow, Msg) Then

                    TST_CertCountCheck Rec

                    If PropNow <> Base.AppValue(PropIdx) Then
                        TST_CertAddFinding Rec, _
                            "app." & TST_CertAppPropName(PropIdx), _
                            TST_CertAppPropName(PropIdx) & " changed from " & _
                            CStr(Base.AppValue(PropIdx)) & " to " & CStr(PropNow)
                    End If

                Else

                    TST_CertAddFinding Rec, _
                        "app." & TST_CertAppPropName(PropIdx) & ".read", _
                        TST_CertAppPropName(PropIdx) & _
                        " could not be read on exit | " & Msg

                End If

            End If

        Next PropIdx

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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "cleanup.appProperties", _
            "the application-property comparison raised | " & Msg

        Resume SafeExit

End Sub

Private Sub TST_CertCmpWindows( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord)
'
'------------------------------------------------------------------------------
'                          COMPARE THE ENTRY WINDOWS
'------------------------------------------------------------------------------
' PURPOSE
'   Prove every window present on entry is still the same usable window with
'   the same managed state, and report every window that was not there on
'   entry.
'
' WHY THIS EXISTS
'   A count comparison is satisfied by a window that was closed and another
'   opened. Each retained Window object must still respond and must still
'   report the handle it had, and every window now in Application.Windows must
'   be one of them (#35). The handle alone is not an identity, because Windows
'   reissues the handle of a closed window; a live window is therefore matched
'   only through a retained object that still responds.
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline and the record that receives the findings.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Per entry window, in entry order:
'     - the retained object responds (window.missing) and reports its entry
'       handle (window.replaced), and the window is listed (window.unlisted);
'     - DisplayHeadings, DisplayWorkbookTabs and DisplayGridlines equal their
'       entry values (window.<property>);
'     - the title bar equals its entry state: caption visibility
'       (titleBar.visible) and the complete owned-bit set (titleBar.ownedBits);
'     - the frame registry reports the same refresh debt (frame.refreshPending)
'       and component ownership (frame.componentHidden).
'   Then every listed window no entry window accounts for is window.unexpected.
'
' ERROR POLICY
'   - Does not raise. A value that cannot be read on exit is a finding. The
'     stage's own failure is cleanup.windows.
'
' DEPENDENCIES
'   - TST_CertTryReadHwnd
'   - TST_CertReadProp
'   - TST_TryGetWindowStyle
'   - UI_InternalTryReadFrameState
'
' NOTES
'   An armed TST_CERT_HELPER_FAULT_STAGE makes the stage raise before it
'   compares anything, so that the cleanup.windows finding is exercised.
'
' CALLED FROM
'   - TST_CertEvaluateCleanup
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_CertCmpWindows"

    Dim ExitCount       As Long     'Application.Windows.Count on exit
    Dim WinIdx          As Long     'Cursor over the entry windows
    Dim LiveIdx         As Long     'Cursor over the listed windows
    Dim PropIdx         As Long     'Cursor over the window properties
    Dim Label           As String   'Diagnostic label of a window
    Dim Msg             As String   'Diagnostic from a read or error
    Dim PropNow         As Boolean  'Property value read on exit
    Dim EntryVisible    As Boolean  'Caption visible on entry
    Dim ExitVisible     As Boolean  'Caption visible on exit
    Dim RegFound        As Boolean  'Registry slot exists on exit
    Dim HasBaseline     As Boolean  'Registry field, not compared
    Dim HiddenNow       As Boolean  'Registry: component hid the frame
    Dim PendingNow      As Boolean  'Registry: frame refresh owed
    Dim Listed          As Boolean  'Entry window found in the list

    Dim LiveKnown()     As Boolean  'Listed window's hWnd was read
    Dim LiveClaimed()   As Boolean  'Listed window accounted for

#If VBA7 Then
    Dim LiveHwnd()  As LongPtr  'hWnd of each listed window
    Dim HwndNow     As LongPtr  'hWnd a retained window reports
    Dim StyleNow    As LongPtr  'GWL_STYLE read on exit
    Dim OwnedBits   As LongPtr  'Registry field, not compared
    Dim WrittenBits As LongPtr  'Registry field, not compared
#Else
    Dim LiveHwnd()  As Long 'hWnd of each listed window
    Dim HwndNow     As Long 'hWnd a retained window reports
    Dim StyleNow    As Long 'GWL_STYLE read on exit
    Dim OwnedBits   As Long 'Registry field, not compared
    Dim WrittenBits As Long 'Registry field, not compared
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

    'Fault seam: a stage that raises must be recorded, not swallowed
        If TST_CertTakeHelperFault(TST_CERT_HELPER_FAULT_STAGE) Then
            Err.Raise TEST_CERT_ERR_BASE + 50, PROC_NAME, _
                "injected cleanup stage failure"
        End If

'------------------------------------------------------------------------------
' LIST THE WINDOWS NOW OPEN
'------------------------------------------------------------------------------
        ExitCount = Application.Windows.Count

        If ExitCount > 0 Then

            ReDim LiveHwnd(1 To ExitCount)
            ReDim LiveKnown(1 To ExitCount)
            ReDim LiveClaimed(1 To ExitCount)

            For LiveIdx = 1 To ExitCount
                LiveKnown(LiveIdx) = TST_CertTryReadHwnd( _
                    Application.Windows(LiveIdx), LiveHwnd(LiveIdx), Msg)
            Next LiveIdx

        End If

'------------------------------------------------------------------------------
' COMPARE EACH ENTRY WINDOW
'------------------------------------------------------------------------------
        For WinIdx = 1 To Base.WindowCount

            Label = "entry " & Base.WinLabel(WinIdx)

        'The retained object must still respond
            If Base.Win(WinIdx) Is Nothing Then
                Msg = "the retained Window is Nothing"
            ElseIf TST_CertTryReadHwnd(Base.Win(WinIdx), HwndNow, Msg) Then
                Msg = vbNullString
            End If

            TST_CertCountCheck Rec

            If Len(Msg) > 0 Then

                TST_CertAddFinding Rec, "window.missing", _
                    Label & " is no longer usable | " & Msg

            Else

            'The handle it reports must be the one it had
                If Base.WinHwndKnown(WinIdx) Then
                    If HwndNow <> Base.WinHwnd(WinIdx) Then
                        TST_CertAddFinding Rec, "window.replaced", _
                            Label & " now reports hWnd " & CStr(HwndNow) & _
                            ", not " & CStr(Base.WinHwnd(WinIdx))
                    End If
                End If

            'It must be among the windows listed, which it then accounts for
                Listed = False

                For LiveIdx = 1 To ExitCount
                    If LiveKnown(LiveIdx) Then
                        If LiveHwnd(LiveIdx) = HwndNow Then
                            LiveClaimed(LiveIdx) = True
                            Listed = True
                        End If
                    End If
                Next LiveIdx

                If Not Listed Then
                    TST_CertAddFinding Rec, "window.unlisted", _
                        Label & " (hWnd " & CStr(HwndNow) & _
                        ") is not in Application.Windows"
                End If

            'Window-level properties
                For PropIdx = 1 To TST_CERT_WINPROP_COUNT

                    If Base.WinPropKnown(WinIdx, PropIdx) Then

                        If TST_CertReadProp(Base.Win(WinIdx), _
                            TST_CertWindowPropName(PropIdx), PropNow, Msg) Then

                            TST_CertCountCheck Rec

                            If PropNow <> Base.WinPropValue(WinIdx, PropIdx) Then
                                TST_CertAddFinding Rec, _
                                    "window." & TST_CertWindowPropName(PropIdx), _
                                    Label & " " & TST_CertWindowPropName(PropIdx) & _
                                    " changed from " & _
                                    CStr(Base.WinPropValue(WinIdx, PropIdx)) & _
                                    " to " & CStr(PropNow)
                            End If

                        Else

                            TST_CertAddFinding Rec, _
                                "window." & TST_CertWindowPropName(PropIdx) & ".read", _
                                Label & " " & TST_CertWindowPropName(PropIdx) & _
                                " could not be read on exit | " & Msg

                        End If

                    End If

                Next PropIdx

            'Title bar, read from the frame the window reported on entry
                If Base.WinTitleKnown(WinIdx) Then

                    If TST_TryGetWindowStyle(Base.WinHwnd(WinIdx), StyleNow, Msg) Then

                        TST_CertCountCheck Rec

                    'The complete caption mask, not one bit of it
                        EntryVisible = _
                            ((Base.WinStyle(WinIdx) And TST_WS_CAPTION) = TST_WS_CAPTION)
                        ExitVisible = _
                            ((StyleNow And TST_WS_CAPTION) = TST_WS_CAPTION)

                        If EntryVisible <> ExitVisible Then
                            TST_CertAddFinding Rec, "titleBar.visible", _
                                Label & " title bar visibility changed from " & _
                                IIf(EntryVisible, "visible", "hidden") & _
                                " to " & IIf(ExitVisible, "visible", "hidden")
                        End If

                        If (StyleNow And TST_TITLEBAR_OWNED_MASK) <> _
                            (Base.WinStyle(WinIdx) And TST_TITLEBAR_OWNED_MASK) Then

                            TST_CertAddFinding Rec, "titleBar.ownedBits", _
                                Label & " owned frame bits changed from &H" & _
                                Hex$(Base.WinStyle(WinIdx) And TST_TITLEBAR_OWNED_MASK) & _
                                " to &H" & Hex$(StyleNow And TST_TITLEBAR_OWNED_MASK)
                        End If

                    Else

                        TST_CertAddFinding Rec, "titleBar.read", _
                            Label & " frame style could not be read on exit | " & Msg

                    End If

                End If

            'Frame registry: refresh debt and component ownership
                If Base.WinHwndKnown(WinIdx) Then

                    RegFound = UI_InternalTryReadFrameState( _
                        Base.WinHwnd(WinIdx), OwnedBits, HasBaseline, _
                        HiddenNow, PendingNow, WrittenBits)

                    TST_CertCountCheck Rec

                    If PendingNow <> Base.WinRegRefresh(WinIdx) Then
                        TST_CertAddFinding Rec, "frame.refreshPending", _
                            Label & " frame refresh debt changed from " & _
                            CStr(Base.WinRegRefresh(WinIdx)) & " to " & _
                            CStr(PendingNow)
                    End If

                    If HiddenNow <> Base.WinRegHidden(WinIdx) Then
                        TST_CertAddFinding Rec, "frame.componentHidden", _
                            Label & " component ownership of the hidden frame " & _
                            "changed from " & CStr(Base.WinRegHidden(WinIdx)) & _
                            " to " & CStr(HiddenNow)
                    End If

                End If

            End If

        Next WinIdx

'------------------------------------------------------------------------------
' REPORT EVERY WINDOW NO ENTRY WINDOW ACCOUNTS FOR
'------------------------------------------------------------------------------
        For LiveIdx = 1 To ExitCount

            If Not LiveKnown(LiveIdx) Then

                TST_CertAddFinding Rec, "window.unreadable", _
                    TST_CertWindowLabel(Application.Windows(LiveIdx), LiveIdx) & _
                    " in Application.Windows has an hWnd that could not be read"

            ElseIf Not LiveClaimed(LiveIdx) Then

                TST_CertAddFinding Rec, "window.unexpected", _
                    TST_CertWindowLabel(Application.Windows(LiveIdx), LiveIdx) & _
                    " (hWnd " & CStr(LiveHwnd(LiveIdx)) & _
                    ") was not open on entry"

            End If

        Next LiveIdx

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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "cleanup.windows", _
            "the window comparison raised | " & Msg

        Resume SafeExit

End Sub

Private Sub TST_CertCmpActive( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord)
'
'------------------------------------------------------------------------------
'                          COMPARE THE ACTIVE WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Compare the active window with the one active on entry.
'
' WHY THIS EXISTS
'   The cases activate other windows. A run that leaves a different window
'   active has changed what the user sees and what a Ribbon read means.
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline and the record that receives the finding.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Compares handles, never Window objects with Is, because Excel returns a
'     new wrapper from every read of Application.ActiveWindow.
'   - Changes nothing. TST_CertRestoreActiveWindow is the recovery step.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - TST_CertTryReadHwnd
'
' NOTES
'   Compares nothing when the entry active window was not identified
'   (Base.ActiveKnown is FALSE); TST_CertCaptureActive named it as unverified
'   on entry.
'
' CALLED FROM
'   - TST_CertEvaluateCleanup
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCmpActive"

    Dim ActiveWin   As Object   'The active window now
    Dim Msg         As String   'Diagnostic from a read or error

#If VBA7 Then
    Dim HwndNow As LongPtr  'Handle of the active window now
#Else
    Dim HwndNow As Long 'Handle of the active window now
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        If Not Base.ActiveKnown Then
            GoTo SafeExit
        End If

        Set ActiveWin = Application.ActiveWindow

        TST_CertCountCheck Rec

        If ActiveWin Is Nothing Then

            TST_CertAddFinding Rec, "activeWindow.none", _
                "no window is active on exit; the entry active window was " & _
                Base.WinLabel(Base.ActiveIndex)

        ElseIf Not TST_CertTryReadHwnd(ActiveWin, HwndNow, Msg) Then

            TST_CertAddFinding Rec, "activeWindow.read", _
                "the active window's hWnd could not be read on exit | " & Msg

        ElseIf HwndNow <> Base.ActiveHwnd Then

            TST_CertAddFinding Rec, "activeWindow.changed", _
                "active window changed from entry " & _
                Base.WinLabel(Base.ActiveIndex) & " (hWnd " & _
                CStr(Base.ActiveHwnd) & ") to hWnd " & CStr(HwndNow)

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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "cleanup.activeWindow", _
            "the active-window comparison raised | " & Msg

        Resume SafeExit

End Sub

Private Sub TST_CertCmpRibbon( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord)
'
'------------------------------------------------------------------------------
'                           COMPARE THE RIBBON STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Compare the Ribbon of the entry active window with its entry value, only
'   when that window is the active window and so the owner of the read.
'
' WHY THIS EXISTS
'   The Ribbon is per window and every read acts on the active window. A read
'   taken while another window is active describes that other window, so
'   comparing it with the entry value would be a false failure or, worse, a
'   false pass. The comparison is made only when the owner can be identified,
'   and is otherwise named as unverified, never treated as clean.
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline and the record that receives the finding and the
'     unverified entry.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Compares nothing when no entry Ribbon was recorded (Base.RibbonKnown is
'     FALSE).
'   - Requires the active window on exit to be the entry active window, by
'     hWnd. Otherwise names ribbon.exit as unverified and stops.
'   - Reads the Ribbon with TST_TryGetRibbonVisible. A read that fails is a
'     ribbon.read finding, and the comparison stops.
'   - Requires the same window to be active after the read. Otherwise names
'     ribbon.exit as unverified and stops.
'   - Records ribbon.visible when the value differs from Base.RibbonVisible.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - TST_TryGetRibbonVisible
'   - TST_CertTryReadHwnd
'
' NOTES
'   A Ribbon that cannot be attributed to the entry window is named as
'   unverified, never as clean, as TST_CertCaptureRibbon does on entry.
'
' CALLED FROM
'   - TST_CertEvaluateCleanup
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCmpRibbon"

    Dim ActiveWin   As Object   'The active window
    Dim RibbonNow   As Boolean  'Ribbon visibility read on exit
    Dim Msg         As String   'Diagnostic from a read or error
    Dim Owned       As Boolean  'TRUE while the owner is active

#If VBA7 Then
    Dim HwndBefore  As LongPtr  'Active handle before the read
    Dim HwndAfter   As LongPtr  'Active handle after the read
#Else
    Dim HwndBefore  As Long 'Active handle before the read
    Dim HwndAfter   As Long 'Active handle after the read
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        If Not Base.RibbonKnown Then
            GoTo SafeExit
        End If

    'The owner must be the active window before the read
        Set ActiveWin = Application.ActiveWindow

        If ActiveWin Is Nothing Then
            Msg = "no window is active on exit"
        ElseIf Not TST_CertTryReadHwnd(ActiveWin, HwndBefore, Msg) Then
            Msg = "the active hWnd could not be read on exit | " & Msg
        ElseIf HwndBefore <> Base.ActiveHwnd Then
            Msg = "the entry active window is not the active window on exit"
        Else
            Msg = vbNullString
        End If

        If Len(Msg) > 0 Then

            TST_CertAddUnverified Rec, "ribbon.exit", _
                "the Ribbon was not compared on exit, because the Ribbon acts " & _
                "only on the active window and its owner is not active | " & Msg

            GoTo SafeExit

        End If

    'Read it, and require the owner to be the same window after the read
        If Not TST_TryGetRibbonVisible(RibbonNow, Msg) Then

            TST_CertAddFinding Rec, "ribbon.read", _
                "the Ribbon could not be read on exit | " & Msg

            GoTo SafeExit

        End If

        Set ActiveWin = Application.ActiveWindow

        Owned = False

        If Not ActiveWin Is Nothing Then
            If TST_CertTryReadHwnd(ActiveWin, HwndAfter, Msg) Then
                Owned = (HwndAfter = Base.ActiveHwnd)
            End If
        End If

        If Not Owned Then

            TST_CertAddUnverified Rec, "ribbon.exit", _
                "the Ribbon was not compared on exit, because the active " & _
                "window changed while it was read"

            GoTo SafeExit

        End If

        TST_CertCountCheck Rec

        If RibbonNow <> Base.RibbonVisible Then
            TST_CertAddFinding Rec, "ribbon.visible", _
                "Ribbon visibility of the entry active window changed from " & _
                CStr(Base.RibbonVisible) & " to " & CStr(RibbonNow)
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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "cleanup.ribbon", _
            "the Ribbon comparison raised | " & Msg

        Resume SafeExit

End Sub

Private Sub TST_CertRestoreActiveWindow( _
    ByRef Base As tCertBaseline, _
    ByRef Rec As tCertRecord)
'
'------------------------------------------------------------------------------
'                       RESTORE THE ENTRY ACTIVE WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Make the entry active window active again when a run left another one
'   active, and report a restoration that did not take effect.
'
' WHY THIS EXISTS
'   The comparison reports the difference and changes nothing. This is the
'   test-owned recovery that follows it, so that a failed run does not also
'   leave the user on another window; its own failure is a finding of its own.
'
' INPUTS
'   Base / Rec
'     ByRef. The baseline and the record that receives the finding.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Does nothing when the entry active window is active, or was not
'     identified.
'   - Activates the retained entry window, then reads the active handle again.
'
' ERROR POLICY
'   - Does not raise. A restoration that fails is activeWindow.restore.
'
' DEPENDENCIES
'   - TST_CertTryReadHwnd
'
' NOTES
'   Activates the retained Window object of the entry,
'   Base.Win(Base.ActiveIndex), not a window looked up by caption or index.
'
' CALLED FROM
'   - Test_EXCEL_UI_RunReleaseCertification
'   - the cleanup regression cases
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertRestoreActiveWindow"

    Dim ActiveWin   As Object   'The active window
    Dim Msg         As String   'Diagnostic from a read or error

#If VBA7 Then
    Dim HwndNow As LongPtr  'Active handle now
#Else
    Dim HwndNow As Long 'Active handle now
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
        If Not Base.Captured Then
            GoTo SafeExit
        End If

        If Not Base.ActiveKnown Then
            GoTo SafeExit
        End If

    'Nothing to do while the entry window is active
        Set ActiveWin = Application.ActiveWindow

        If Not ActiveWin Is Nothing Then
            If TST_CertTryReadHwnd(ActiveWin, HwndNow, Msg) Then
                If HwndNow = Base.ActiveHwnd Then
                    GoTo SafeExit
                End If
            End If
        End If

    'Activate the retained entry window, and read the result back
        Base.Win(Base.ActiveIndex).Activate

        Set ActiveWin = Application.ActiveWindow

        If ActiveWin Is Nothing Then
            Msg = "no window is active after the activation"
        ElseIf Not TST_CertTryReadHwnd(ActiveWin, HwndNow, Msg) Then
            Msg = "the active hWnd could not be read after the activation | " & Msg
        ElseIf HwndNow <> Base.ActiveHwnd Then
            Msg = "hWnd " & CStr(HwndNow) & " is active, not " & _
                CStr(Base.ActiveHwnd)
        Else
            Msg = vbNullString
        End If

        If Len(Msg) > 0 Then
            TST_CertAddFinding Rec, "activeWindow.restore", _
                "activating the entry " & Base.WinLabel(Base.ActiveIndex) & _
                " did not make it active again | " & Msg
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
        Msg = TST_BuildRuntimeErrorText

        TST_CertAddFinding Rec, "activeWindow.restore", _
            "restoring the entry active window raised | " & Msg

        Resume SafeExit

End Sub

Private Function TST_CertReadProp( _
    ByVal Target As Object, _
    ByVal PropName As String, _
    ByRef ValueOut As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                           READ A BOOLEAN PROPERTY
'------------------------------------------------------------------------------
' PURPOSE
'   Read one Boolean property for the cleanup baseline or its comparison.
'
' WHY THIS EXISTS
'   Capture and comparison read every property through this one function, so
'   the fault seam that stands in for a failing cleanup helper reaches both,
'   and a failed read is returned, never absorbed.
'
' INPUTS
'   Target / PropName
'     The object and the Boolean property to read.
'
'   ValueOut / FailMsg
'     ByRef. The value on success; the reason on failure.
'
' RETURNS
'   Boolean
'     TRUE when the property was read.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - TST_TryGetBooleanProperty
'
' CALLED FROM
'   - the cleanup capture and comparison stages
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'An armed fault stands in for a helper that failed
        If TST_CertTakeHelperFault(TST_CERT_HELPER_FAULT_READ) Then
            ValueOut = False
            FailMsg = "injected cleanup helper failure"
            TST_CertReadProp = False
        Else
            TST_CertReadProp = TST_TryGetBooleanProperty( _
                Target, PropName, ValueOut, FailMsg)
        End If

End Function

#If VBA7 Then
Private Function TST_CertTryReadHwnd( _
    ByVal TargetWindow As Object, _
    ByRef HwndOut As LongPtr, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Private Function TST_CertTryReadHwnd( _
    ByVal TargetWindow As Object, _
    ByRef HwndOut As Long, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                             READ A WINDOW HANDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Read the hWnd of a Window object, which is also the probe that the object
'   still responds.
'
' WHY THIS EXISTS
'   A closed window's wrapper raises on a read, and a handle read from the
'   object, not from a collection index, names the frame that object owns
'   (#45). One read therefore proves both.
'
' INPUTS
'   TargetWindow
'     The Window to read. May be Nothing.
'
'   HwndOut / FailMsg
'     ByRef. The handle on success, zero otherwise; the reason on failure.
'
' RETURNS
'   Boolean
'     TRUE when a non-zero handle was read.
'
' BEHAVIOR
'   - Sets the result to FALSE, HwndOut to zero and FailMsg to empty.
'   - Fails with "the Window is Nothing" when TargetWindow is Nothing.
'   - Reads TargetWindow.hWnd. Fails with "the Window reports hWnd 0" when the
'     handle is zero.
'   - Returns TRUE only for a non-zero handle.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - Window.hWnd
'   - TST_BuildRuntimeErrorText
'
' NOTES
'   Written twice under #If VBA7: HwndOut is a LongPtr there and a Long in the
'   legacy compilation, and the bodies are the same. An error raised by the
'   read is caught, and FailMsg then holds the runtime error text.
'
' CALLED FROM
'   - the cleanup capture and comparison stages
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertTryReadHwnd"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        TST_CertTryReadHwnd = False
        HwndOut = 0
        FailMsg = vbNullString

        If TargetWindow Is Nothing Then
            FailMsg = "the Window is Nothing"
            GoTo SafeExit
        End If

        HwndOut = TargetWindow.hWnd

        If HwndOut = 0 Then
            FailMsg = "the Window reports hWnd 0"
            GoTo SafeExit
        End If

        TST_CertTryReadHwnd = True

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
        FailMsg = TST_BuildRuntimeErrorText

        HwndOut = 0

        TST_CertTryReadHwnd = False

        Resume SafeExit

End Function

Private Function TST_CertWindowLabel( _
    ByVal TargetWindow As Object, _
    ByVal Index As Long) _
    As String
'
'------------------------------------------------------------------------------
'                             BUILD A WINDOW LABEL
'------------------------------------------------------------------------------
' PURPOSE
'   Name a window for a finding.
'
' WHY THIS EXISTS
'   A finding must say which window it means. The caption is diagnostic only:
'   it never takes part in an identity comparison, and a caption that cannot be
'   read leaves the label with its index alone.
'
' INPUTS
'   TargetWindow / Index
'     The window and its position in Application.Windows.
'
' RETURNS
'   String
'     "window <index> [<caption>]".
'
' ERROR POLICY
'   - Does not raise.
'
' CALLED FROM
'   - the cleanup capture and comparison stages
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertWindowLabel"

    Dim CaptionText As String   'Caption, when it can be read

'------------------------------------------------------------------------------
' READ CAPTION
'------------------------------------------------------------------------------
    'Diagnostic text only: nothing is decided from it, so a miss is harmless
        On Error Resume Next

        CaptionText = TargetWindow.Caption

        On Error GoTo 0

        TST_CertWindowLabel = "window " & CStr(Index) & " [" & CaptionText & "]"

End Function

Private Function TST_CertAppPropName( _
    ByVal Index As Long) _
    As String
'
'------------------------------------------------------------------------------
'                         NAME AN APPLICATION PROPERTY
'------------------------------------------------------------------------------
' PURPOSE
'   Name the application-level property at a baseline index.
'
' WHY THIS EXISTS
'   The baseline stores the four properties in arrays, and the order is the
'   order findings are reported in.
'
' INPUTS
'   Index
'     1 DisplayStatusBar, 2 DisplayScrollBars, 3 DisplayFormulaBar,
'     4 ScreenUpdating.
'
' RETURNS
'   String
'     The property name; empty for an index outside 1 to 4.
'
' ERROR POLICY
'   - Does not raise.
'
' CALLED FROM
'   - the cleanup capture and comparison stages
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

        Select Case Index

            Case 1
                TST_CertAppPropName = "DisplayStatusBar"

            Case 2
                TST_CertAppPropName = "DisplayScrollBars"

            Case 3
                TST_CertAppPropName = "DisplayFormulaBar"

            Case 4
                TST_CertAppPropName = "ScreenUpdating"

            Case Else
            'Leave the name empty for any other index

        End Select

End Function

Private Function TST_CertWindowPropName( _
    ByVal Index As Long) _
    As String
'
'------------------------------------------------------------------------------
'                            NAME A WINDOW PROPERTY
'------------------------------------------------------------------------------
' PURPOSE
'   Name the window-level property at a baseline index.
'
' INPUTS
'   Index
'     1 DisplayHeadings, 2 DisplayWorkbookTabs, 3 DisplayGridlines.
'
' RETURNS
'   String
'     The property name; empty for an index outside 1 to 3.
'
' ERROR POLICY
'   - Does not raise.
'
' CALLED FROM
'   - the cleanup capture and comparison stages
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

        Select Case Index

            Case 1
                TST_CertWindowPropName = "DisplayHeadings"

            Case 2
                TST_CertWindowPropName = "DisplayWorkbookTabs"

            Case 3
                TST_CertWindowPropName = "DisplayGridlines"

            Case Else
            'Leave the name empty for any other index

        End Select

End Function

Private Sub TST_CertInjectHelperFault( _
    ByVal FaultKind As Long)
'
'------------------------------------------------------------------------------
'                          ARM A CLEANUP HELPER FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Arm a one-shot fault in the cleanup helpers.
'
' WHY THIS EXISTS
'   A cleanup helper that fails must produce a finding, not a clean verdict.
'   Excel cannot be made to refuse a read on demand, so the path is unreachable
'   without a seam.
'
' INPUTS
'   FaultKind
'     TST_CERT_HELPER_FAULT_NONE disarms. _READ fails the next property read
'     the baseline makes. _STAGE makes the next window comparison raise.
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   - Cannot raise.
'
' NOTES
'   Private to this module on purpose: the seam shares no state with the
'   production modules, and only the cases below arm it.
'
' CALLED FROM
'   - TST_Case_CertCleanupHelperFailureIsFinding
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

        m_CertHelperFault = FaultKind

End Sub

Private Function TST_CertTakeHelperFault( _
    ByVal FaultKind As Long) _
    As Boolean
'
'------------------------------------------------------------------------------
'                           CONSUME THE HELPER FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Report whether the armed helper fault is this kind, and disarm it in the
'   same step when it is.
'
' INPUTS
'   FaultKind
'     TST_CERT_HELPER_FAULT_READ or TST_CERT_HELPER_FAULT_STAGE.
'
' RETURNS
'   Boolean
'     TRUE when the fault fires; it is then disarmed.
'
' ERROR POLICY
'   - Cannot raise.
'
' CALLED FROM
'   - TST_CertReadProp
'   - TST_CertCmpWindows
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

        If m_CertHelperFault = FaultKind Then
            m_CertHelperFault = TST_CERT_HELPER_FAULT_NONE
            TST_CertTakeHelperFault = True
        End If

End Function

Private Sub TST_CertApplyRunFault()

'
'------------------------------------------------------------------------------
'                    INVERT THE STATUS BAR FOR A RUN FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Alter the host in place of the mandatory units, for the run fault that
'   forces a cleanup failure.
'
' WHY THIS EXISTS
'   The outer certification call must fail when cleanup fails, with its
'   diagnostic fields intact (#35). A real cleanup failure cannot be provoked
'   on demand, so this inverts Application.DisplayStatusBar and leaves it for
'   the cleanup comparison to find. The caller that armed the fault restores it.
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   - Raises what the write raises, into the certification handler.
'
' CALLED FROM
'   - Test_EXCEL_UI_RunReleaseCertification
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

        TST_Log "TST_CertApplyRunFault", "FAULT", _
            "No unit runs; DisplayStatusBar is inverted before cleanup is verified"

        Application.DisplayStatusBar = Not Application.DisplayStatusBar

End Sub

Private Sub TST_CertNoteHostFailure( _
    ByVal CallerProc As String, _
    ByVal Msg As String, _
    ByRef HasFailure As Boolean, _
    ByRef FailNumber As Long, _
    ByRef FailSource As String, _
    ByRef FailDescription As String)
'
'------------------------------------------------------------------------------
'                        ADD A HOST RESTORATION FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   Make a host state that a case could not put back part of its failure.
'
' WHY THIS EXISTS
'   The cleanup cases alter the host on purpose and restore it themselves. A
'   restoration that did not take effect has left Excel altered, so it fails
'   the case, after any failure the case already holds.
'
' INPUTS
'   CallerProc / Msg
'     The case, and what could not be put back.
'
'   HasFailure / FailNumber / FailSource / FailDescription
'     ByRef. The case's saved failure.
'
' ERROR POLICY
'   - Does not raise.
'
' CALLED FROM
'   - the cleanup regression cases
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

        If Not HasFailure Then
            HasFailure = True
            FailNumber = TEST_ERR_BASE + 83
            FailSource = CallerProc & ".HostRestored"
            FailDescription = Msg
        Else
            FailDescription = FailDescription & " | " & Msg
        End If

End Sub

Public Sub Test_EXCEL_UI_RunOwnershipCleanupChecks()

'
'------------------------------------------------------------------------------
'                        VERIFY OWNED SNAPSHOT CLEANUP
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that a runner which creates its own snapshot releases it on every
'   exit, and that a failure survives that cleanup unchanged.
'
' WHY THIS EXISTS
'   The refusal-path case proves a caller-owned snapshot is never touched. It
'   says nothing about the other half of the same ownership rule: that a
'   runner-owned snapshot is always released. Those paths run when something
'   fails between capture and completion, which is precisely what the runners
'   are written not to do, so they are unreachable without injecting a failure.
'   An unreachable cleanup path is where the original defect lived.
'
'   Cleanup must also not swallow the failure that triggered it. Safe_Exit runs
'   under On Error Resume Next, so a cleanup step that raised would leave the
'   caller with a cleared Err and no idea anything went wrong.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A  no injection            - normal return, no error, snapshot released
'   B  injected assertion      - assertion error preserved, snapshot released
'   C  injected unexpected     - injected error preserved, snapshot released
'   D  identity post-capture   - assertion preserved, snapshot and the
'                                temporary window both released
'   E  forced cleanup failure  - the outer certification call fails with its
'                                number, source, verdict and finding intact,
'                                the finding is recorded, and both evidence
'                                documents list it
'   F  forced failed unit      - the outer call fails with the failed unit and
'                                its error in the text it raises, while the
'                                case inventory is exact
'   G  forced inventory gap    - the outer call fails as INCOMPLETE and names
'                                the missing case, while every unit passed
'   H  isolated change         - what an isolated unit leaves behind is a
'                                cleanup finding of the outer call, named as
'                                isolated, although the live units put the
'                                host back
'
' ERROR POLICY
'   - Raises on assertion failure
'   - Disarms any injection it armed before returning
'
' DEPENDENCIES
'   - TST_InjectPostCapture
'   - TST_CertInjectRunFault
'   - Test_EXCEL_UI_RunCertificationSelfTest
'   - Test_EXCEL_UI_RunSnapshotIdentity
'   - Test_EXCEL_UI_RunReleaseCertification
'   - TST_AssertRefusal, TST_AssertTrue and TST_AssertSnapshotAvailability
'
' NOTES
'   Deliberately not a case of TST_RunRegressionPack. The self-test calls
'   certification, and while a certification run is active that call meets the
'   re-entrancy guard instead of the snapshot precondition this exercises, so
'   inside the pack these cases would assert the wrong refusal.
'
'   Its role in the manifest is a mandatory isolated unit, OwnershipCleanupChecks.
'   Release certification runs it once, before the live record opens and with
'   no certification active, so the nested certification runs of cases E, F and
'   G cannot reach the accounting of the run that executes it. It remains a
'   runner that can be invoked directly, and tools\Check-EXCEL_UI.ps1 runs it
'   that way as well.
'
'   Run it with no explicit snapshot held.
'
'   Cases E, F, G and H run the real certification call under a run fault, write
'   no evidence file, and check what the call raises and records. Cases E and H
'   invert the status bar and restore it themselves.
'
' CALLED FROM
'   - Invoked directly
'
' HISTORY
'   2026-11-28 - Added case H, an isolated unit that alters the host (#42).
'   2026-11-27 - Added cases F and G, the forced failed unit and the forced
'                inventory gap, and its role as an isolated unit (#42).
'   2026-11-18 - Added case E, the forced cleanup failure (#35).
'   2026-08-29
'
' UPDATED
'   2026-11-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "Test_EXCEL_UI_RunOwnershipCleanupChecks"

    Dim RaisedNumber        As Long     'Error number reaching this run
    Dim RaisedSource        As String   'Error source reaching this run
    Dim RaisedDescription   As String   'Error text reaching this run
    Dim WindowsBefore       As Long     'Window count before case D
    Dim WindowsAfter        As Long     'Window count after case D

    Dim EntryStatusBar          As Boolean  'DisplayStatusBar before case E
    Dim StatusBarAtRisk         As Boolean  'TRUE while case E may have inverted it
    Dim ForcedUnitsFailed       As Long     'Case E: composed failed-unit count
    Dim ForcedComplete          As Boolean  'Case E: composed completeness
    Dim ForcedPassed            As Boolean  'Case E: composed verdict
    Dim ForcedVerdict           As String   'Case E: composed RESULT line
    Dim ForcedDetail            As String   'Case E: composed cleanup detail
    Dim ForcedRecordingDetail   As String   'Case E: composed recording failure
    Dim ForcedJson              As String   'Case E: composed JSON evidence
    Dim ForcedReport            As String   'Case E: composed text evidence

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Every case below reasons about the snapshot slot being empty afterwards,
    'which says nothing unless it was empty to begin with
        If UI_HasExcelUIStateSnapshot Then
            Err.Raise _
                TEST_OWNERSHIP_ERR_BASE + 10, _
                PROC_NAME, _
                "an explicit EXCEL_UI snapshot already exists; clear or " & _
                "restore it before running these checks"
        End If

        On Error GoTo ErrorHandler

        TST_InjectPostCapture TEST_FAULT_NONE

        TST_Log PROC_NAME, "START", _
            "Validating runner-owned snapshot cleanup on every exit"

        TST_LogHostWindows PROC_NAME & ".Entry"

'------------------------------------------------------------------------------
' CASE A - NORMAL SUCCESS RELEASES THE SNAPSHOT
'------------------------------------------------------------------------------
        On Error Resume Next

        Test_EXCEL_UI_RunCertificationSelfTest

        RaisedNumber = Err.Number
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo ErrorHandler

        TST_AssertTrue _
            (RaisedNumber = 0), _
            PROC_NAME & ".SelfTestSuccess.NoError"

        TST_AssertSnapshotAvailability False, _
            PROC_NAME & ".SelfTestSuccess.SnapshotReleased"

'------------------------------------------------------------------------------
' CASE B - AN ASSERTION AFTER CAPTURE STILL RELEASES THE SNAPSHOT
'------------------------------------------------------------------------------
        TST_InjectPostCapture TEST_FAULT_ASSERTION

        On Error Resume Next

        Test_EXCEL_UI_RunCertificationSelfTest

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo ErrorHandler

        TST_AssertRefusal _
            ExpectedNumber:=TEST_SNAPSHOT_ID_ERR_BASE + 20, _
            ExpectedSource:= _
                "Test_EXCEL_UI_RunCertificationSelfTest.InjectedAssertion", _
            ExpectedDescription:="expected TRUE but received FALSE", _
            ActualNumber:=RaisedNumber, _
            ActualSource:=RaisedSource, _
            ActualDescription:=RaisedDescription, _
            AssertionName:=PROC_NAME & ".SelfTestAssertion.Preserved"

        TST_AssertSnapshotAvailability False, _
            PROC_NAME & ".SelfTestAssertion.SnapshotReleased"

'------------------------------------------------------------------------------
' CASE C - AN UNEXPECTED ERROR AFTER CAPTURE STILL RELEASES THE SNAPSHOT
'------------------------------------------------------------------------------
        TST_InjectPostCapture TEST_FAULT_UNEXPECTED

        On Error Resume Next

        Test_EXCEL_UI_RunCertificationSelfTest

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo ErrorHandler

        TST_AssertRefusal _
            ExpectedNumber:=TEST_OWNERSHIP_ERR_BASE + 1, _
            ExpectedSource:= _
                "Test_EXCEL_UI_RunCertificationSelfTest.InjectedUnexpected", _
            ExpectedDescription:="injected unexpected post-capture failure", _
            ActualNumber:=RaisedNumber, _
            ActualSource:=RaisedSource, _
            ActualDescription:=RaisedDescription, _
            AssertionName:=PROC_NAME & ".SelfTestUnexpected.Preserved"

        TST_AssertSnapshotAvailability False, _
            PROC_NAME & ".SelfTestUnexpected.SnapshotReleased"

'------------------------------------------------------------------------------
' CASE D - THE IDENTITY RUNNER RELEASES SNAPSHOT AND WINDOWS ALIKE
'------------------------------------------------------------------------------
    'This runner sets ownership between the capture and an assertion on its
    'structured result, a window the self-test does not have. It also creates a
    'replacement window, so cleanup has more than the snapshot to release.
        WindowsBefore = ThisWorkbook.Windows.Count

        TST_LogHostWindows PROC_NAME & ".BeforeCaseD"

        TST_InjectPostCapture TEST_FAULT_ASSERTION

        On Error Resume Next

        Test_EXCEL_UI_RunSnapshotIdentity

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo ErrorHandler

        TST_AssertRefusal _
            ExpectedNumber:=TEST_SNAPSHOT_ID_ERR_BASE + 20, _
            ExpectedSource:= _
                "Test_EXCEL_UI_RunSnapshotIdentity.InjectedAssertion", _
            ExpectedDescription:="expected TRUE but received FALSE", _
            ActualNumber:=RaisedNumber, _
            ActualSource:=RaisedSource, _
            ActualDescription:=RaisedDescription, _
            AssertionName:=PROC_NAME & ".IdentityAssertion.Preserved"

        TST_AssertSnapshotAvailability False, _
            PROC_NAME & ".IdentityAssertion.SnapshotReleased"

        WindowsAfter = ThisWorkbook.Windows.Count

        TST_AssertTrue _
            (WindowsAfter = WindowsBefore), _
            PROC_NAME & ".IdentityAssertion.WindowsReleased"

'------------------------------------------------------------------------------
' CASE E - A FORCED CLEANUP FAILURE FAILS THE OUTER CERTIFICATION
'------------------------------------------------------------------------------
    'The run fault makes certification execute no unit and invert the status bar
    'after its entry baseline is taken. Everything after that is the real run:
    'its cleanup comparison, its evidence and its raise. This proves that a
    'cleanup failure reaches the caller of Test_EXCEL_UI_RunReleaseCertification
    'with its fields intact, rather than being logged and swallowed.
        EntryStatusBar = Application.DisplayStatusBar
        StatusBarAtRisk = True

        TST_CertInjectRunFault TEST_CERT_RUN_FAULT_CLEANUP

        On Error Resume Next

        Test_EXCEL_UI_RunReleaseCertification

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo ErrorHandler

    'Put the host back before anything is asserted, so a failed assertion leaves
    'Excel as it was found
        TST_CertInjectRunFault TEST_CERT_RUN_FAULT_NONE

        Application.DisplayStatusBar = EntryStatusBar
        StatusBarAtRisk = False

        TST_AssertTrue _
            (RaisedNumber = TEST_CERT_ERR_BASE + 3), _
            PROC_NAME & ".ForcedCleanup.ErrorNumberPreserved"

        TST_AssertTrue _
            (RaisedSource = "Test_EXCEL_UI_RunReleaseCertification"), _
            PROC_NAME & ".ForcedCleanup.ErrorSourcePreserved"

    'The diagnostic fields carry the verdict and the finding, not just a number
        TST_AssertTrue _
            (InStr(1, RaisedDescription, "cleanup=FAILED", vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedCleanup.DescriptionCarriesTheVerdict"

        TST_AssertTrue _
            (InStr(1, RaisedDescription, "DisplayStatusBar changed from", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedCleanup.DescriptionCarriesTheFinding"

        TST_AssertBooleanEquals False, m_CertActive, _
            PROC_NAME & ".ForcedCleanup.RunClosed"

    'The findings were recorded, and nothing was lost in recording them
        TST_AssertTrue _
            (m_CertRecord.FindingCount >= 1) And Not m_CertRecord.RecordFailed, _
            PROC_NAME & ".ForcedCleanup.FindingRecorded"

        TST_AssertTrue _
            (InStr(1, TST_CertEntryCodes(m_CertRecord, TEST_CERT_ENTRY_FINDING), _
                "|app.DisplayStatusBar|", vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedCleanup.FindingNamesTheProperty"

    'The fault was one-shot: the call consumed it
        TST_AssertTrue _
            (TST_CertTakeRunFault() = TEST_CERT_RUN_FAULT_NONE), _
            PROC_NAME & ".ForcedCleanup.FaultConsumed"

    'The evidence the run composed, rebuilt from the record it left behind
        TST_CertComposeEvidence _
            Rec:=m_CertRecord, _
            CleanupOK:=True, _
            CleanupDetail:=ForcedDetail, _
            UnitsFailed:=ForcedUnitsFailed, _
            Complete:=ForcedComplete, _
            Passed:=ForcedPassed, _
            Verdict:=ForcedVerdict, _
            RecordingDetail:=ForcedRecordingDetail, _
            JsonText:=ForcedJson, _
            ReportText:=ForcedReport

        TST_AssertBooleanEquals False, ForcedPassed, _
            PROC_NAME & ".ForcedCleanup.Evidence.NotPassed"

        TST_AssertTrue _
            (InStr(1, ForcedVerdict, "RESULT: FAIL | ", vbBinaryCompare) = 1) And _
            (InStr(1, ForcedVerdict, " cleanup=FAILED", vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedCleanup.Evidence.Verdict"

        TST_AssertTrue _
            (InStr(1, ForcedJson, """cleanup"":""FAILED""", vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedCleanup.Evidence.JsonCleanupFailed"

        TST_AssertTrue _
            (InStr(1, ForcedJson, """code"":""app.DisplayStatusBar""", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedCleanup.Evidence.JsonListsTheFinding"

        TST_AssertTrue _
            (InStr(1, ForcedReport, vbNewLine & "  CLEANUP  app.DisplayStatusBar | ", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedCleanup.Evidence.ReportListsTheFinding"

'------------------------------------------------------------------------------
' CASE F - A FORCED FAILED UNIT FAILS THE OUTER CERTIFICATION
'------------------------------------------------------------------------------
    'The run fault replaces the mandatory units with one synthetic unit that
    'fails, and expects the one case it runs, so the inventory is exact and
    'only the unit counters fail. This proves that a failed mandatory unit
    'reaches the caller of Test_EXCEL_UI_RunReleaseCertification with its error
    'details, rather than being printed as a FAIL line and returned from.
        TST_CertInjectRunFault TEST_CERT_RUN_FAULT_UNIT

        On Error Resume Next

        Test_EXCEL_UI_RunReleaseCertification

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo ErrorHandler

        TST_CertInjectRunFault TEST_CERT_RUN_FAULT_NONE

        TST_AssertTrue _
            (RaisedNumber = TEST_CERT_ERR_BASE + 3), _
            PROC_NAME & ".ForcedUnit.ErrorNumberPreserved"

        TST_AssertTrue _
            (RaisedSource = "Test_EXCEL_UI_RunReleaseCertification"), _
            PROC_NAME & ".ForcedUnit.ErrorSourcePreserved"

    'The text carries the verdict and the failure of the unit, not only a number
        TST_AssertTrue _
            (InStr(1, RaisedDescription, _
                "RESULT: FAIL | COMPLETE | units=1 failed=1 skipped=0 cleanup=", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedUnit.DescriptionCarriesTheVerdict"

        TST_AssertTrue _
            (InStr(1, RaisedDescription, _
                "failed units: SelfTest.ForcedFailure: ", vbBinaryCompare) > 0) And _
            (InStr(1, RaisedDescription, _
                "unknown certification case: SelfTest.ForcedCase", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedUnit.DescriptionCarriesTheFailure"

        TST_AssertBooleanEquals False, m_CertActive, _
            PROC_NAME & ".ForcedUnit.RunClosed"

    'The record holds the whole run: one failed unit, and one case that started
    'and recorded a status, so the inventory is exact
        TST_AssertTrue _
            (m_CertRecord.UnitCount = 1) And _
            (m_CertRecord.CaseStartCount = 1) And _
            (m_CertRecord.CaseEndCount = 1) And _
            (m_CertRecord.InventoryCount = 0) And _
            m_CertRecord.InventoryChecked And _
            Not m_CertRecord.RecordFailed, _
            PROC_NAME & ".ForcedUnit.RecordHoldsTheRun"

        TST_AssertTrue _
            (TST_CertTakeRunFault() = TEST_CERT_RUN_FAULT_NONE), _
            PROC_NAME & ".ForcedUnit.FaultConsumed"

        ForcedDetail = vbNullString

        TST_CertComposeEvidence _
            Rec:=m_CertRecord, _
            CleanupOK:=True, _
            CleanupDetail:=ForcedDetail, _
            UnitsFailed:=ForcedUnitsFailed, _
            Complete:=ForcedComplete, _
            Passed:=ForcedPassed, _
            Verdict:=ForcedVerdict, _
            RecordingDetail:=ForcedRecordingDetail, _
            JsonText:=ForcedJson, _
            ReportText:=ForcedReport

        TST_AssertBooleanEquals False, ForcedPassed, _
            PROC_NAME & ".ForcedUnit.Evidence.NotPassed"

        TST_AssertTrue _
            (InStr(1, ForcedJson, """unitsFailed"":1", vbBinaryCompare) > 0) And _
            (InStr(1, ForcedJson, """inventory"":""OK""", vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedUnit.Evidence.JsonFailsTheUnitNotTheInventory"

        TST_AssertTrue _
            (InStr(1, ForcedReport, vbNewLine & "  CASE  FAIL  " & _
                "SelfTest.ForcedFailure  SelfTest.ForcedCase | ", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedUnit.Evidence.ReportListsTheFailedCase"

'------------------------------------------------------------------------------
' CASE G - A FORCED INVENTORY GAP FAILS THE OUTER CERTIFICATION
'------------------------------------------------------------------------------
    'The run fault expects two cases and runs one unit that starts and passes
    'only the first. Every unit passes, so only the case inventory can fail the
    'run, and the verdict says INCOMPLETE rather than counting a failed unit.
        TST_CertInjectRunFault TEST_CERT_RUN_FAULT_INVENTORY

        On Error Resume Next

        Test_EXCEL_UI_RunReleaseCertification

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo ErrorHandler

        TST_CertInjectRunFault TEST_CERT_RUN_FAULT_NONE

        TST_AssertTrue _
            (RaisedNumber = TEST_CERT_ERR_BASE + 3), _
            PROC_NAME & ".ForcedGap.ErrorNumberPreserved"

        TST_AssertTrue _
            (RaisedSource = "Test_EXCEL_UI_RunReleaseCertification"), _
            PROC_NAME & ".ForcedGap.ErrorSourcePreserved"

        TST_AssertTrue _
            (InStr(1, RaisedDescription, _
                "RESULT: FAIL | INCOMPLETE | units=1 failed=0 skipped=0 cleanup=", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedGap.DescriptionCarriesTheVerdict"

        TST_AssertTrue _
            (InStr(1, RaisedDescription, _
                "inventory: missing:SelfTest.AbsentCase: ", vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedGap.DescriptionCarriesTheFinding"

        TST_AssertBooleanEquals False, m_CertActive, _
            PROC_NAME & ".ForcedGap.RunClosed"

        TST_AssertTrue _
            (m_CertRecord.UnitCount = 1) And _
            (m_CertRecord.CaseStartCount = 1) And _
            (m_CertRecord.CaseEndCount = 1) And _
            (m_CertRecord.InventoryCount = 1) And _
            m_CertRecord.InventoryChecked And _
            Not m_CertRecord.RecordFailed, _
            PROC_NAME & ".ForcedGap.RecordHoldsTheRun"

        TST_AssertTrue _
            (TST_CertTakeRunFault() = TEST_CERT_RUN_FAULT_NONE), _
            PROC_NAME & ".ForcedGap.FaultConsumed"

        ForcedDetail = vbNullString

        TST_CertComposeEvidence _
            Rec:=m_CertRecord, _
            CleanupOK:=True, _
            CleanupDetail:=ForcedDetail, _
            UnitsFailed:=ForcedUnitsFailed, _
            Complete:=ForcedComplete, _
            Passed:=ForcedPassed, _
            Verdict:=ForcedVerdict, _
            RecordingDetail:=ForcedRecordingDetail, _
            JsonText:=ForcedJson, _
            ReportText:=ForcedReport

        TST_AssertBooleanEquals False, ForcedPassed, _
            PROC_NAME & ".ForcedGap.Evidence.NotPassed"

        TST_AssertBooleanEquals False, ForcedComplete, _
            PROC_NAME & ".ForcedGap.Evidence.NotComplete"

    'The units passed, and the inventory alone failed the run
        TST_AssertTrue _
            (ForcedUnitsFailed = 0) And _
            (InStr(1, ForcedJson, """inventory"":""FAILED""", vbBinaryCompare) > 0) And _
            (InStr(1, ForcedJson, """code"":""missing:SelfTest.AbsentCase""", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedGap.Evidence.JsonFailsTheInventoryNotTheUnit"

        TST_AssertTrue _
            (InStr(1, ForcedReport, vbNewLine & "  PASS  SelfTest.InventoryGap", _
                vbBinaryCompare) > 0) And _
            (InStr(1, ForcedReport, vbNewLine & _
                "  INVENTORY  missing:SelfTest.AbsentCase | ", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".ForcedGap.Evidence.ReportListsTheFinding"

'------------------------------------------------------------------------------
' CASE H - WHAT AN ISOLATED UNIT LEAVES BEHIND IS REPORTED
'------------------------------------------------------------------------------
    'The run fault runs one synthetic isolated unit that inverts the status bar,
    'then puts it back in the live phase. The entry baseline was taken before
    'that unit, so the difference is a cleanup finding named as the isolated
    'phase's, and not a state the run took for its entry state. The end of the
    'run finds nothing, so the isolated finding is the only one.
        EntryStatusBar = Application.DisplayStatusBar
        StatusBarAtRisk = True

        TST_CertInjectRunFault TEST_CERT_RUN_FAULT_ISOLATED

        On Error Resume Next

        Test_EXCEL_UI_RunReleaseCertification

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo ErrorHandler

        TST_CertInjectRunFault TEST_CERT_RUN_FAULT_NONE

    'The run put the host back, and this case does not do it for the run
        TST_AssertBooleanEquals EntryStatusBar, Application.DisplayStatusBar, _
            PROC_NAME & ".IsolatedChange.HostPutBack"

        StatusBarAtRisk = False

        TST_AssertTrue _
            (RaisedNumber = TEST_CERT_ERR_BASE + 3), _
            PROC_NAME & ".IsolatedChange.ErrorNumberPreserved"

        TST_AssertTrue _
            (RaisedSource = "Test_EXCEL_UI_RunReleaseCertification"), _
            PROC_NAME & ".IsolatedChange.ErrorSourcePreserved"

        TST_AssertTrue _
            (InStr(1, RaisedDescription, _
                "RESULT: FAIL | COMPLETE | units=1 failed=0 skipped=0 cleanup=FAILED", _
                vbBinaryCompare) > 0) And _
            (InStr(1, RaisedDescription, "DisplayStatusBar changed from", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".IsolatedChange.DescriptionCarriesTheFinding"

        TST_AssertBooleanEquals False, m_CertActive, _
            PROC_NAME & ".IsolatedChange.RunClosed"

        TST_AssertTrue _
            (InStr(1, TST_CertEntryCodes(m_CertRecord, TEST_CERT_ENTRY_FINDING), _
                "|isolated.app.DisplayStatusBar|", vbBinaryCompare) > 0) And _
            (InStr(1, TST_CertEntryCodes(m_CertRecord, TEST_CERT_ENTRY_FINDING), _
                "|app.DisplayStatusBar|", vbBinaryCompare) = 0) And _
            (m_CertRecord.InventoryCount = 0) And _
            Not m_CertRecord.RecordFailed, _
            PROC_NAME & ".IsolatedChange.OnlyTheIsolatedPhaseIsNamed"

        TST_AssertTrue _
            (TST_CertTakeRunFault() = TEST_CERT_RUN_FAULT_NONE), _
            PROC_NAME & ".IsolatedChange.FaultConsumed"

        ForcedDetail = vbNullString

        TST_CertComposeEvidence _
            Rec:=m_CertRecord, _
            CleanupOK:=True, _
            CleanupDetail:=ForcedDetail, _
            UnitsFailed:=ForcedUnitsFailed, _
            Complete:=ForcedComplete, _
            Passed:=ForcedPassed, _
            Verdict:=ForcedVerdict, _
            RecordingDetail:=ForcedRecordingDetail, _
            JsonText:=ForcedJson, _
            ReportText:=ForcedReport

        TST_AssertBooleanEquals False, ForcedPassed, _
            PROC_NAME & ".IsolatedChange.Evidence.NotPassed"

        TST_AssertTrue _
            (InStr(1, ForcedJson, """cleanup"":""FAILED""", vbBinaryCompare) > 0) And _
            (InStr(1, ForcedJson, """code"":""isolated.app.DisplayStatusBar""", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".IsolatedChange.Evidence.JsonListsTheFinding"

        TST_AssertTrue _
            (InStr(1, ForcedReport, vbNewLine & _
                "  CLEANUP  isolated.app.DisplayStatusBar | ", vbBinaryCompare) > 0), _
            PROC_NAME & ".IsolatedChange.Evidence.ReportListsTheFinding"

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "Runner-owned snapshots were released on every exit, every " & _
            "failure survived cleanup, and a forced cleanup failure, a forced " & _
            "failed unit, a forced inventory gap and a change left by an " & _
            "isolated unit each failed the certification call"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Disarm whatever this run armed. A fault left armed would fire inside an
    'unrelated runner later in the same session. Case E inverted the status bar,
    'so it is put back here on every path.
        On Error Resume Next
        TST_InjectPostCapture TEST_FAULT_NONE
        TST_CertInjectRunFault TEST_CERT_RUN_FAULT_NONE

        If StatusBarAtRisk Then
            Application.DisplayStatusBar = EntryStatusBar
        End If
        On Error GoTo 0

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture before anything else touches Err
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        TST_Log PROC_NAME, "FAIL", _
            "Error " & CStr(RaisedNumber) & _
            " | Source: " & RaisedSource & _
            " | " & RaisedDescription

        On Error Resume Next
        TST_InjectPostCapture TEST_FAULT_NONE
        TST_CertInjectRunFault TEST_CERT_RUN_FAULT_NONE

        If StatusBarAtRisk Then
            Application.DisplayStatusBar = EntryStatusBar
        End If
        On Error GoTo 0

        Err.Raise RaisedNumber, RaisedSource, RaisedDescription

End Sub

Public Sub Test_EXCEL_UI_RunAll()

'
'------------------------------------------------------------------------------
'                         RUN THE FULL REGRESSION PACK
'------------------------------------------------------------------------------
' PURPOSE
'   Run the full regression-test pack for EXCEL_UI, including title-bar tests
'
' WHY THIS EXISTS
'   A single entry point is useful when validating the whole module before a
'   release, refactor, or repository update
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Snapshots current state
'   - Runs the core regression cases
'   - Runs wrapper and title-bar regression cases
'   - Attempts to restore the original state
'
' ERROR POLICY
'   - Raises on assertion failure after attempting restoration
'
' DEPENDENCIES
'   - TST_RunRegressionPack
'
' NOTES
'   This is NOT the release gate. It does not run the snapshot-identity and SDI
'   identity units or the isolated units, it can skip snapshot cases silently
'   when a snapshot already exists, it records no case inventory, and it
'   produces no machine-readable evidence. Use
'   Test_EXCEL_UI_RunReleaseCertification to certify a release.
'
' UPDATED
'   2026-08-19
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' APPLY FULL PACK
'------------------------------------------------------------------------------
    'Run the full regression pack including title-bar tests
        TST_RunRegressionPack IncludeTitleBarTests:=True, CallerProc:="Test_EXCEL_UI_RunAll"

End Sub

Public Sub Test_EXCEL_UI_RunCore()

'
'------------------------------------------------------------------------------
'                         RUN THE CORE REGRESSION PACK
'------------------------------------------------------------------------------
' PURPOSE
'   Run the core regression-test pack for EXCEL_UI, excluding the dedicated
'   title-bar cases and the wrapper case that also toggles TitleBar
'
' WHY THIS EXISTS
'   Core UI-state tests are useful when faster and less intrusive validation is
'   preferred
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Snapshots current state
'   - Runs the core regression cases
'   - Skips the convenience-wrapper case because the wrappers also affect
'     TitleBar
'   - Skips the dedicated title-bar round-trip case
'   - Attempts to restore the original state
'
' ERROR POLICY
'   - Raises on assertion failure after attempting restoration
'
' DEPENDENCIES
'   - TST_RunRegressionPack
'
' NOTES
'   An interactive runner, not release certification: it skips the title-bar
'   cases, so it cannot stand for the mandatory case inventory, and it records
'   none. Use Test_EXCEL_UI_RunReleaseCertification to certify a release.
'
' HISTORY
'   2026-11-27 - States that it is not release certification (#42).
'   2026-07-25
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' APPLY CORE PACK
'------------------------------------------------------------------------------
    'Run the core regression pack without title-bar-specific cases
        TST_RunRegressionPack IncludeTitleBarTests:=False, CallerProc:="Test_EXCEL_UI_RunCore"

End Sub

Public Function TST_RunRunnerWithLog( _
    ByVal RunnerName As String, _
    ByVal LogPath As String) _
    As String
'
'------------------------------------------------------------------------------
'                           RUN A RUNNER WITH A LOG
'------------------------------------------------------------------------------
' PURPOSE
'   Run one public runner with the log sink set, and return its verdict as
'   one line instead of raising
'
' WHY THIS EXISTS
'   tools\Check-EXCEL_UI.ps1 runs the runners through Application.Run. A
'   script cannot read the Immediate Window, and a runner that raises into
'   Application.Run stops Excel on a run-time error message that someone must
'   dismiss. Through this function every line the runner logs also reaches
'   LogPath, and its outcome comes back as a value
'
' INPUTS
'   RunnerName
'     The public runner to run. Only the runners listed under RUN are
'     accepted
'
'   LogPath
'     The log file to append to. Empty runs the runner with no sink
'
' RETURNS
'   String
'     One line: "RESULT: PASS" when the runner returned, or
'     "RESULT: FAIL | Error <n> | Source: <source> | <description>" when it
'     raised. When a line could not be written to LogPath,
'     " | LOG WRITE FAILED: <reason>" follows
'
' BEHAVIOR
'   - Logs a START line, runs the runner, then prints the verdict line and
'     writes it to the log as its last line, and stops the sink
'   - What the runner itself prints is unchanged; only its error is caught
'
' ERROR POLICY
'   - Does not raise; an unknown runner name gives a FAIL verdict
'   - A log write failure never changes the runner's PASS or FAIL
'
' DEPENDENCIES
'   - TST_LogSinkStart
'   - TST_LogSinkWriteLine
'   - TST_LogSinkStop
'   - TST_Log
'   - Test_EXCEL_UI_RunAll, Test_EXCEL_UI_RunCore,
'     Test_EXCEL_UI_RunTitleBarOnly, Test_EXCEL_UI_RunSnapshotIdentity,
'     Test_EXCEL_UI_RunTitleBarSdiIdentity,
'     Test_EXCEL_UI_RunAchievedStateVerification,
'     Test_EXCEL_UI_RunCertificationSelfTest,
'     Test_EXCEL_UI_RunOwnershipCleanupChecks and
'     Test_EXCEL_UI_RunRibbonSdiProbe, the runners it dispatches
'
' NOTES
'   - Test_EXCEL_UI_RunReleaseCertification is not accepted:
'     tools\Certify-EXCEL_UI.ps1 runs it and collects its evidence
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
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_RunRunnerWithLog"

    Dim Verdict             As String   'The verdict line
    Dim SinkFailure         As String   'First log write failure, if any
    Dim RaisedNumber        As Long     'Error the runner raised
    Dim RaisedSource        As String   'Source of that error
    Dim RaisedDescription   As String   'Text of that error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        TST_LogSinkStart LogPath

        TST_Log PROC_NAME, "START", RunnerName & " | " & _
            Format$(Now, "yyyy-mm-dd hh:nn:ss")

        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
        Select Case RunnerName

            Case "Test_EXCEL_UI_RunAll"
                Test_EXCEL_UI_RunAll

            Case "Test_EXCEL_UI_RunCore"
                Test_EXCEL_UI_RunCore

            Case "Test_EXCEL_UI_RunTitleBarOnly"
                Test_EXCEL_UI_RunTitleBarOnly

            Case "Test_EXCEL_UI_RunSnapshotIdentity"
                Test_EXCEL_UI_RunSnapshotIdentity

            Case "Test_EXCEL_UI_RunTitleBarSdiIdentity"
                Test_EXCEL_UI_RunTitleBarSdiIdentity

            Case "Test_EXCEL_UI_RunAchievedStateVerification"
                Test_EXCEL_UI_RunAchievedStateVerification

            Case "Test_EXCEL_UI_RunCertificationSelfTest"
                Test_EXCEL_UI_RunCertificationSelfTest

            Case "Test_EXCEL_UI_RunOwnershipCleanupChecks"
                Test_EXCEL_UI_RunOwnershipCleanupChecks

            Case "Test_EXCEL_UI_RunRibbonSdiProbe"
                Test_EXCEL_UI_RunRibbonSdiProbe

            Case Else
                Err.Raise _
                    TEST_CERT_ERR_BASE + 40, _
                    PROC_NAME, _
                    "unknown runner: " & RunnerName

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

        Debug.Print Verdict
        TST_LogSinkWriteLine Verdict

    'A failed write is reported, never raised
        SinkFailure = TST_LogSinkStop()

        If Len(SinkFailure) > 0 Then
            Verdict = Verdict & " | LOG WRITE FAILED: " & _
                Replace(Replace(SinkFailure, vbCr, " "), vbLf, " ")
        End If

        TST_RunRunnerWithLog = Verdict

        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture before anything else touches Err
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Verdict = "RESULT: FAIL | Error " & CStr(RaisedNumber) & _
            " | Source: " & RaisedSource & _
            " | " & RaisedDescription

        Resume SafeExit

End Function

'
'------------------------------------------------------------------------------
'
'                             PRIVATE PACK RUNNERS
'
'------------------------------------------------------------------------------
'

Private Sub TST_RunRegressionPack( _
    ByVal IncludeTitleBarTests As Boolean, _
    ByVal CallerProc As String)
'
'------------------------------------------------------------------------------
'                     RUN A PACK AND RESTORE THE UI STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Execute the requested regression-test pack and restore the pre-test UI
'   state afterward
'
' WHY THIS EXISTS
'   The public runners differ mainly by whether title-bar tests are included,
'   so the main harness logic is centralized here
'
' INPUTS
'   IncludeTitleBarTests
'     TRUE  => include wrapper and title-bar round-trip cases
'     FALSE => skip the wrapper case and the dedicated title-bar cases
'
'   CallerProc
'     Public caller procedure name used for diagnostics
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Snapshots current UI state
'   - Runs the requested regression cases
'   - Skips snapshot-destructive lifecycle cases when an explicit EXCEL_UI
'     snapshot already existed before the run
'   - Attempts to restore the original UI state at the end, and fails the pack
'     when a restoration step failed or did not read back as written
'
' ERROR POLICY
'   - Raises after restoration on assertion failure, unexpected error or an
'     incomplete restoration
'
' DEPENDENCIES
'   - TST_SnapshotState
'   - TST_RestoreState
'   - TST_RecordRestoreFailure
'   - regression case routines
'   - TST_Log
'
' NOTES
'   - This pack is the body of the RegressionPack certification unit, so a case
'     reachable only from the title-bar-only pack is absent from the evidence a
'     release is tagged on. Every frame-state case is registered here as well.
'   - Every case runs through TST_CertRunCase under its stable identifier, so
'     certification records its start and one terminal status. The static gate
'     holds this sequence to the RegressionPack unit of the manifest, and the
'     end of a certification run compares what ran with what the manifest
'     expects. Under Test_EXCEL_UI_RunAll and Test_EXCEL_UI_RunCore the same
'     calls record nothing.
'
' HISTORY
'   2026-11-27 - Runs every case through TST_CertRunCase and registered the
'                case-inventory case (#42).
'   2026-11-18 - Registered the cleanup cases and failed the pack when the UI
'                state restoration did not complete (#35).
'   2026-11-16 - Registered the certification-record case (#50).
'   2026-11-14 - Registered the first-allocation result-contract case (#38).
'   2026-11-06 - Put the entry frame's style back through the harness and
'                failed the pack when it could not (#66).
'   2026-11-06 - Registered the WinAPI error-capture case (#27).
'   2026-11-06 - Registered the certification unit-isolation case (#135).
'   2026-08-21 - Registered the frame-refresh-debt and stale-frame-entry cases,
'                which certification did not reach.
'   2026-07-29
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_RunRegressionPack"

    Dim SavedRibbonKnown        As Boolean  'TRUE when pre-test Ribbon state was read successfully
    Dim SavedRibbonVisible      As Boolean  'Pre-test Ribbon visibility
    Dim SavedStatusBarVisible   As Boolean  'Pre-test StatusBar visibility
    Dim SavedScrollBarsVisible  As Boolean  'Pre-test ScrollBars visibility
    Dim SavedFormulaBarVisible  As Boolean  'Pre-test FormulaBar visibility

    Dim SavedWindowCount            As Long     'Pre-test Application.Windows.Count
    Dim SavedHeadingsVisible()      As Boolean  'Pre-test per-window Headings visibility
    Dim SavedWorkbookTabsVisible()  As Boolean  'Pre-test per-window WorkbookTabs visibility
    Dim SavedGridlinesVisible()     As Boolean  'Pre-test per-window Gridlines visibility

    Dim SavedTitleBarKnown      As Boolean  'TRUE when pre-test title-bar state was read successfully
    Dim SavedTitleBarVisible    As Boolean  'Pre-test title-bar visibility

#If VBA7 Then
    Dim EntryHwnd       As LongPtr  'Frame active before the run
    Dim EntryFrameStyle As LongPtr  'Its style before the run
#Else
    Dim EntryHwnd       As Long 'Frame active before the run
    Dim EntryFrameStyle As Long 'Its style before the run
#End If

    Dim EntryFrameCaptured  As Boolean  'TRUE once EntryFrameStyle was read
    Dim FrameRestored       As Boolean  'TRUE once the style is back
    Dim FrameRestoreMsg     As String   'Diagnostic from the restoration

    Dim RestoreOK       As Boolean      'TRUE once every UI state step completed
    Dim RestoreFindings As tCertRecord  'Steps the restoration could not complete

    Dim HadExplicitSnapshot As Boolean  'TRUE when an explicit EXCEL_UI snapshot already existed before the run
    Dim OldScreenUpdating   As Boolean  'Cached ScreenUpdating state
    Dim HasFailure          As Boolean  'TRUE when a test failure occurred
    Dim FailNumber          As Long     'Captured failure number
    Dim FailSource          As String   'Captured failure source
    Dim FailDescription     As String   'Captured failure description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

    'Capture whether an explicit EXCEL_UI snapshot already exists before the run
        HadExplicitSnapshot = UI_HasExcelUIStateSnapshot

    'Cache and suppress screen updates during the regression run
        OldScreenUpdating = Application.ScreenUpdating
        Application.ScreenUpdating = False

    'Log the start of the requested regression pack
        TST_Log CallerProc, "START", "Regression pack started"

'------------------------------------------------------------------------------
' SNAPSHOT CURRENT STATE
'------------------------------------------------------------------------------
    'Snapshot the current Excel UI state before the tests mutate it
        TST_SnapshotState _
            RibbonKnown:=SavedRibbonKnown, _
            RibbonVisible:=SavedRibbonVisible, _
            StatusBarVisible:=SavedStatusBarVisible, _
            ScrollBarsVisible:=SavedScrollBarsVisible, _
            FormulaBarVisible:=SavedFormulaBarVisible, _
            WindowCount:=SavedWindowCount, _
            HeadingsVisible:=SavedHeadingsVisible, _
            WorkbookTabsVisible:=SavedWorkbookTabsVisible, _
            GridlinesVisible:=SavedGridlinesVisible, _
            TitleBarKnown:=SavedTitleBarKnown, _
            TitleBarVisible:=SavedTitleBarVisible

    'Record the active frame's exact style through the harness, so cleanup can
    'put it back without the API under test. Core mode never touches the
    'title bar, so it records nothing and writes nothing.
        If IncludeTitleBarTests Then
            EntryHwnd = Application.hWnd
            EntryFrameCaptured = TST_TryGetWindowStyle( _
                EntryHwnd, EntryFrameStyle, FrameRestoreMsg)

            If Not EntryFrameCaptured Then
                TST_Log CallerProc, "TitleBar", _
                    "entry frame style not recorded | " & FrameRestoreMsg
            End If
        End If

'------------------------------------------------------------------------------
' RUN CORE REGRESSION CASES
'------------------------------------------------------------------------------
    'Run the show-all baseline case
        TST_CertRunCase "TST_Case_ShowAllBaseline", IncludeTitleBarTests

    'Run the selective-hide case
        TST_CertRunCase "TST_Case_SelectiveHide", IncludeTitleBarTests

    'Run the selective-show case
        TST_CertRunCase "TST_Case_SelectiveShow", IncludeTitleBarTests

    'Run the no-op / leave-unchanged case
        TST_CertRunCase "TST_Case_NoOpLeaveUnchanged", IncludeTitleBarTests

    'Run the case that keeps the Workbook Tabs when the Scroll Bars change
        TST_CertRunCase "TST_Case_ScrollBarsKeepWorkbookTabs", IncludeTitleBarTests

    'Run the structured-result success case
        TST_CertRunCase "TST_Case_WithResult_AllSuccess", IncludeTitleBarTests

    'Run the structured-result no-op case
        TST_CertRunCase "TST_Case_WithResult_NoOpSuccess", IncludeTitleBarTests

    'Run the structured-result success case without FailureList capture
        TST_CertRunCase "TST_Case_WithResult_SuccessWithoutFailureList", IncludeTitleBarTests

    'Run the structured-result invalid-visibility failure case
        TST_CertRunCase "TST_Case_WithResult_InvalidVisibility", IncludeTitleBarTests

    'Run the structured-result case with a FailureList that cannot take the list
        TST_CertRunCase "TST_Case_WithResult_ListPublishFailure", IncludeTitleBarTests

    'Run active-window targeting
        TST_CertRunCase "TST_Case_TargetScope_ActiveWindow", IncludeTitleBarTests

    'Run active-workbook-window targeting
        TST_CertRunCase "TST_Case_TargetScope_ActiveWorkbookWindows", IncludeTitleBarTests

    'Run invalid-target-scope structured failure and continuation
        TST_CertRunCase "TST_Case_TargetScope_InvalidValue", IncludeTitleBarTests

    'Run the ScreenUpdating preservation case
        TST_CertRunCase "TST_Case_ScreenUpdatingPreserved", IncludeTitleBarTests

    'Verify diagnostics degrade rather than raise when the list cannot grow
        TST_CertRunCase "TST_Case_FailureAccumulatorDegradesSafely", IncludeTitleBarTests

    'Verify a failed first list allocation leaves a count and an Empty list
        TST_CertRunCase "TST_Case_FirstFailureAllocationKeepsContract", IncludeTitleBarTests

    'Verify cleanup is judged against the entry state, not an assumed ideal
        TST_CertRunCase "TST_Case_CertificationCleanupUsesBaseline", IncludeTitleBarTests

    'Verify an untouched host matches its own baseline, and names what it
    'cannot compare
        TST_CertRunCase "TST_Case_CertBaselineMatchesUntouchedHost", IncludeTitleBarTests

    'Verify a leaked window, and a window replaced at an unchanged count, are
    'reported
        TST_CertRunCase "TST_Case_CertCleanupDetectsLeakedAndReplacedWindows", IncludeTitleBarTests

    'Verify an altered application or window property is reported
        TST_CertRunCase "TST_Case_CertCleanupDetectsPropertyDrift", IncludeTitleBarTests

    'Verify a title-bar, owned-bit or frame-registry mismatch is reported
        TST_CertRunCase "TST_Case_CertCleanupDetectsTitleBarMismatch", IncludeTitleBarTests

    'Verify a failing cleanup helper or stage is a finding, not a clean verdict
        TST_CertRunCase "TST_Case_CertCleanupHelperFailureIsFinding", IncludeTitleBarTests

    'Verify the residue of a failed quiet-update readback is reported before
    'it is recovered
        TST_CertRunCase "TST_Case_CertCleanupReportsQuietUpdateResidue", IncludeTitleBarTests

    'Verify a certification record that cannot be stored fails closed
        TST_CertRunCase "TST_Case_CertRecordFailsClosed", IncludeTitleBarTests

    'Verify that a missing, duplicate, unexpected or result-less case is reported
    'and that the unit counters cannot hide it
        TST_CertRunCase "TST_Case_CertInventoryDetectsDrift", IncludeTitleBarTests

'------------------------------------------------------------------------------
' RUN OPTIONAL SNAPSHOT CASES
'------------------------------------------------------------------------------
    'Run snapshot-related cases only when no explicit EXCEL_UI snapshot already
    'existed before the run because the harness cannot restore that prior
    'snapshot object safely
        If HadExplicitSnapshot Then

        'Record that snapshot-destructive cases were skipped. Under the
        'certification runner a skip is a failure, not a quiet log line.
            TST_CertRecordSkip CallerProc, _
                "Snapshot lifecycle cases skipped because an explicit EXCEL_UI snapshot already existed before the run"

        Else

        'Run structured snapshot capture clean-success case
            TST_CertRunCase "TST_Case_SnapshotCaptureResultSuccess", IncludeTitleBarTests

        'Run structured snapshot restoration clean-success case
            TST_CertRunCase "TST_Case_SnapshotResetResultSuccess", IncludeTitleBarTests

        'Run structured restoration no-snapshot failure case
            TST_CertRunCase "TST_Case_SnapshotResetResultNoSnapshot", IncludeTitleBarTests

        'Run per-element application-level capture and restoration case
            TST_CertRunCase "TST_Case_SnapshotCapturePartialApplicationRead", IncludeTitleBarTests

        'Run the compatibility-wrapper snapshot lifecycle case
            TST_CertRunCase "TST_Case_SnapshotLifecycle", IncludeTitleBarTests

        'Run the compatibility-wrapper reset-without-snapshot no-op case
            TST_CertRunCase "TST_Case_ResetWithoutSnapshot_NoOp", IncludeTitleBarTests

        'Run the destructive-runner snapshot-ownership case
            TST_CertRunCase "TST_Case_DestructiveRunnersPreserveCallerSnapshot", IncludeTitleBarTests

        'Run the certification unit-isolation case for a failed capture
            TST_CertRunCase "TST_Case_CertUnitIsolatesCaptureFailure", IncludeTitleBarTests

        End If

    'Quiet-scope ownership captures no snapshot, so it runs whether or not the
    'caller already held one
        TST_CertRunCase "TST_Case_QuietScopeOwnershipIsVerified", IncludeTitleBarTests

'------------------------------------------------------------------------------
' RUN OPTIONAL TITLE-BAR / WRAPPER CASES
'------------------------------------------------------------------------------
    'Run the convenience-wrapper case only when title-bar testing is enabled
    'because the wrappers also affect TitleBar
        If IncludeTitleBarTests Then
            TST_CertRunCase "TST_Case_ConvenienceWrappers", IncludeTitleBarTests
        Else
            TST_CertRecordSkip CallerProc, _
                "Convenience-wrapper case skipped in core mode because the wrappers also toggle TitleBar"
        End If

    'Run the dedicated title-bar cases when requested. Every frame-state case
    'belongs here, not only in the title-bar-only pack: this pack is what the
    'certification runner executes, so a case reachable only from the other
    'pack is absent from the evidence a release is tagged on.
        If IncludeTitleBarTests Then
            TST_CertRunCase "TST_Case_TitleBarRoundTrip", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_TitleBarOwnedBitPreservation", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_TitleBarShowRecoversWithoutBaseline", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_TitleBarShowRejectsCaptionlessBaseline", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_TitleBarVisibilityRequiresCompleteCaption", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_TitleBarShowRejectsPartialCaptionBaseline", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_TitleBarShowPublicPaths", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_TitleBarFrameRefreshDebtRetried", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_TitleBarStaleFrameEntryNotReused", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_TitleBarSameHwndGenerationReuse", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_ActiveFramePairRefusesMismatch", IncludeTitleBarTests
            TST_CertRunCase "TST_Case_TitleBarApiErrorCapture", IncludeTitleBarTests
        End If

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
    'Log successful completion before restoration
        TST_Log CallerProc, "PASS", "All requested regression cases passed"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Attempt to restore the original pre-test UI state. Both results start
    'FALSE, so a step that raised past this boundary counts as failed.
        RestoreOK = False
        FrameRestored = False

        On Error Resume Next
        RestoreOK = TST_RestoreState( _
            RibbonKnown:=SavedRibbonKnown, _
            RibbonVisible:=SavedRibbonVisible, _
            StatusBarVisible:=SavedStatusBarVisible, _
            ScrollBarsVisible:=SavedScrollBarsVisible, _
            FormulaBarVisible:=SavedFormulaBarVisible, _
            WindowCount:=SavedWindowCount, _
            HeadingsVisible:=SavedHeadingsVisible, _
            WorkbookTabsVisible:=SavedWorkbookTabsVisible, _
            GridlinesVisible:=SavedGridlinesVisible, _
            TitleBarKnown:=SavedTitleBarKnown, _
            TitleBarVisible:=SavedTitleBarVisible, _
            Findings:=RestoreFindings)

    'Put the entry frame's exact style back through the harness. The
    'restore above goes through the API under test, and a defect there
    'must not be able to leave the host with a hidden title bar.
        FrameRestored = TST_RestoreTitleBarStyle( _
            EntryHwnd, EntryFrameStyle, EntryFrameCaptured, FrameRestoreMsg)
        On Error GoTo 0

    'Restore ScreenUpdating before leaving the harness
        Application.ScreenUpdating = OldScreenUpdating

    'A restoration step that did not complete fails the pack, after any case
    'failure
        TST_RecordRestoreFailure _
            RestoreOK, RestoreFindings, CallerProc, _
            FailNumber, FailSource, FailDescription

    'A frame that cannot be put back fails the pack, after any case failure
        TST_RecordCleanupFailure _
            FrameRestored, FrameRestoreMsg, CallerProc, _
            FailNumber, FailSource, FailDescription

        If FailNumber <> 0 Then
            HasFailure = True
        End If

    'Raise the captured failure after restoration when needed
        If HasFailure Then
            Err.Raise FailNumber, FailSource, FailDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture failure information so it can be re-raised after restoration
        HasFailure = True
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description & _
                          IIf(Erl <> 0, " | Line: " & CStr(Erl), vbNullString)

    'Log the failure immediately
        TST_Log CallerProc, "FAIL", _
            CStr(FailNumber) & ": " & FailDescription & _
            IIf(Len(FailSource) > 0, " | Source: " & FailSource, vbNullString)

        Resume SafeExit

End Sub

'
'------------------------------------------------------------------------------
'
'                               REGRESSION CASES
'
'------------------------------------------------------------------------------
'

Private Sub TST_Case_CertificationCleanupUsesBaseline()

'
'------------------------------------------------------------------------------
'                    VERIFY CLEANUP USES THE ENTRY BASELINE
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that the certification cleanup verdict compares the host with the
'   state observed on entry, rather than requiring an assumed ideal.
'
' WHY THIS EXISTS
'   Cleanup required Application.ScreenUpdating to be True. A run started from
'   within a quiet-update scope therefore failed certification even though the
'   regression pack had correctly restored the suppressed value it found.
'
'   The damage was to the verdict's credibility rather than to the host: a
'   counter that fires when nothing is wrong is a counter a reader stops
'   believing, which defeats the verdict from the opposite direction to a missed
'   failure.
'
'   The case drives TST_CertEvaluateCleanup directly, on a baseline and a record
'   of its own. Reaching the same decision through
'   Test_EXCEL_UI_RunReleaseCertification would require a full destructive run
'   to assert one comparison, and could not run from inside the pack at all.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Suppresses screen updating and asserts a matching baseline is clean.
'   - Asserts a mismatched baseline is reported as a finding naming both
'     values.
'   - Restores the entry value on every path.
'
' ERROR POLICY
'   - Raises on assertion failure, after restoration.
'
' DEPENDENCIES
'   - Application.ScreenUpdating
'   - TST_CertCaptureBaseline
'   - TST_CertEvaluateCleanup
'   - TST_CertResetRecord
'   - TST_CertEntryCodes
'   - TST_CertEntrySummary
'   - TST_CertNoteHostFailure
'   - TST_AssertBooleanEquals
'   - TST_AssertTrue
'   - TST_Log
'
' NOTES
'   Changes Application.ScreenUpdating on purpose and puts the entry value back
'   in EXIT PROCEDURE. A value that does not read back as restored fails the
'   case through TST_CertNoteHostFailure.
'
' HISTORY
'   2026-11-18 - Drives the retained-window baseline and records findings (#35).
'   2026-08-21
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_Case_CertificationCleanupUsesBaseline"

    Dim EntryScreenUpdating As Boolean          'Value to restore on exit
    Dim Base                As tCertBaseline    'Baseline under test
    Dim Rec                 As tCertRecord      'Record under test
    Dim CleanupOK           As Boolean          'Result under test

    Dim HasFailure      As Boolean  'TRUE when a test failure occurred
    Dim FailNumber      As Long     'Captured failure number
    Dim FailSource      As String   'Captured failure source
    Dim FailDescription As String   'Captured failure description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

        TST_Log PROC_NAME, "START", _
            "Validating that cleanup is judged against the entry state"

        EntryScreenUpdating = Application.ScreenUpdating

'------------------------------------------------------------------------------
' SUPPRESSED STATE MATCHING ITS BASELINE IS CLEAN
'------------------------------------------------------------------------------
    'This is the case the previous implementation failed: screen updating is
    'suppressed, and that is exactly what the baseline says it should be.
        Application.ScreenUpdating = False

        TST_AssertBooleanEquals _
            True, TST_CertCaptureBaseline(Base, Rec), _
            "CertificationCleanup.BaselineCaptured"

        CleanupOK = TST_CertEvaluateCleanup(Base, Rec)

        TST_AssertBooleanEquals _
            True, CleanupOK, "CertificationCleanup.SuppressedMatchingBaselineIsClean"

        TST_AssertTrue _
            (Rec.FindingCount = 0), _
            "CertificationCleanup.NoFindingWhenClean"

'------------------------------------------------------------------------------
' A GENUINE DIFFERENCE IS STILL REPORTED
'------------------------------------------------------------------------------
    'Same host state, opposite baseline: the run would have changed it, so this
    'must fail. Loosening the check must not have disabled it.
        TST_AssertTrue _
            Base.AppKnown(TST_CERT_APP_SCREEN), _
            "CertificationCleanup.ScreenUpdatingWasRead"

        Base.AppValue(TST_CERT_APP_SCREEN) = True

        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), _
            "CertificationCleanup.RecordReset"

        CleanupOK = TST_CertEvaluateCleanup(Base, Rec)

        TST_AssertBooleanEquals _
            False, CleanupOK, "CertificationCleanup.GenuineDifferenceReported"

        TST_AssertTrue _
            (InStr(1, TST_CertEntryCodes(Rec, TEST_CERT_ENTRY_FINDING), _
                "|app.ScreenUpdating|", vbBinaryCompare) > 0), _
            "CertificationCleanup.FindingNamesTheProperty"

    'The detail must name both values, or a real leak cannot be diagnosed from
    'the evidence file alone
        TST_AssertTrue _
            (InStr(1, TST_CertEntrySummary(Rec, TEST_CERT_ENTRY_FINDING), _
                "ScreenUpdating changed from True to False", vbBinaryCompare) > 0), _
            "CertificationCleanup.DetailNamesBothValues"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "Cleanup compared the entry state and still reported a real change"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Restore the value found on entry, whatever happened above
        On Error Resume Next
        Application.ScreenUpdating = EntryScreenUpdating
        On Error GoTo 0

        If Application.ScreenUpdating <> EntryScreenUpdating Then
            TST_CertNoteHostFailure PROC_NAME, _
                "ScreenUpdating could not be restored to " & _
                CStr(EntryScreenUpdating), _
                HasFailure, FailNumber, FailSource, FailDescription
        End If

    'Raise the captured failure after restoration when needed
        If HasFailure Then
            Err.Raise FailNumber, FailSource, FailDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        HasFailure = True

        Resume SafeExit

End Sub

Private Sub TST_Case_CertBaselineMatchesUntouchedHost()

'
'------------------------------------------------------------------------------
'                 VERIFY A BASELINE MATCHES AN UNTOUCHED HOST
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that a baseline captured from the host and compared at once with the
'   host finds nothing, compared something, and names what it cannot compare.
'
' WHY THIS EXISTS
'   A comparison that always reported a difference would make every other
'   cleanup case pass for the wrong reason, and one that compared nothing would
'   make cleanup=OK mean nothing. This case holds both ends: a clean result, a
'   count of comparisons made, and the unverified surfaces stated in both
'   evidence documents.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   1  capture     every window is retained, the counts equal the host's, and
'                  the four application properties and the active window are
'                  known
'   2  compare     no finding, and several comparisons completed
'   3  evidence    the ribbon and frame-registry scopes are listed as
'                  unverified, in the JSON and in the text report, and do not
'                  fail cleanup
'
' ERROR POLICY
'   - Raises on assertion failure. The case changes nothing in the host.
'
' DEPENDENCIES
'   - TST_CertCaptureBaseline
'   - TST_CertEvaluateCleanup
'   - TST_CertComposeEvidence
'
' NOTES
'   The baseline and the record are local. The record of the certification run
'   executing this case is not touched.
'
' CALLED FROM
'   - TST_RunRegressionPack
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_Case_CertBaselineMatchesUntouchedHost"

    Dim Base        As tCertBaseline    'Baseline under test
    Dim Rec         As tCertRecord      'Record under test
    Dim PropIdx     As Long             'Cursor over the application properties
    Dim KnownCount  As Long             'Application properties read

    Dim UnitsFailed     As Long     'Composed failed-unit count
    Dim Complete        As Boolean  'Composed completeness
    Dim Passed          As Boolean  'Composed verdict
    Dim Verdict         As String   'Composed RESULT line
    Dim CleanupDetail   As String   'Composed cleanup detail
    Dim RecordingDetail As String   'Composed recording failure
    Dim JsonText        As String   'Composed JSON evidence
    Dim ReportText      As String   'Composed text evidence

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "START", _
            "Validating that an untouched host matches its own baseline"

'------------------------------------------------------------------------------
' CAPTURE
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals True, TST_CertCaptureBaseline(Base, Rec), _
            PROC_NAME & ".Captured"

        TST_AssertTrue (Base.BookCount = Application.Workbooks.Count), _
            PROC_NAME & ".WorkbookCount"

        TST_AssertTrue (Base.WindowCount = Application.Windows.Count), _
            PROC_NAME & ".WindowCount"

    'Every window is retained by object, so the count is not all that is kept
        TST_AssertTrue (Base.WindowCount >= 1), PROC_NAME & ".AWindowIsOpen"

        TST_AssertTrue (Not Base.Win(1) Is Nothing), PROC_NAME & ".WindowRetained"

        For PropIdx = 1 To TST_CERT_APP_COUNT
            If Base.AppKnown(PropIdx) Then
                KnownCount = KnownCount + 1
            End If
        Next PropIdx

        TST_AssertTrue (KnownCount = TST_CERT_APP_COUNT), _
            PROC_NAME & ".EveryApplicationPropertyRead"

        TST_AssertBooleanEquals True, Base.ActiveKnown, PROC_NAME & ".ActiveWindowKnown"

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals True, TST_CertEvaluateCleanup(Base, Rec), _
            PROC_NAME & ".Clean"

        TST_AssertTrue (Rec.FindingCount = 0), PROC_NAME & ".NoFinding"

    'cleanup=OK is only as strong as what was compared
        TST_AssertTrue (Rec.CheckCount >= 6), PROC_NAME & ".ComparisonsWereMade"

'------------------------------------------------------------------------------
' WHAT CANNOT BE COMPARED IS NAMED
'------------------------------------------------------------------------------
        TST_AssertTrue _
            (InStr(1, TST_CertEntryCodes(Rec, TEST_CERT_ENTRY_UNVERIFIED), _
                "|ribbon.scope|", vbBinaryCompare) > 0), _
            PROC_NAME & ".RibbonScopeNamed"

        TST_AssertTrue _
            (InStr(1, TST_CertEntryCodes(Rec, TEST_CERT_ENTRY_UNVERIFIED), _
                "|frameRegistry.scope|", vbBinaryCompare) > 0), _
            PROC_NAME & ".FrameRegistryScopeNamed"

    'A record that never compared its case inventory is not a complete pass, so
    'the comparison of an empty inventory is made first
        TST_AssertBooleanEquals True, TST_CertEvaluateInventory(Rec), _
            PROC_NAME & ".Inventory.Compared"

    'An unverified surface does not fail cleanup, and is in both documents
        TST_CertComposeEvidence _
            Rec:=Rec, _
            CleanupOK:=True, _
            CleanupDetail:=CleanupDetail, _
            UnitsFailed:=UnitsFailed, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            RecordingDetail:=RecordingDetail, _
            JsonText:=JsonText, _
            ReportText:=ReportText

        TST_AssertBooleanEquals True, Passed, PROC_NAME & ".Evidence.Passed"

        TST_AssertTrue _
            (InStr(1, Verdict, " cleanup=OK", vbBinaryCompare) > 0), _
            PROC_NAME & ".Evidence.CleanupOK"

        TST_AssertTrue _
            (InStr(1, JsonText, """cleanupFindings"":[]", vbBinaryCompare) > 0), _
            PROC_NAME & ".Evidence.JsonNoFindings"

        TST_AssertTrue _
            (InStr(1, JsonText, """code"":""ribbon.scope""", vbBinaryCompare) > 0), _
            PROC_NAME & ".Evidence.JsonListsUnverified"

        TST_AssertTrue _
            (InStr(1, JsonText, """cleanupChecked"":0", vbBinaryCompare) = 0), _
            PROC_NAME & ".Evidence.JsonCountsComparisons"

        TST_AssertTrue _
            (InStr(1, ReportText, vbNewLine & "  UNVERIFIED  ribbon.scope | ", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".Evidence.ReportListsUnverified"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "An untouched host matched its baseline, and the evidence named what it could not compare"

End Sub

Private Sub TST_Case_CertCleanupDetectsLeakedAndReplacedWindows()

'
'------------------------------------------------------------------------------
'                 VERIFY LEAKED AND REPLACED WINDOWS ARE FOUND
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that cleanup reports a window the run leaked, and a window that
'   another replaced while the count stayed the same.
'
' WHY THIS EXISTS
'   A leaked window created by ThisWorkbook.NewWindow leaves Workbooks.Count
'   unchanged, and a closed window replaced by another leaves
'   Application.Windows.Count unchanged. Neither was visible to a comparison of
'   counts and a single anchor window (#35).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A  leaked window     a baseline, a new window, a comparison: the window
'                        count, the unexpected window and the changed active
'                        window are reported, and no entry window is missing
'   B  replaced window   a baseline that holds a temporary window, that window
'                        closed and another opened: the closed one is missing
'                        and the new one unexpected, with no count finding
'   C  recovery          the temporary windows are closed, the entry window is
'                        active again, and the host matches its baseline
'
' ERROR POLICY
'   - Raises on assertion failure, after closing every window it opened and
'     making the entry window active again.
'
' DEPENDENCIES
'   - TST_CertCaptureBaseline
'   - TST_CertEvaluateCleanup
'   - TST_CertRestoreActiveWindow
'   - TST_SafeCloseWindow
'
' NOTES
'   Every baseline and record is local. Windows are matched through retained
'   objects, so the case holds if Windows reissues the handle of the window it
'   closed to the one it opens next.
'
' CALLED FROM
'   - TST_RunRegressionPack
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_Case_CertCleanupDetectsLeakedAndReplacedWindows"

    Dim EntryBase       As tCertBaseline    'Baseline of the host as found
    Dim ReplaceBase     As tCertBaseline    'Baseline that holds a temporary window
    Dim EntryRec        As tCertRecord      'Record of the entry capture
    Dim LeakRec         As tCertRecord      'Findings of scenario A
    Dim ReplaceRec      As tCertRecord      'Findings of scenario B
    Dim RecoverRec      As tCertRecord      'Findings of the recovery
    Dim CleanRec        As tCertRecord      'Findings after recovery
    Dim ScratchRec      As tCertRecord      'Record of the baseline in scenario B
    Dim LeakedWindow    As Window           'Window scenario A leaks
    Dim FirstTemp       As Window           'Window scenario B puts in the baseline
    Dim SecondTemp      As Window           'Window scenario B replaces it with
    Dim LeakCodes       As String           'Finding identifiers of scenario A
    Dim ReplaceCodes    As String           'Finding identifiers of scenario B
    Dim EntryCaptured   As Boolean          'TRUE once the entry baseline exists

    Dim HasFailure      As Boolean  'TRUE when a test failure occurred
    Dim FailNumber      As Long     'Captured failure number
    Dim FailSource      As String   'Captured failure source
    Dim FailDescription As String   'Captured failure description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

        TST_Log PROC_NAME, "START", _
            "Validating that a leaked or replaced window is reported"

        EntryCaptured = TST_CertCaptureBaseline(EntryBase, EntryRec)

        TST_AssertBooleanEquals True, EntryCaptured, PROC_NAME & ".EntryCaptured"

        TST_AssertBooleanEquals True, EntryBase.ActiveKnown, _
            PROC_NAME & ".EntryActiveWindowKnown"

'------------------------------------------------------------------------------
' A - A LEAKED WINDOW
'------------------------------------------------------------------------------
        Set LeakedWindow = ThisWorkbook.NewWindow

        If LeakedWindow Is Nothing Then
            Err.Raise TEST_CERT_ERR_BASE + 60, PROC_NAME, _
                "ThisWorkbook.NewWindow did not return a temporary window"
        End If

        TST_WaitUI TEST_WAIT_SECONDS

        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(EntryBase, LeakRec), _
            PROC_NAME & ".Leak.NotClean"

        LeakCodes = TST_CertEntryCodes(LeakRec, TEST_CERT_ENTRY_FINDING)

        TST_AssertTrue (InStr(1, LeakCodes, "|windows.count|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Leak.CountChanged"

        TST_AssertTrue (InStr(1, LeakCodes, "|window.unexpected|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Leak.WindowUnexpected"

        TST_AssertTrue (InStr(1, LeakCodes, "|activeWindow.changed|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Leak.ActiveWindowChanged"

        TST_AssertTrue (InStr(1, LeakCodes, "|window.missing|", vbBinaryCompare) = 0), _
            PROC_NAME & ".Leak.NoEntryWindowMissing"

    'Close it, then make the entry window active again, as the runner does
        TST_SafeCloseWindow LeakedWindow
        TST_WaitUI TEST_WAIT_SECONDS

        TST_CertRestoreActiveWindow EntryBase, RecoverRec

        TST_AssertTrue (RecoverRec.FindingCount = 0), _
            PROC_NAME & ".Leak.ActiveWindowRestored"

'------------------------------------------------------------------------------
' B - A WINDOW REPLACED WHILE THE COUNT STAYS THE SAME
'------------------------------------------------------------------------------
        Set FirstTemp = ThisWorkbook.NewWindow

        If FirstTemp Is Nothing Then
            Err.Raise TEST_CERT_ERR_BASE + 61, PROC_NAME, _
                "ThisWorkbook.NewWindow did not return the first temporary window"
        End If

        TST_WaitUI TEST_WAIT_SECONDS

        TST_AssertBooleanEquals True, TST_CertCaptureBaseline(ReplaceBase, ScratchRec), _
            PROC_NAME & ".Replace.Captured"

        TST_SafeCloseWindow FirstTemp
        TST_WaitUI TEST_WAIT_SECONDS

        Set SecondTemp = ThisWorkbook.NewWindow

        If SecondTemp Is Nothing Then
            Err.Raise TEST_CERT_ERR_BASE + 62, PROC_NAME, _
                "ThisWorkbook.NewWindow did not return the second temporary window"
        End If

        TST_WaitUI TEST_WAIT_SECONDS

        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(ReplaceBase, ReplaceRec), _
            PROC_NAME & ".Replace.NotClean"

        ReplaceCodes = TST_CertEntryCodes(ReplaceRec, TEST_CERT_ENTRY_FINDING)

    'The count matches, which is exactly why it cannot be the only comparison
        TST_AssertTrue (InStr(1, ReplaceCodes, "|windows.count|", vbBinaryCompare) = 0), _
            PROC_NAME & ".Replace.CountUnchanged"

        TST_AssertTrue (InStr(1, ReplaceCodes, "|window.missing|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Replace.EntryWindowMissing"

        TST_AssertTrue (InStr(1, ReplaceCodes, "|window.unexpected|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Replace.WindowUnexpected"

    'Findings are in the order the comparison runs: an entry window is judged
    'before a window nothing accounts for
        TST_AssertTrue _
            (InStr(1, ReplaceCodes, "|window.missing|", vbBinaryCompare) < _
             InStr(1, ReplaceCodes, "|window.unexpected|", vbBinaryCompare)), _
            PROC_NAME & ".Replace.DeterministicOrder"

'------------------------------------------------------------------------------
' C - THE HOST IS BACK AT ITS BASELINE
'------------------------------------------------------------------------------
        TST_SafeCloseWindow SecondTemp
        TST_WaitUI TEST_WAIT_SECONDS

        TST_CertRestoreActiveWindow EntryBase, RecoverRec

        TST_AssertBooleanEquals True, TST_CertEvaluateCleanup(EntryBase, CleanRec), _
            PROC_NAME & ".Recovered.Clean"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "A leaked window and a replaced window were both reported, and the host was put back"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Close whatever is still open, whatever happened above
        On Error Resume Next
        TST_SafeCloseWindow LeakedWindow
        TST_SafeCloseWindow FirstTemp
        TST_SafeCloseWindow SecondTemp
        On Error GoTo 0

    'The entry window must be active again; a window that could not be closed
    'or activated leaves Excel altered, which fails this case
        If EntryCaptured Then

            TST_CertRestoreActiveWindow EntryBase, RecoverRec

            If RecoverRec.FindingCount > 0 Then
                TST_CertNoteHostFailure PROC_NAME, _
                    "the entry window could not be made active again | " & _
                    TST_CertEntrySummary(RecoverRec, TEST_CERT_ENTRY_FINDING), _
                    HasFailure, FailNumber, FailSource, FailDescription
            End If

            If Application.Windows.Count <> EntryBase.WindowCount Then
                TST_CertNoteHostFailure PROC_NAME, _
                    "a temporary window is still open; Application.Windows.Count is " & _
                    CStr(Application.Windows.Count) & ", not " & _
                    CStr(EntryBase.WindowCount), _
                    HasFailure, FailNumber, FailSource, FailDescription
            End If

        End If

    'Raise the captured failure after cleanup when needed
        If HasFailure Then
            Err.Raise FailNumber, FailSource, FailDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        HasFailure = True

        Resume SafeExit

End Sub

Private Sub TST_Case_CertCleanupDetectsPropertyDrift()

'
'------------------------------------------------------------------------------
'                        VERIFY PROPERTY DRIFT IS FOUND
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that cleanup reports an application-level property and a
'   window-level property left altered, naming both values, in a fixed order.
'
' WHY THIS EXISTS
'   Status Bar, Scroll Bars, Formula Bar, Headings, Workbook Tabs and
'   Gridlines could be left altered with cleanup=OK, because only the workbook
'   count and ScreenUpdating were compared (#35).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A  application    Application.DisplayStatusBar inverted: reported with
'                     both values
'   B  window         DisplayWorkbookTabs of the entry active window inverted:
'                     reported with both values
'   C  both           reported together, the application property first
'   D  restored       the host matches its baseline again
'
' ERROR POLICY
'   - Raises on assertion failure, after restoring both properties and
'     checking that they read back as found.
'
' DEPENDENCIES
'   - TST_CertCaptureBaseline
'   - TST_CertEvaluateCleanup
'
' NOTES
'   The case writes the properties itself, never through the API under test,
'   and puts them back itself.
'
' CALLED FROM
'   - TST_RunRegressionPack
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_Case_CertCleanupDetectsPropertyDrift"

    Dim Base                As tCertBaseline    'Baseline of the host as found
    Dim Rec                 As tCertRecord      'Record of the capture
    Dim AppRec              As tCertRecord      'Findings of scenario A
    Dim WinRec              As tCertRecord      'Findings of scenario B
    Dim BothRec             As tCertRecord      'Findings of scenario C
    Dim CleanRec            As tCertRecord      'Findings after restoration
    Dim TabsWindow          As Object           'Entry active window, retained
    Dim EntryStatusBar      As Boolean          'DisplayStatusBar as found
    Dim EntryTabs           As Boolean          'DisplayWorkbookTabs as found
    Dim StatusBarAltered    As Boolean          'TRUE while the status bar is inverted
    Dim TabsAltered         As Boolean          'TRUE while the tabs are inverted
    Dim BothCodes           As String           'Finding identifiers of scenario C
    Dim ActiveIdx           As Long             'Index of the entry active window
    Dim Captured            As Boolean          'TRUE once the baseline exists
    Dim ValuesRead          As Boolean          'TRUE once the values found are known

    Dim HasFailure      As Boolean  'TRUE when a test failure occurred
    Dim FailNumber      As Long     'Captured failure number
    Dim FailSource      As String   'Captured failure source
    Dim FailDescription As String   'Captured failure description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

        TST_Log PROC_NAME, "START", _
            "Validating that an altered application or window property is reported"

        Captured = TST_CertCaptureBaseline(Base, Rec)

        TST_AssertBooleanEquals True, Captured, PROC_NAME & ".Captured"

        TST_AssertBooleanEquals True, Base.AppKnown(TST_CERT_APP_STATUSBAR), _
            PROC_NAME & ".StatusBarWasRead"

        TST_AssertBooleanEquals True, Base.ActiveKnown, PROC_NAME & ".ActiveWindowKnown"

        ActiveIdx = Base.ActiveIndex

        TST_AssertBooleanEquals True, Base.WinPropKnown(ActiveIdx, TST_CERT_WINPROP_TABS), _
            PROC_NAME & ".WorkbookTabsWasRead"

        Set TabsWindow = Base.Win(ActiveIdx)

        EntryStatusBar = Base.AppValue(TST_CERT_APP_STATUSBAR)
        EntryTabs = Base.WinPropValue(ActiveIdx, TST_CERT_WINPROP_TABS)

        ValuesRead = True

'------------------------------------------------------------------------------
' A - AN APPLICATION PROPERTY
'------------------------------------------------------------------------------
        Application.DisplayStatusBar = Not EntryStatusBar
        StatusBarAltered = True

        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(Base, AppRec), _
            PROC_NAME & ".App.NotClean"

        TST_AssertTrue _
            (InStr(1, TST_CertEntryCodes(AppRec, TEST_CERT_ENTRY_FINDING), _
                "|app.DisplayStatusBar|", vbBinaryCompare) > 0), _
            PROC_NAME & ".App.Named"

        TST_AssertTrue _
            (InStr(1, TST_CertEntrySummary(AppRec, TEST_CERT_ENTRY_FINDING), _
                "DisplayStatusBar changed from " & CStr(EntryStatusBar) & _
                " to " & CStr(Not EntryStatusBar), vbBinaryCompare) > 0), _
            PROC_NAME & ".App.NamesBothValues"

        Application.DisplayStatusBar = EntryStatusBar
        StatusBarAltered = False

'------------------------------------------------------------------------------
' B - A WINDOW PROPERTY
'------------------------------------------------------------------------------
        TabsWindow.DisplayWorkbookTabs = Not EntryTabs
        TabsAltered = True

        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(Base, WinRec), _
            PROC_NAME & ".Window.NotClean"

        TST_AssertTrue _
            (InStr(1, TST_CertEntryCodes(WinRec, TEST_CERT_ENTRY_FINDING), _
                "|window.DisplayWorkbookTabs|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Window.Named"

        TST_AssertTrue _
            (InStr(1, TST_CertEntrySummary(WinRec, TEST_CERT_ENTRY_FINDING), _
                "DisplayWorkbookTabs changed from " & CStr(EntryTabs) & _
                " to " & CStr(Not EntryTabs), vbBinaryCompare) > 0), _
            PROC_NAME & ".Window.NamesBothValues"

        TabsWindow.DisplayWorkbookTabs = EntryTabs
        TabsAltered = False

'------------------------------------------------------------------------------
' C - BOTH, IN A FIXED ORDER
'------------------------------------------------------------------------------
        Application.DisplayStatusBar = Not EntryStatusBar
        StatusBarAltered = True
        TabsWindow.DisplayWorkbookTabs = Not EntryTabs
        TabsAltered = True

        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(Base, BothRec), _
            PROC_NAME & ".Both.NotClean"

        BothCodes = TST_CertEntryCodes(BothRec, TEST_CERT_ENTRY_FINDING)

        TST_AssertTrue _
            (InStr(1, BothCodes, "|app.DisplayStatusBar|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Both.AppReported"

        TST_AssertTrue _
            (InStr(1, BothCodes, "|window.DisplayWorkbookTabs|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Both.WindowReported"

        TST_AssertTrue _
            (InStr(1, BothCodes, "|app.DisplayStatusBar|", vbBinaryCompare) < _
             InStr(1, BothCodes, "|window.DisplayWorkbookTabs|", vbBinaryCompare)), _
            PROC_NAME & ".Both.DeterministicOrder"

        Application.DisplayStatusBar = EntryStatusBar
        StatusBarAltered = False
        TabsWindow.DisplayWorkbookTabs = EntryTabs
        TabsAltered = False

'------------------------------------------------------------------------------
' D - RESTORED
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals True, TST_CertEvaluateCleanup(Base, CleanRec), _
            PROC_NAME & ".Restored.Clean"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "An altered application property and window property were both reported with their values"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Put both properties back, whatever happened above
        On Error Resume Next
        If StatusBarAltered Then
            Application.DisplayStatusBar = EntryStatusBar
        End If

        If TabsAltered Then
            TabsWindow.DisplayWorkbookTabs = EntryTabs
        End If
        On Error GoTo 0

    'A property that did not read back as found leaves Excel altered
        If ValuesRead Then

            If Application.DisplayStatusBar <> EntryStatusBar Then
                TST_CertNoteHostFailure PROC_NAME, _
                    "DisplayStatusBar could not be restored to " & _
                    CStr(EntryStatusBar), _
                    HasFailure, FailNumber, FailSource, FailDescription
            End If

            If TabsWindow.DisplayWorkbookTabs <> EntryTabs Then
                TST_CertNoteHostFailure PROC_NAME, _
                    "DisplayWorkbookTabs could not be restored to " & _
                    CStr(EntryTabs), _
                    HasFailure, FailNumber, FailSource, FailDescription
            End If

        End If

    'Raise the captured failure after restoration when needed
        If HasFailure Then
            Err.Raise FailNumber, FailSource, FailDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        HasFailure = True

        Resume SafeExit

End Sub

Private Sub TST_Case_CertCleanupDetectsTitleBarMismatch()

'
'------------------------------------------------------------------------------
'                     VERIFY A TITLE BAR MISMATCH IS FOUND
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that cleanup reports a title bar, an owned frame bit and a frame
'   registry state that differ from the baseline.
'
' WHY THIS EXISTS
'   A title bar left hidden, or carrying the wrong owned frame bits, or a
'   pending frame refresh, could coexist with cleanup=OK (#35).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A  caption       the baseline records the caption bits inverted: both
'                    the visibility and the owned bits are reported
'   B  system menu   only WS_SYSMENU differs: the owned bits are reported and
'                    the visibility is not
'   C  registry      the baseline records the opposite refresh debt and
'                    component ownership: both are reported
'   D  untouched     with every record put back, nothing is reported
'
' ERROR POLICY
'   - Raises on assertion failure.
'
' DEPENDENCIES
'   - TST_CertCaptureBaseline
'   - TST_CertEvaluateCleanup
'
' NOTES
'   The fault is injected into the local baseline record, never into a frame:
'   the live title bar is only read, so no path of this case can leave Excel
'   with a hidden title bar. The write and the refresh of a real frame are
'   covered by the title-bar cases.
'
' CALLED FROM
'   - TST_RunRegressionPack
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_Case_CertCleanupDetectsTitleBarMismatch"

    Dim Base        As tCertBaseline    'Baseline whose record is altered
    Dim Rec         As tCertRecord      'Record of the capture
    Dim CaptionRec  As tCertRecord      'Findings of scenario A
    Dim MenuRec     As tCertRecord      'Findings of scenario B
    Dim RegistryRec As tCertRecord      'Findings of scenario C
    Dim CleanRec    As tCertRecord      'Findings of scenario D
    Dim ActiveIdx   As Long             'Index of the entry active window
    Dim Codes       As String           'Finding identifiers of a scenario

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "START", _
            "Validating that a title-bar or frame-state mismatch is reported"

        TST_AssertBooleanEquals True, TST_CertCaptureBaseline(Base, Rec), _
            PROC_NAME & ".Captured"

        TST_AssertBooleanEquals True, Base.ActiveKnown, PROC_NAME & ".ActiveWindowKnown"

        ActiveIdx = Base.ActiveIndex

    'The active window's frame is the one the host agrees on, so it is readable
        TST_AssertBooleanEquals True, Base.WinTitleKnown(ActiveIdx), _
            PROC_NAME & ".TitleBarWasRead"

        TST_AssertBooleanEquals True, Base.WinHwndKnown(ActiveIdx), _
            PROC_NAME & ".FrameHandleWasRead"

'------------------------------------------------------------------------------
' A - THE CAPTION BITS DIFFER
'------------------------------------------------------------------------------
        Base.WinStyle(ActiveIdx) = Base.WinStyle(ActiveIdx) Xor TST_WS_CAPTION

        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(Base, CaptionRec), _
            PROC_NAME & ".Caption.NotClean"

        Codes = TST_CertEntryCodes(CaptionRec, TEST_CERT_ENTRY_FINDING)

        TST_AssertTrue (InStr(1, Codes, "|titleBar.visible|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Caption.VisibilityReported"

        TST_AssertTrue (InStr(1, Codes, "|titleBar.ownedBits|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Caption.OwnedBitsReported"

        TST_AssertTrue _
            (InStr(1, TST_CertEntrySummary(CaptionRec, TEST_CERT_ENTRY_FINDING), _
                "title bar visibility changed from", vbBinaryCompare) > 0), _
            PROC_NAME & ".Caption.NamesBothStates"

        Base.WinStyle(ActiveIdx) = Base.WinStyle(ActiveIdx) Xor TST_WS_CAPTION

'------------------------------------------------------------------------------
' B - ONLY AN OWNED FRAME BIT OTHER THAN THE CAPTION DIFFERS
'------------------------------------------------------------------------------
        Base.WinStyle(ActiveIdx) = Base.WinStyle(ActiveIdx) Xor TST_CERT_WS_SYSMENU

        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(Base, MenuRec), _
            PROC_NAME & ".SysMenu.NotClean"

        Codes = TST_CertEntryCodes(MenuRec, TEST_CERT_ENTRY_FINDING)

        TST_AssertTrue (InStr(1, Codes, "|titleBar.ownedBits|", vbBinaryCompare) > 0), _
            PROC_NAME & ".SysMenu.OwnedBitsReported"

        TST_AssertTrue (InStr(1, Codes, "|titleBar.visible|", vbBinaryCompare) = 0), _
            PROC_NAME & ".SysMenu.VisibilityUnchanged"

        Base.WinStyle(ActiveIdx) = Base.WinStyle(ActiveIdx) Xor TST_CERT_WS_SYSMENU

'------------------------------------------------------------------------------
' C - THE FRAME REGISTRY DIFFERS
'------------------------------------------------------------------------------
        Base.WinRegRefresh(ActiveIdx) = Not Base.WinRegRefresh(ActiveIdx)
        Base.WinRegHidden(ActiveIdx) = Not Base.WinRegHidden(ActiveIdx)

        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(Base, RegistryRec), _
            PROC_NAME & ".Registry.NotClean"

        Codes = TST_CertEntryCodes(RegistryRec, TEST_CERT_ENTRY_FINDING)

        TST_AssertTrue (InStr(1, Codes, "|frame.refreshPending|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Registry.RefreshDebtReported"

        TST_AssertTrue (InStr(1, Codes, "|frame.componentHidden|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Registry.OwnershipReported"

        Base.WinRegRefresh(ActiveIdx) = Not Base.WinRegRefresh(ActiveIdx)
        Base.WinRegHidden(ActiveIdx) = Not Base.WinRegHidden(ActiveIdx)

'------------------------------------------------------------------------------
' D - WITH EVERY RECORD PUT BACK, NOTHING IS REPORTED
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals True, TST_CertEvaluateCleanup(Base, CleanRec), _
            PROC_NAME & ".Untouched.Clean"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "A title-bar mismatch, an owned-bit mismatch and a registry mismatch were each reported"

End Sub

Private Sub TST_Case_CertCleanupHelperFailureIsFinding()

'
'------------------------------------------------------------------------------
'                     VERIFY A HELPER FAILURE IS A FINDING
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that a cleanup helper or stage that fails produces a finding, that
'   the remaining comparisons still run, and that no caller can turn a finding
'   into cleanup=OK.
'
' WHY THIS EXISTS
'   Cleanup ran under On Error Resume Next, so a comparison that raised left
'   the verdict as it was and looked, in the evidence, like one that had found
'   nothing (#35).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A  failed read    the first property read on exit fails: reported as a
'                     finding that carries the helper's message
'   B  failed stage   the window comparison raises: reported as a finding, and
'                     the stages after it still compare
'   C  no baseline    a baseline that was not captured is reported, not assumed
'                     clean
'   D  verdict        the composer reports cleanup=FAILED for a finding even
'                     when the caller passes cleanup OK, and both documents
'                     list it
'   E  storage        a finding that cannot be stored fails the record closed
'
' ERROR POLICY
'   - Raises on assertion failure, after disarming the helper and record
'     faults.
'
' DEPENDENCIES
'   - TST_CertInjectHelperFault
'   - TST_CertInjectRecordFault
'   - TST_CertEvaluateCleanup
'   - TST_CertAddFinding
'   - TST_CertComposeEvidence
'
' NOTES
'   Both faults are one-shot and local to this module or to a local record. The
'   certification run executing this case has its own baseline and record, and
'   neither is touched.
'
' CALLED FROM
'   - TST_RunRegressionPack
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_Case_CertCleanupHelperFailureIsFinding"

    Dim Base        As tCertBaseline    'Baseline of the host as found
    Dim Blank       As tCertBaseline    'A baseline that was never captured
    Dim Rec         As tCertRecord      'Record of the capture
    Dim ReadRec     As tCertRecord      'Findings of scenario A
    Dim StageRec    As tCertRecord      'Findings of scenario B
    Dim BlankRec    As tCertRecord      'Findings of scenario C
    Dim StoreRec    As tCertRecord      'Record of scenario E
    Dim PropIdx     As Long             'Cursor over the properties
    Dim KnownCount  As Long             'Application properties read
    Dim MinChecks   As Long             'Comparisons a surviving stage run makes
    Dim Stored      As Boolean          'Result of storing a finding

    Dim UnitsFailed     As Long     'Composed failed-unit count
    Dim Complete        As Boolean  'Composed completeness
    Dim Passed          As Boolean  'Composed verdict
    Dim Verdict         As String   'Composed RESULT line
    Dim CleanupDetail   As String   'Composed cleanup detail
    Dim RecordingDetail As String   'Composed recording failure
    Dim JsonText        As String   'Composed JSON evidence
    Dim ReportText      As String   'Composed text evidence

    Dim HasFailure      As Boolean  'TRUE when a test failure occurred
    Dim FailNumber      As Long     'Captured failure number
    Dim FailSource      As String   'Captured failure source
    Dim FailDescription As String   'Captured failure description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

        TST_Log PROC_NAME, "START", _
            "Validating that a failing cleanup helper is a finding, not a clean verdict"

        TST_AssertBooleanEquals True, TST_CertCaptureBaseline(Base, Rec), _
            PROC_NAME & ".Captured"

'------------------------------------------------------------------------------
' A - A FAILED READ
'------------------------------------------------------------------------------
        TST_CertInjectHelperFault TST_CERT_HELPER_FAULT_READ

        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(Base, ReadRec), _
            PROC_NAME & ".Read.NotClean"

        TST_AssertTrue _
            (InStr(1, TST_CertEntryCodes(ReadRec, TEST_CERT_ENTRY_FINDING), _
                "|app.DisplayStatusBar.read|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Read.Reported"

        TST_AssertTrue _
            (InStr(1, TST_CertEntrySummary(ReadRec, TEST_CERT_ENTRY_FINDING), _
                "injected cleanup helper failure", vbBinaryCompare) > 0), _
            PROC_NAME & ".Read.CarriesTheHelperMessage"

        TST_AssertBooleanEquals False, TST_CertTakeHelperFault(TST_CERT_HELPER_FAULT_READ), _
            PROC_NAME & ".Read.OneShot"

'------------------------------------------------------------------------------
' B - A FAILED STAGE
'------------------------------------------------------------------------------
        TST_CertInjectHelperFault TST_CERT_HELPER_FAULT_STAGE

        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(Base, StageRec), _
            PROC_NAME & ".Stage.NotClean"

        TST_AssertTrue _
            (InStr(1, TST_CertEntryCodes(StageRec, TEST_CERT_ENTRY_FINDING), _
                "|cleanup.windows|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Stage.Reported"

        TST_AssertTrue _
            (InStr(1, TST_CertEntrySummary(StageRec, TEST_CERT_ENTRY_FINDING), _
                "injected cleanup stage failure", vbBinaryCompare) > 0), _
            PROC_NAME & ".Stage.CarriesTheErrorText"

    'The stages after the failed one still compared: the snapshot check, both
    'counts, every known application property, and the active window
        For PropIdx = 1 To TST_CERT_APP_COUNT
            If Base.AppKnown(PropIdx) Then
                KnownCount = KnownCount + 1
            End If
        Next PropIdx

        MinChecks = 3 + KnownCount + IIf(Base.ActiveKnown, 1, 0)

        TST_AssertTrue (StageRec.CheckCount >= MinChecks), _
            PROC_NAME & ".Stage.LaterStagesStillRan"

'------------------------------------------------------------------------------
' C - NO BASELINE
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(Blank, BlankRec), _
            PROC_NAME & ".NoBaseline.NotClean"

        TST_AssertTrue _
            (InStr(1, TST_CertEntryCodes(BlankRec, TEST_CERT_ENTRY_FINDING), _
                "|baseline.unavailable|", vbBinaryCompare) > 0), _
            PROC_NAME & ".NoBaseline.Reported"

'------------------------------------------------------------------------------
' D - THE VERDICT AND BOTH DOCUMENTS
'------------------------------------------------------------------------------
    'Cleanup is passed as OK on purpose: the finding alone must fail it
        TST_CertComposeEvidence _
            Rec:=ReadRec, _
            CleanupOK:=True, _
            CleanupDetail:=CleanupDetail, _
            UnitsFailed:=UnitsFailed, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            RecordingDetail:=RecordingDetail, _
            JsonText:=JsonText, _
            ReportText:=ReportText

        TST_AssertBooleanEquals False, Passed, PROC_NAME & ".Verdict.NotPassed"

        TST_AssertTrue _
            (InStr(1, Verdict, "RESULT: FAIL | ", vbBinaryCompare) = 1) And _
            (InStr(1, Verdict, " cleanup=FAILED", vbBinaryCompare) > 0), _
            PROC_NAME & ".Verdict.CleanupFailed"

        TST_AssertTrue _
            (InStr(1, JsonText, """cleanup"":""FAILED""", vbBinaryCompare) > 0), _
            PROC_NAME & ".Json.CleanupFailed"

        TST_AssertTrue _
            (InStr(1, JsonText, """code"":""app.DisplayStatusBar.read""", vbBinaryCompare) > 0), _
            PROC_NAME & ".Json.ListsTheFinding"

        TST_AssertTrue _
            (InStr(1, ReportText, vbNewLine & "  CLEANUP  app.DisplayStatusBar.read | ", _
                vbBinaryCompare) > 0), _
            PROC_NAME & ".Report.ListsTheFinding"

        TST_AssertTrue _
            (InStr(1, CleanupDetail, "injected cleanup helper failure", vbBinaryCompare) > 0), _
            PROC_NAME & ".Verdict.DetailReturnedToTheCaller"

'------------------------------------------------------------------------------
' E - A FINDING THAT CANNOT BE STORED
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals True, TST_CertResetRecord(StoreRec), _
            PROC_NAME & ".Store.Reset"

        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_FIRST, TEST_CERT_BUFFER_ANY

        Stored = TST_CertAddFinding(StoreRec, "test.unstored", "a finding with no room")

        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_NONE, TEST_CERT_BUFFER_ANY

        TST_AssertBooleanEquals False, Stored, PROC_NAME & ".Store.NotStored"

        TST_AssertBooleanEquals True, StoreRec.RecordFailed, PROC_NAME & ".Store.RecordFlagged"

        CleanupDetail = vbNullString

        TST_CertComposeEvidence _
            Rec:=StoreRec, _
            CleanupOK:=True, _
            CleanupDetail:=CleanupDetail, _
            UnitsFailed:=UnitsFailed, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            RecordingDetail:=RecordingDetail, _
            JsonText:=JsonText, _
            ReportText:=ReportText

        TST_AssertBooleanEquals False, Passed, PROC_NAME & ".Store.NotPassed"
        TST_AssertBooleanEquals False, Complete, PROC_NAME & ".Store.NotComplete"

        TST_AssertTrue _
            (InStr(1, Verdict, "RESULT: FAIL | INCOMPLETE | ", vbBinaryCompare) = 1), _
            PROC_NAME & ".Store.FailIncomplete"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "A failing helper, a failing stage and an unstorable finding each failed cleanup"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'A fault left armed would fail the next comparison or record of the run
    'executing this case, so both are disarmed on every path
        On Error Resume Next
        TST_CertInjectHelperFault TST_CERT_HELPER_FAULT_NONE
        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_NONE, TEST_CERT_BUFFER_ANY
        On Error GoTo 0

    'Raise the captured failure after cleanup when needed
        If HasFailure Then
            Err.Raise FailNumber, FailSource, FailDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        HasFailure = True

        Resume SafeExit

End Sub

Private Sub TST_Case_CertCleanupReportsQuietUpdateResidue()

'
'------------------------------------------------------------------------------
'                   VERIFY QUIET UPDATE RESIDUE IS REPORTED
'------------------------------------------------------------------------------
' PURPOSE
'   Verify the quiet-update handoff of #26: when the suppression write succeeds
'   and its readback fails, ownership is refused, End restores nothing, the
'   host stays suppressed, and the final-baseline comparison reports the
'   mismatch before test-owned recovery.
'
' WHY THIS EXISTS
'   UI_RuntimeBeginQuietUpdate claims a suppression only after a readback
'   confirms it. When the readback fails after a real write, the host is left
'   with ScreenUpdating False and unowned, and no rollback is attempted. That
'   is deliberate, and it is the residue this issue exists to detect (#26, #35).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   1  begin        the write succeeds and the readback fails:
'                   QuietModeChanged stays FALSE and the entry value is
'                   reported TRUE
'   2  host         ScreenUpdating is FALSE
'   3  end          UI_RuntimeEndQuietUpdate performs no restore:
'                   ScreenUpdating is still FALSE
'   4  compare      the comparison, made before any recovery, reports
'                   ScreenUpdating changed from True to False
'   5  recover      the case sets ScreenUpdating back itself, and the
'                   comparison is then clean
'
' ERROR POLICY
'   - Raises on assertion failure, after disarming the seam and setting
'     ScreenUpdating back to the value found on entry.
'
' DEPENDENCIES
'   - UI_InternalInjectQuietUpdateFault
'   - UI_RuntimeBeginQuietUpdate
'   - UI_RuntimeEndQuietUpdate
'   - TST_CertCaptureBaseline
'   - TST_CertEvaluateCleanup
'
' NOTES
'   The seam is one-shot and is disarmed on every path. ScreenUpdating is set
'   back by the case, never by the scope under test, whose restoration is the
'   thing proved absent.
'
' CALLED FROM
'   - TST_RunRegressionPack
'
' HISTORY
'   2026-11-18 - Added (#35).
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_Case_CertCleanupReportsQuietUpdateResidue"

    Dim EntryScreenUpdating As Boolean          'ScreenUpdating as found
    Dim Base                As tCertBaseline    'Baseline taken before the fault
    Dim Rec                 As tCertRecord      'Record of the capture
    Dim ResidueRec          As tCertRecord      'Findings before recovery
    Dim CleanRec            As tCertRecord      'Findings after recovery
    Dim OldValue            As Boolean          'Entry value the scope reports
    Dim Changed             As Boolean          'Ownership the scope claims
    Dim Codes               As String           'Finding identifiers before recovery

    Dim HasFailure      As Boolean  'TRUE when a test failure occurred
    Dim FailNumber      As Long     'Captured failure number
    Dim FailSource      As String   'Captured failure source
    Dim FailDescription As String   'Captured failure description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

        TST_Log PROC_NAME, "START", _
            "Validating that a failed quiet-update readback is reported as residue"

        EntryScreenUpdating = Application.ScreenUpdating

        UI_InternalInjectQuietUpdateFault TST_CERT_QUIET_FAULT_NONE

    'The scope can only own a suppression it starts from an enabled host
        Application.ScreenUpdating = True

        TST_AssertBooleanEquals True, TST_CertCaptureBaseline(Base, Rec), _
            PROC_NAME & ".Captured"

        TST_AssertTrue _
            Base.AppKnown(TST_CERT_APP_SCREEN) And Base.AppValue(TST_CERT_APP_SCREEN), _
            PROC_NAME & ".BaselineRecordsAnEnabledHost"

'------------------------------------------------------------------------------
' THE WRITE SUCCEEDS AND THE READBACK FAILS
'------------------------------------------------------------------------------
        UI_InternalInjectQuietUpdateFault TST_CERT_QUIET_FAULT_READBACK

        OldValue = False
        Changed = True

        UI_RuntimeBeginQuietUpdate OldValue, Changed

        TST_AssertBooleanEquals True, OldValue, PROC_NAME & ".Begin.EntryValue"

        TST_AssertBooleanEquals False, Changed, PROC_NAME & ".Begin.QuietModeChangedStaysFalse"

        TST_AssertApplicationProperty _
            False, "ScreenUpdating", PROC_NAME & ".Begin.HostLeftSuppressed"

'------------------------------------------------------------------------------
' END PERFORMS NO RESTORE
'------------------------------------------------------------------------------
        UI_RuntimeEndQuietUpdate OldValue, Changed

        TST_AssertApplicationProperty _
            False, "ScreenUpdating", PROC_NAME & ".End.NoRestore"

'------------------------------------------------------------------------------
' THE COMPARISON REPORTS THE MISMATCH BEFORE ANY RECOVERY
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals False, TST_CertEvaluateCleanup(Base, ResidueRec), _
            PROC_NAME & ".Residue.NotClean"

        Codes = TST_CertEntryCodes(ResidueRec, TEST_CERT_ENTRY_FINDING)

        TST_AssertTrue (InStr(1, Codes, "|app.ScreenUpdating|", vbBinaryCompare) > 0), _
            PROC_NAME & ".Residue.Reported"

        TST_AssertTrue _
            (InStr(1, TST_CertEntrySummary(ResidueRec, TEST_CERT_ENTRY_FINDING), _
                "ScreenUpdating changed from True to False", vbBinaryCompare) > 0), _
            PROC_NAME & ".Residue.NamesBothValues"

'------------------------------------------------------------------------------
' TEST-OWNED RECOVERY
'------------------------------------------------------------------------------
    'The scope did not own the suppression, so the case sets the host back
        Application.ScreenUpdating = True

        TST_AssertBooleanEquals True, TST_CertEvaluateCleanup(Base, CleanRec), _
            PROC_NAME & ".Recovered.Clean"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "A failed quiet-update readback left the host suppressed, and the comparison reported it before recovery"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Disarm the seam and put ScreenUpdating back to the value found, whatever
    'happened above
        On Error Resume Next
        UI_InternalInjectQuietUpdateFault TST_CERT_QUIET_FAULT_NONE
        Application.ScreenUpdating = EntryScreenUpdating
        On Error GoTo 0

        If Application.ScreenUpdating <> EntryScreenUpdating Then
            TST_CertNoteHostFailure PROC_NAME, _
                "ScreenUpdating could not be restored to " & _
                CStr(EntryScreenUpdating), _
                HasFailure, FailNumber, FailSource, FailDescription
        End If

    'Raise the captured failure after restoration when needed
        If HasFailure Then
            Err.Raise FailNumber, FailSource, FailDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        HasFailure = True

        Resume SafeExit

End Sub

Private Sub TST_Case_CertRecordFailsClosed()

'
'------------------------------------------------------------------------------
'                        VERIFY THE RECORD FAILS CLOSED
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that a certification record that cannot store an entry, or whose
'   buffers disagree with its counts, produces FAIL | INCOMPLETE evidence that
'   names the recording failure, and that a reset starts the next run clean.
'
' WHY THIS EXISTS
'   Recording raised the count before growing the parallel arrays, under On
'   Error Resume Next. A failed growth left a count describing an entry one
'   array did not hold, and the evidence loops read past its end with every
'   error suppressed (#50). A gate that cannot record its own result must
'   fail, never assemble a clean verdict from what is left.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   1  fault shapes      a first allocation with no buffer allocated, the
'                        first allocation of one chosen buffer, a later
'                        growth with every buffer allocated, the growth of
'                        one chosen buffer, and the growth of one chosen
'                        buffer for a skip: each fails closed, and a reset
'                        then gives a clean pass
'   2  independence      a growth fault ignores a first allocation, and a
'                        first-allocation fault ignores a growth
'   3  invariants        a count beyond the buffers, kinds that disagree with
'                        the kind counts and an unknown kind are each
'                        reported, and nothing is indexed past a bound
'   4  isolation         the record of the certification run executing this
'                        case is unchanged
'
' ERROR POLICY
'   - Raises on assertion failure, after disarming the record fault.
'
' DEPENDENCIES
'   - TST_CertCheckRecordFault
'   - TST_CertAssertFailedEvidence
'   - TST_CertInjectRecordFault
'   - TST_CertResetRecord
'   - TST_CertTryAppendEntry
'   - TST_CertRecordIsConsistent
'   - TST_CertComposeEvidence
'
' NOTES
'   Every record here is a local one. The case drives the helpers that
'   certification uses on m_CertRecord, and composes evidence through the
'   same TST_CertComposeEvidence, so what it asserts is what certification
'   writes, while the run executing it records nothing from it.
'
' CALLED FROM
'   - TST_RunRegressionPack
'
' HISTORY
'   2026-11-16 - Added (#50).
'
' UPDATED
'   2026-11-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_Case_CertRecordFailsClosed"

    Dim Rec     As tCertRecord  'Record under test
    Dim Stored  As Boolean      'Result of an append

    Dim UnitsFailed     As Long     'Composed failed-unit count
    Dim Complete        As Boolean  'Composed completeness
    Dim Passed          As Boolean  'Composed verdict
    Dim Verdict         As String   'Composed RESULT line
    Dim RecordingDetail As String   'Composed recording failure
    Dim JsonText        As String   'Composed JSON evidence
    Dim ReportText      As String   'Composed text evidence

    Dim RunEntries      As Long     'Run record: entries on entry
    Dim RunUnits        As Long     'Run record: units on entry
    Dim RunSkips        As Long     'Run record: skips on entry
    Dim RunFailed       As Boolean  'Run record: fatal flag on entry
    Dim RunFailCount    As Long     'Run record: failures on entry

    Dim HasFailure      As Boolean  'TRUE when a test failure occurred
    Dim FailNumber      As Long     'Captured failure number
    Dim FailSource      As String   'Captured failure source
    Dim FailDescription As String   'Captured failure description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

        TST_Log PROC_NAME, "START", _
            "Validating that a certification record that cannot be stored fails closed"

    'The record of the run executing this case, compared again at the end
        RunEntries = m_CertRecord.EntryCount
        RunUnits = m_CertRecord.UnitCount
        RunSkips = m_CertRecord.SkipCount
        RunFailed = m_CertRecord.RecordFailed
        RunFailCount = m_CertRecord.RecordFailCount

'------------------------------------------------------------------------------
' EVERY FAULT SHAPE FAILS CLOSED
'------------------------------------------------------------------------------
    'No buffer allocated yet: the first one fails
        TST_CertCheckRecordFault _
            Scenario:=PROC_NAME & ".FirstAllocation", _
            Kind:=TEST_CERT_ENTRY_UNIT, _
            PriorUnits:=0, _
            FaultKind:=TEST_CERT_RECORD_FAULT_FIRST, _
            BufferId:=TEST_CERT_BUFFER_ANY, _
            ExpectedStage:=TEST_CERT_BUFFER_KIND

    'Three buffers allocated, the last one not
        TST_CertCheckRecordFault _
            Scenario:=PROC_NAME & ".FirstAllocationOfOneBuffer", _
            Kind:=TEST_CERT_ENTRY_UNIT, _
            PriorUnits:=0, _
            FaultKind:=TEST_CERT_RECORD_FAULT_FIRST, _
            BufferId:=TEST_CERT_BUFFER_DETAIL, _
            ExpectedStage:=TEST_CERT_BUFFER_DETAIL

    'Every buffer allocated: the first growth fails
        TST_CertCheckRecordFault _
            Scenario:=PROC_NAME & ".LaterGrowth", _
            Kind:=TEST_CERT_ENTRY_UNIT, _
            PriorUnits:=2, _
            FaultKind:=TEST_CERT_RECORD_FAULT_GROWTH, _
            BufferId:=TEST_CERT_BUFFER_ANY, _
            ExpectedStage:=TEST_CERT_BUFFER_KIND

    'Two parallel buffers grow and the third does not
        TST_CertCheckRecordFault _
            Scenario:=PROC_NAME & ".GrowthOfOneBuffer", _
            Kind:=TEST_CERT_ENTRY_UNIT, _
            PriorUnits:=2, _
            FaultKind:=TEST_CERT_RECORD_FAULT_GROWTH, _
            BufferId:=TEST_CERT_BUFFER_PASSED, _
            ExpectedStage:=TEST_CERT_BUFFER_PASSED

    'A skip takes the same path as a unit
        TST_CertCheckRecordFault _
            Scenario:=PROC_NAME & ".SkipGrowthOfOneBuffer", _
            Kind:=TEST_CERT_ENTRY_SKIP, _
            PriorUnits:=1, _
            FaultKind:=TEST_CERT_RECORD_FAULT_GROWTH, _
            BufferId:=TEST_CERT_BUFFER_NAME, _
            ExpectedStage:=TEST_CERT_BUFFER_NAME

'------------------------------------------------------------------------------
' THE FAULT SHAPES ARE INDEPENDENT
'------------------------------------------------------------------------------
    'A growth fault passes over a first allocation and fails the next growth
        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), _
            PROC_NAME & ".Independent.GrowthReset"

        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_GROWTH, TEST_CERT_BUFFER_ANY

        Stored = TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, "First", True, vbNullString)

        TST_AssertBooleanEquals True, Stored, _
            PROC_NAME & ".Independent.GrowthFaultIgnoresFirstAllocation"

        Stored = TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, "Second", True, vbNullString)

        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_NONE, TEST_CERT_BUFFER_ANY

        TST_AssertBooleanEquals False, Stored, _
            PROC_NAME & ".Independent.GrowthFaultFailsGrowth"

        TST_AssertTrue (Rec.RecordFailStage = TEST_CERT_BUFFER_KIND), _
            PROC_NAME & ".Independent.GrowthFaultStage"

    'A first-allocation fault passes over a growth and fails the next first
    'allocation. A record reset does not disarm it; only TST_CertResetCounters
    'and the fault taking effect do.
        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), _
            PROC_NAME & ".Independent.FirstReset"

        TST_AssertBooleanEquals True, _
            TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, "First", True, vbNullString), _
            PROC_NAME & ".Independent.FirstStored"

        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_FIRST, TEST_CERT_BUFFER_ANY

        Stored = TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, "Second", True, vbNullString)

        TST_AssertBooleanEquals True, Stored, _
            PROC_NAME & ".Independent.FirstFaultIgnoresGrowth"

        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), _
            PROC_NAME & ".Independent.FirstResetAgain"

        Stored = TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, "Third", True, vbNullString)

        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_NONE, TEST_CERT_BUFFER_ANY

        TST_AssertBooleanEquals False, Stored, _
            PROC_NAME & ".Independent.FirstFaultFailsFirstAllocation"

        TST_AssertTrue (Rec.RecordFailStage = TEST_CERT_BUFFER_KIND), _
            PROC_NAME & ".Independent.FirstFaultStage"

'------------------------------------------------------------------------------
' A COUNT BEYOND THE BUFFERS IS NOT INDEXED
'------------------------------------------------------------------------------
    'Publish a count that no buffer holds, as a partial growth used to
        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), _
            PROC_NAME & ".Overcount.Reset"

        TST_AssertBooleanEquals True, _
            TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, "Only", True, vbNullString), _
            PROC_NAME & ".Overcount.EntryStored"

        Rec.EntryCount = 2
        Rec.UnitCount = 2

        TST_AssertBooleanEquals False, TST_CertRecordIsConsistent(Rec), _
            PROC_NAME & ".Overcount.Detected"

        TST_CertComposeEvidence _
            Rec:=Rec, _
            CleanupOK:=True, _
            CleanupDetail:=vbNullString, _
            UnitsFailed:=UnitsFailed, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            RecordingDetail:=RecordingDetail, _
            JsonText:=JsonText, _
            ReportText:=ReportText

        TST_CertAssertFailedEvidence _
            Scenario:=PROC_NAME & ".Overcount", _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            JsonText:=JsonText, _
            ReportText:=ReportText

    'Found by the check, not by an out-of-range read: one failure, no error
        TST_AssertTrue _
            (Rec.RecordFailStage = TEST_CERT_RECFAIL_INVARIANT) And _
            (Rec.RecordFailCount = 1) And _
            (Rec.RecordFailError = 0), _
            PROC_NAME & ".Overcount.NoOutOfRangeRead"

        TST_AssertTrue _
            (InStr(1, JsonText, """unitResults"":[],""skipDetail"":[]}", vbBinaryCompare) > 0), _
            PROC_NAME & ".Overcount.NothingListed"

    'A record in this state is not grown further
        TST_AssertBooleanEquals False, _
            TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, "More", True, vbNullString), _
            PROC_NAME & ".Overcount.NotGrown"

        TST_AssertTrue (Rec.EntryCount = 2), PROC_NAME & ".Overcount.CountUnchanged"

'------------------------------------------------------------------------------
' KINDS THAT DISAGREE WITH THEIR COUNTS ARE REPORTED
'------------------------------------------------------------------------------
    'One unit stored, counted as a skip: the totals agree, the kinds do not
        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), _
            PROC_NAME & ".KindMismatch.Reset"

        TST_AssertBooleanEquals True, _
            TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, "Only", True, vbNullString), _
            PROC_NAME & ".KindMismatch.EntryStored"

        Rec.UnitCount = 0
        Rec.SkipCount = 1

        TST_CertComposeEvidence _
            Rec:=Rec, _
            CleanupOK:=True, _
            CleanupDetail:=vbNullString, _
            UnitsFailed:=UnitsFailed, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            RecordingDetail:=RecordingDetail, _
            JsonText:=JsonText, _
            ReportText:=ReportText

        TST_CertAssertFailedEvidence _
            Scenario:=PROC_NAME & ".KindMismatch", _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            JsonText:=JsonText, _
            ReportText:=ReportText

        TST_AssertTrue (Rec.RecordFailStage = TEST_CERT_RECFAIL_INVARIANT), _
            PROC_NAME & ".KindMismatch.Stage"

'------------------------------------------------------------------------------
' AN UNKNOWN KIND IS REFUSED
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), _
            PROC_NAME & ".UnknownKind.Reset"

        TST_AssertBooleanEquals False, _
            TST_CertTryAppendEntry(Rec, 99, "Unknown", True, vbNullString), _
            PROC_NAME & ".UnknownKind.Refused"

        TST_AssertTrue _
            (Rec.RecordFailStage = TEST_CERT_RECFAIL_KIND) And (Rec.EntryCount = 0), _
            PROC_NAME & ".UnknownKind.Flagged"

'------------------------------------------------------------------------------
' THE RUN'S OWN RECORD IS UNCHANGED
'------------------------------------------------------------------------------
    'Nothing above may reach the record of the run executing this case
        TST_AssertTrue _
            (m_CertRecord.EntryCount = RunEntries) And _
            (m_CertRecord.UnitCount = RunUnits) And _
            (m_CertRecord.SkipCount = RunSkips) And _
            (m_CertRecord.RecordFailed = RunFailed) And _
            (m_CertRecord.RecordFailCount = RunFailCount), _
            PROC_NAME & ".RunRecordUnchanged"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "Every injected recording failure produced FAIL | INCOMPLETE evidence, and a reset started clean"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'A fault left armed would fail the next record of the run executing this
    'case, so it is disarmed on every path
        On Error Resume Next
        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_NONE, TEST_CERT_BUFFER_ANY
        On Error GoTo 0

    'Raise the captured failure after cleanup when needed
        If HasFailure Then
            Err.Raise FailNumber, FailSource, FailDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        HasFailure = True

        Resume SafeExit

End Sub

Private Sub TST_CertCheckRecordFault( _
    ByVal Scenario As String, _
    ByVal Kind As Long, _
    ByVal PriorUnits As Long, _
    ByVal FaultKind As Long, _
    ByVal BufferId As Long, _
    ByVal ExpectedStage As Long)
'
'------------------------------------------------------------------------------
'                            CHECK ONE RECORD FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Inject one record allocation failure into a fresh local record and assert
'   the whole fail-closed contract for it.
'
' WHY THIS EXISTS
'   Each fault shape must meet the same contract, and writing it out five
'   times would let one copy drift from the others.
'
' INPUTS
'   Scenario
'     Assertion-name prefix.
'
'   Kind
'     TEST_CERT_ENTRY_* value of the entry that fails.
'
'   PriorUnits
'     Passing units stored before the fault, so that a growth has buffers to
'     grow.
'
'   FaultKind / BufferId
'     The record fault to arm, as TST_CertInjectRecordFault takes it.
'
'   ExpectedStage
'     The TEST_CERT_BUFFER_* value the failure must be charged to.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   1  inject        the append fails; nothing is published; the fatal flag,
'                    one failure, the stage and error 7 are recorded; the
'                    buffers still agree with the counts
'   2  evidence      FAIL | INCOMPLETE, no passed=true document, the
'                    recording failure named in both documents, the stored
'                    entries still listed, and no further failure while the
'                    evidence was read
'   3  later entry   the next append is stored next to the earlier ones, and
'                    the flag stays set until a reset
'   4  reset         every field is cleared, and one passing unit then gives
'                    PASS | COMPLETE with recording OK
'
' ERROR POLICY
'   - Raises on assertion failure. The caller disarms the record fault.
'
' DEPENDENCIES
'   - TST_CertInjectRecordFault
'   - TST_CertResetRecord
'   - TST_CertTryAppendEntry
'   - TST_CertRecordIsConsistent
'   - TST_CertComposeEvidence
'   - TST_CertAssertFailedEvidence
'
' NOTES
'   The record fault is armed for the one append only and disarmed straight
'   after it, so the later appends and the reset run unfaulted.
'
' CALLED FROM
'   - TST_Case_CertRecordFailsClosed
'
' HISTORY
'   2026-11-16 - Added (#50).
'
' UPDATED
'   2026-11-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCheckRecordFault"

    Dim Rec         As tCertRecord  'Fresh record for this scenario
    Dim Stored      As Boolean      'Result of an append
    Dim EntryIdx    As Long         'Cursor over the prior units

    Dim UnitsFailed     As Long     'Composed failed-unit count
    Dim Complete        As Boolean  'Composed completeness
    Dim Passed          As Boolean  'Composed verdict
    Dim Verdict         As String   'Composed RESULT line
    Dim RecordingDetail As String   'Composed recording failure
    Dim JsonText        As String   'Composed JSON evidence
    Dim ReportText      As String   'Composed text evidence

'------------------------------------------------------------------------------
' START FROM A CLEAN RECORD
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), Scenario & ".Reset"

        For EntryIdx = 1 To PriorUnits
            TST_AssertBooleanEquals True, _
                TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, _
                    "Prior" & CStr(EntryIdx), True, vbNullString), _
                Scenario & ".PriorStored"
        Next EntryIdx

'------------------------------------------------------------------------------
' INJECT
'------------------------------------------------------------------------------
    'Armed for this one append only
        TST_CertInjectRecordFault FaultKind, BufferId

        Stored = TST_CertTryAppendEntry(Rec, Kind, "Injected", _
            (Kind = TEST_CERT_ENTRY_UNIT), "injected entry")

        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_NONE, TEST_CERT_BUFFER_ANY

'------------------------------------------------------------------------------
' NOTHING WAS PUBLISHED
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals False, Stored, Scenario & ".NotStored"

        TST_AssertBooleanEquals True, Rec.RecordFailed, Scenario & ".FatalFlagSet"

        TST_AssertTrue _
            (Rec.RecordFailCount = 1) And _
            (Rec.RecordFailStage = ExpectedStage) And _
            (Rec.RecordFailError = 7), _
            Scenario & ".FailureNamed count=" & CStr(Rec.RecordFailCount) & _
            " stage=" & CStr(Rec.RecordFailStage) & _
            " error=" & CStr(Rec.RecordFailError)

        TST_AssertTrue _
            (Rec.EntryCount = PriorUnits) And _
            (Rec.UnitCount = PriorUnits) And _
            (Rec.SkipCount = 0), _
            Scenario & ".CountsUnchanged"

        TST_AssertBooleanEquals True, TST_CertRecordIsConsistent(Rec), _
            Scenario & ".BuffersAgreeWithCounts"

'------------------------------------------------------------------------------
' THE EVIDENCE FAILS CLOSED
'------------------------------------------------------------------------------
    'Cleanup is passed as OK, so only the recording failure can fail the run
        TST_CertComposeEvidence _
            Rec:=Rec, _
            CleanupOK:=True, _
            CleanupDetail:=vbNullString, _
            UnitsFailed:=UnitsFailed, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            RecordingDetail:=RecordingDetail, _
            JsonText:=JsonText, _
            ReportText:=ReportText

        TST_CertAssertFailedEvidence _
            Scenario:=Scenario, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            JsonText:=JsonText, _
            ReportText:=ReportText

    'Reading the record raised nothing: a read past a bound would have been
    'counted as a second failure
        TST_AssertTrue (Rec.RecordFailCount = 1), Scenario & ".EvidenceReadCleanly"

        If PriorUnits > 0 Then
            TST_AssertTrue _
                (InStr(1, JsonText, "{""name"":""Prior1"",""passed"":true", vbBinaryCompare) > 0), _
                Scenario & ".StoredEntriesListed"
        End If

'------------------------------------------------------------------------------
' A LATER ENTRY IS STORED, AND THE FLAG STAYS
'------------------------------------------------------------------------------
    'Buffers grown before the failure are reused; nothing has to be repaired
        Stored = TST_CertTryAppendEntry(Rec, Kind, "After", _
            (Kind = TEST_CERT_ENTRY_UNIT), vbNullString)

        TST_AssertBooleanEquals True, Stored, Scenario & ".LaterEntryStored"

        TST_AssertTrue (Rec.EntryCount = PriorUnits + 1), Scenario & ".LaterEntryPublished"

        TST_AssertBooleanEquals True, TST_CertRecordIsConsistent(Rec), _
            Scenario & ".LaterEntryConsistent"

        TST_AssertBooleanEquals True, Rec.RecordFailed, Scenario & ".FlagSurvivesLaterEntry"

        TST_CertComposeEvidence _
            Rec:=Rec, _
            CleanupOK:=True, _
            CleanupDetail:=vbNullString, _
            UnitsFailed:=UnitsFailed, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            RecordingDetail:=RecordingDetail, _
            JsonText:=JsonText, _
            ReportText:=ReportText

        TST_CertAssertFailedEvidence _
            Scenario:=Scenario & ".AfterLaterEntry", _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            JsonText:=JsonText, _
            ReportText:=ReportText

'------------------------------------------------------------------------------
' A RESET STARTS CLEAN
'------------------------------------------------------------------------------
    'What the next certification run does first
        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), Scenario & ".ResetAfterFailure"

        TST_AssertTrue _
            (Not Rec.RecordFailed) And _
            (Rec.RecordFailCount = 0) And _
            (Rec.RecordFailStage = TEST_CERT_RECFAIL_NONE) And _
            (Rec.RecordFailError = 0) And _
            (Rec.EntryCount = 0) And _
            (Rec.UnitCount = 0) And _
            (Rec.SkipCount = 0), _
            Scenario & ".ResetClearsEveryField"

        TST_AssertBooleanEquals True, _
            TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, "Clean", True, vbNullString), _
            Scenario & ".CleanEntryStored"

    'A complete pass needs the case inventory compared, whatever it holds
        TST_AssertBooleanEquals True, TST_CertEvaluateInventory(Rec), _
            Scenario & ".CleanRun.InventoryCompared"

        TST_CertComposeEvidence _
            Rec:=Rec, _
            CleanupOK:=True, _
            CleanupDetail:=vbNullString, _
            UnitsFailed:=UnitsFailed, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            RecordingDetail:=RecordingDetail, _
            JsonText:=JsonText, _
            ReportText:=ReportText

        TST_AssertBooleanEquals True, Passed, Scenario & ".CleanRun.Passed"
        TST_AssertBooleanEquals True, Complete, Scenario & ".CleanRun.Complete"

        TST_AssertTrue _
            (Verdict = "RESULT: PASS | COMPLETE | units=1 failed=0 skipped=0 cleanup=OK"), _
            Scenario & ".CleanRun.Verdict"

        TST_AssertTrue _
            (InStr(1, JsonText, _
                """recording"":""OK"",""recordingDetail"":"""",""complete"":true" & _
                ",""passed"":true,""unitResults"":[{""name"":""Clean"",""passed"":true" & _
                ",""detail"":""""}],""skipDetail"":[]}", vbBinaryCompare) > 0), _
            Scenario & ".CleanRun.Json"

        TST_AssertTrue _
            (InStr(1, ReportText, "RECORDING", vbBinaryCompare) = 0), _
            Scenario & ".CleanRun.NoRecordingLine"

End Sub

Private Sub TST_CertAssertFailedEvidence( _
    ByVal Scenario As String, _
    ByVal Complete As Boolean, _
    ByVal Passed As Boolean, _
    ByVal Verdict As String, _
    ByVal JsonText As String, _
    ByVal ReportText As String)
'
'------------------------------------------------------------------------------
'                     ASSERT THE EVIDENCE SHOWS A FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   Assert that composed certification evidence reports a recording failure
'   and cannot be read as a pass.
'
' WHY THIS EXISTS
'   Every recording failure must produce the same evidence, whatever caused
'   it, so the assertions are written once.
'
' INPUTS
'   Scenario
'     Assertion-name prefix.
'
'   Complete / Passed / Verdict / JsonText / ReportText
'     Outputs of TST_CertComposeEvidence.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Passed and Complete are FALSE, and the verdict is a complete
'     RESULT: FAIL | INCOMPLETE line.
'   - The JSON reports "recording":"FAILED" with a detail naming the
'     failure, "complete":false and "passed":false, and nowhere a top-level
'     "passed":true.
'   - The text report carries the same RESULT line and a RECORDING line.
'
' ERROR POLICY
'   - Raises on assertion failure.
'
' DEPENDENCIES
'   - TST_AssertBooleanEquals
'   - TST_AssertTrue
'
' NOTES
'   The assertions match the evidence text literally, with InStr under binary
'   compare, so a change in its wording or layout fails them.
'
' CALLED FROM
'   - TST_Case_CertRecordFailsClosed
'   - TST_CertCheckRecordFault
'
' HISTORY
'   2026-11-16 - Added (#50).
'
' UPDATED
'   2026-11-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ASSERT VERDICT
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals False, Passed, Scenario & ".Evidence.NotPassed"
        TST_AssertBooleanEquals False, Complete, Scenario & ".Evidence.NotComplete"

        TST_AssertTrue _
            (InStr(1, Verdict, "RESULT: FAIL | INCOMPLETE | units=", vbBinaryCompare) = 1), _
            Scenario & ".Evidence.FailIncomplete"

'------------------------------------------------------------------------------
' ASSERT JSON
'------------------------------------------------------------------------------
        TST_AssertTrue _
            (InStr(1, JsonText, _
                """recording"":""FAILED"",""recordingDetail"":""certification recording FAILED | ", _
                vbBinaryCompare) > 0), _
            Scenario & ".Evidence.JsonNamesRecordingFailure"

        TST_AssertTrue _
            (InStr(1, JsonText, """complete"":false,""passed"":false,""unitResults"":", _
                vbBinaryCompare) > 0), _
            Scenario & ".Evidence.JsonNotPassed"

        TST_AssertTrue _
            (InStr(1, JsonText, """passed"":true,""unitResults"":", vbBinaryCompare) = 0), _
            Scenario & ".Evidence.NoCleanPassedDocument"

'------------------------------------------------------------------------------
' ASSERT TEXT REPORT
'------------------------------------------------------------------------------
        TST_AssertTrue _
            (InStr(1, ReportText, vbNewLine & Verdict & vbNewLine, vbBinaryCompare) > 0), _
            Scenario & ".Evidence.ReportCarriesVerdict"

        TST_AssertTrue _
            (InStr(1, ReportText, vbNewLine & "  RECORDING  certification recording FAILED | ", _
                vbBinaryCompare) > 0), _
            Scenario & ".Evidence.ReportNamesRecordingFailure"

End Sub

Private Sub TST_Case_CertInventoryDetectsDrift()

'
'------------------------------------------------------------------------------
'                     VERIFY CASE INVENTORY DRIFT IS FOUND
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that a missing, duplicate, unexpected or result-less case, and an
'   inventory that was never compared, each make the verdict FAIL | INCOMPLETE
'   although every unit passed, and that both evidence documents list the
'   inventory.
'
' WHY THIS EXISTS
'   units=3 failed=0 skipped=0 proves only the outcomes of the units that were
'   dispatched. A case could exist in source, run in a focused pack and never
'   appear in the release verdict (#42). The comparison of expected and
'   observed cases is what makes that visible, and nothing but this case
'   asserts it.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Each scenario builds a record of its own with one passing unit, so that
'   only the case inventory can fail it, stores expected cases, starts and
'   statuses, compares them and composes the evidence:
'   exact        every expected case started once and recorded one status
'   missing      an expected case never started
'   duplicate    a case started twice, and a case with two statuses
'   unexpected   a case the manifest does not list started, and one reported a
'                status
'   noResult     a case started and recorded no status
'   noStart      a case recorded a status and never started
'   not compared the same record, never compared
'   And a record whose buffers disagree with its counts is not compared, and a
'   reset clears the comparison. Findings, unverified surfaces and the
'   comparison count are carried from one record to another, with an optional
'   prefix on the code, and a source that lost an entry flags its target.
'
' ERROR POLICY
'   - Raises on assertion failure.
'
' DEPENDENCIES
'   - TST_CertCheckInventoryScenario
'   - TST_CertEvaluateInventory
'   - TST_CertCarryEntries
'   - TST_CertResetRecord
'
' NOTES
'   Every record here is a local one, so the run executing this case records
'   nothing from it; the case asserts that its own record is unchanged.
'
' CALLED FROM
'   - TST_RunRegressionPack
'
' HISTORY
'   2026-11-28 - Also checks that entries are carried between records (#42).
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-11-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_Case_CertInventoryDetectsDrift"

    Dim Rec         As tCertRecord  'Record for the invariant scenario
    Dim SourceRec   As tCertRecord  'Record whose entries are carried
    Dim TargetRec   As tCertRecord  'Record that receives them

    Dim RunEntries  As Long     'Run record: entries on entry
    Dim RunUnits    As Long     'Run record: units on entry
    Dim RunStarts   As Long     'Run record: case starts on entry
    Dim RunExpected As Long     'Run record: expected cases on entry
    Dim RunChecked  As Boolean  'Run record: inventory compared on entry
    Dim RunFailed   As Boolean  'Run record: fatal flag on entry

    Dim HasFailure      As Boolean  'TRUE when a test failure occurred
    Dim FailNumber      As Long     'Captured failure number
    Dim FailSource      As String   'Captured failure source
    Dim FailDescription As String   'Captured failure description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

        TST_Log PROC_NAME, "START", _
            "Validating that a case inventory that differs fails the verdict"

    'The record of the run executing this case, compared again at the end
        RunEntries = m_CertRecord.EntryCount
        RunUnits = m_CertRecord.UnitCount
        RunStarts = m_CertRecord.CaseStartCount
        RunExpected = m_CertRecord.ExpectedCount
        RunChecked = m_CertRecord.InventoryChecked
        RunFailed = m_CertRecord.RecordFailed

'------------------------------------------------------------------------------
' EVERY DIFFERENCE FAILS THE VERDICT
'------------------------------------------------------------------------------
    'Two expected cases, A and B, under the unit U
        TST_CertCheckInventoryScenario PROC_NAME & ".Exact", _
            "A|B", "A|B", "A|B", vbNullString, True

        TST_CertCheckInventoryScenario PROC_NAME & ".Missing", _
            "A|B", "A", "A", "missing:B", True

        TST_CertCheckInventoryScenario PROC_NAME & ".DuplicateStart", _
            "A|B", "A|B|A", "A|B|A", "duplicate:A", True

        TST_CertCheckInventoryScenario PROC_NAME & ".DuplicateStatus", _
            "A|B", "A|B", "A|B|B", "duplicate:B", True

        TST_CertCheckInventoryScenario PROC_NAME & ".Unexpected", _
            "A|B", "A|B|X", "A|B|X", "unexpected:X", True

        TST_CertCheckInventoryScenario PROC_NAME & ".UnexpectedStatus", _
            "A|B", "A|B", "A|B|X", "unexpected:X", True

        TST_CertCheckInventoryScenario PROC_NAME & ".NoResult", _
            "A|B", "A|B", "A", "noResult:B", True

        TST_CertCheckInventoryScenario PROC_NAME & ".NoStart", _
            "A|B", "A", "A|B", "noStart:B", True

    'The same record as the exact one, never compared
        TST_CertCheckInventoryScenario PROC_NAME & ".NotCompared", _
            "A|B", "A|B", "A|B", "notCompared", False

'------------------------------------------------------------------------------
' A RECORD THAT CANNOT BE READ IS NOT COMPARED
'------------------------------------------------------------------------------
    'A comparison of nothing is still a comparison
        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), _
            PROC_NAME & ".Empty.Reset"

        TST_AssertBooleanEquals True, TST_CertEvaluateInventory(Rec), _
            PROC_NAME & ".Empty.Compared"

        TST_AssertBooleanEquals True, Rec.InventoryChecked, _
            PROC_NAME & ".Empty.Checked"

    'A reset clears the comparison, so the next run starts clean
        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), _
            PROC_NAME & ".Reset.AfterComparison"

        TST_AssertBooleanEquals False, Rec.InventoryChecked, _
            PROC_NAME & ".Reset.ClearsTheComparison"

    'Publish a count that no buffer holds: found by the check, not read
        TST_AssertBooleanEquals True, _
            TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_CASE_START, "A", False, vbNullString), _
            PROC_NAME & ".Overcount.EntryStored"

        Rec.EntryCount = 2
        Rec.CaseStartCount = 2

        TST_AssertBooleanEquals False, TST_CertEvaluateInventory(Rec), _
            PROC_NAME & ".Overcount.NotClean"

        TST_AssertBooleanEquals False, Rec.InventoryChecked, _
            PROC_NAME & ".Overcount.NotChecked"

        TST_AssertTrue _
            Rec.RecordFailed And _
            (Rec.RecordFailStage = TEST_CERT_RECFAIL_INVARIANT), _
            PROC_NAME & ".Overcount.Flagged"

'------------------------------------------------------------------------------
' CLEANUP ENTRIES ARE CARRIED BETWEEN RECORDS
'------------------------------------------------------------------------------
    'The entry capture is held in a record of its own across the isolated units
    'and carried into the live one, and what those units left behind is carried
    'with a prefix that names it
        TST_AssertBooleanEquals True, TST_CertResetRecord(SourceRec), _
            PROC_NAME & ".Carry.ResetSource"

        TST_AssertBooleanEquals True, _
            TST_CertAddFinding(SourceRec, "app.Example", "Example changed"), _
            PROC_NAME & ".Carry.FindingStored"

        TST_AssertBooleanEquals True, _
            TST_CertAddUnverified(SourceRec, "ribbon.scope", "not compared"), _
            PROC_NAME & ".Carry.UnverifiedStored"

        SourceRec.CheckCount = 5

        TST_AssertBooleanEquals True, TST_CertResetRecord(TargetRec), _
            PROC_NAME & ".Carry.ResetTarget"

        TST_AssertBooleanEquals True, _
            TST_CertCarryEntries(SourceRec, TargetRec, "isolated.", False), _
            PROC_NAME & ".Carry.Prefixed"

        TST_AssertTrue _
            (TST_CertEntryCodes(TargetRec, TEST_CERT_ENTRY_FINDING) = "|isolated.app.Example|") And _
            (TST_CertEntryCodes(TargetRec, TEST_CERT_ENTRY_UNVERIFIED) = "|") And _
            (TargetRec.CheckCount = 0), _
            PROC_NAME & ".Carry.PrefixedFindingsOnly"

        TST_AssertBooleanEquals True, TST_CertResetRecord(TargetRec), _
            PROC_NAME & ".Carry.ResetTargetAgain"

        TST_AssertBooleanEquals True, _
            TST_CertCarryEntries(SourceRec, TargetRec, vbNullString, True), _
            PROC_NAME & ".Carry.Whole"

        TST_AssertTrue _
            (TST_CertEntryCodes(TargetRec, TEST_CERT_ENTRY_FINDING) = "|app.Example|") And _
            (TST_CertEntryCodes(TargetRec, TEST_CERT_ENTRY_UNVERIFIED) = "|ribbon.scope|") And _
            (TargetRec.CheckCount = 5), _
            PROC_NAME & ".Carry.WholeRecordCarried"

    'A source that lost an entry is not carried as if it were whole
        TST_AssertBooleanEquals True, TST_CertResetRecord(SourceRec), _
            PROC_NAME & ".Carry.ResetSourceAgain"

        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_FIRST, TEST_CERT_BUFFER_ANY

        TST_AssertBooleanEquals False, _
            TST_CertAddFinding(SourceRec, "app.Lost", "no room"), _
            PROC_NAME & ".Carry.FindingLost"

        TST_CertInjectRecordFault TEST_CERT_RECORD_FAULT_NONE, TEST_CERT_BUFFER_ANY

        TST_AssertBooleanEquals True, TST_CertResetRecord(TargetRec), _
            PROC_NAME & ".Carry.ResetTargetThird"

        TST_AssertBooleanEquals False, _
            TST_CertCarryEntries(SourceRec, TargetRec, vbNullString, True), _
            PROC_NAME & ".Carry.LostEntryRefused"

        TST_AssertBooleanEquals True, TargetRec.RecordFailed, _
            PROC_NAME & ".Carry.TargetFlagged"

'------------------------------------------------------------------------------
' THE RUN'S OWN RECORD IS UNCHANGED
'------------------------------------------------------------------------------
    'Nothing above may reach the record of the run executing this case
        TST_AssertTrue _
            (m_CertRecord.EntryCount = RunEntries) And _
            (m_CertRecord.UnitCount = RunUnits) And _
            (m_CertRecord.CaseStartCount = RunStarts) And _
            (m_CertRecord.ExpectedCount = RunExpected) And _
            (m_CertRecord.InventoryChecked = RunChecked) And _
            (m_CertRecord.RecordFailed = RunFailed), _
            PROC_NAME & ".RunRecordUnchanged"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "Every difference in the case inventory failed the verdict although the unit passed"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Raise the captured failure after cleanup when needed
        If HasFailure Then
            Err.Raise FailNumber, FailSource, FailDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        HasFailure = True

        Resume SafeExit

End Sub

Private Sub TST_CertCheckInventoryScenario( _
    ByVal Scenario As String, _
    ByVal ExpectedIds As String, _
    ByVal StartIds As String, _
    ByVal EndIds As String, _
    ByVal ExpectedCode As String, _
    ByVal DoCompare As Boolean)
'
'------------------------------------------------------------------------------
'                         CHECK ONE INVENTORY SCENARIO
'------------------------------------------------------------------------------
' PURPOSE
'   Build one local record with one passing unit, expected cases, case starts
'   and case statuses, compare it, compose the evidence and assert the
'   verdict.
'
' WHY THIS EXISTS
'   Each way the inventory can differ must meet the same contract, and writing
'   it out nine times would let one copy drift from the others.
'
' INPUTS
'   Scenario
'     Assertion-name prefix.
'
'   ExpectedIds / StartIds / EndIds
'     Case identifiers joined by "|": the cases the manifest expects, the cases
'     that start and the cases that record a passing status. Every expected
'     case belongs to the unit U, and the first one, A, starts and records a
'     status in every scenario.
'
'   ExpectedCode
'     Empty when the inventory is exact. Otherwise the code, as
'     "<code>:<case>", that the comparison must record.
'
'   DoCompare
'     FALSE to leave the record uncompared, for the scenario that asserts the
'     verdict is not complete without a comparison.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Resets a local record and stores one passing unit U, so that only the
'     case inventory can fail the run.
'   - Stores the expected cases, the case starts and the case statuses from
'     the three lists.
'   - Compares the inventory when DoCompare is TRUE, and asserts the result is
'     clean exactly when ExpectedCode is empty.
'   - Composes the evidence with cleanup passed as OK, and asserts that both
'     documents carry the counts and the cases.
'   - Asserts PASS | COMPLETE for an exact inventory. Otherwise asserts
'     FAIL | INCOMPLETE, and the finding ExpectedCode in the record and in both
'     documents, or the missing-comparison detail when DoCompare is FALSE.
'
' ERROR POLICY
'   - Raises on assertion failure.
'
' DEPENDENCIES
'   - TST_CertStoreCaseIds
'   - TST_CertIdCount
'   - TST_CertEvaluateInventory
'   - TST_CertComposeEvidence
'   - TST_CertEntryCodes
'
' NOTES
'   The record is local, so the certification run executing the case records
'   nothing from it.
'
' CALLED FROM
'   - TST_Case_CertInventoryDetectsDrift
'
' HISTORY
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertCheckInventoryScenario"

    Dim Rec         As tCertRecord  'Record for this scenario
    Dim Clean       As Boolean      'Result of the comparison
    Dim CasesLine   As String       'Counts line the report must carry

    Dim UnitsFailed     As Long     'Composed failed-unit count
    Dim Complete        As Boolean  'Composed completeness
    Dim Passed          As Boolean  'Composed verdict
    Dim Verdict         As String   'Composed RESULT line
    Dim RecordingDetail As String   'Composed recording failure
    Dim JsonText        As String   'Composed JSON evidence
    Dim ReportText      As String   'Composed text evidence

'------------------------------------------------------------------------------
' BUILD THE RECORD
'------------------------------------------------------------------------------
        TST_AssertBooleanEquals True, TST_CertResetRecord(Rec), _
            Scenario & ".Reset"

    'One passing unit, so that only the case inventory can fail the run
        TST_AssertBooleanEquals True, _
            TST_CertTryAppendEntry(Rec, TEST_CERT_ENTRY_UNIT, "U", True, vbNullString), _
            Scenario & ".UnitStored"

        TST_AssertBooleanEquals True, _
            TST_CertStoreCaseIds(Rec, TEST_CERT_ENTRY_EXPECTED, ExpectedIds), _
            Scenario & ".ExpectedStored"

        TST_AssertBooleanEquals True, _
            TST_CertStoreCaseIds(Rec, TEST_CERT_ENTRY_CASE_START, StartIds), _
            Scenario & ".StartsStored"

        TST_AssertBooleanEquals True, _
            TST_CertStoreCaseIds(Rec, TEST_CERT_ENTRY_CASE_END, EndIds), _
            Scenario & ".StatusesStored"

'------------------------------------------------------------------------------
' COMPARE AND COMPOSE
'------------------------------------------------------------------------------
        If DoCompare Then

            Clean = TST_CertEvaluateInventory(Rec)

            TST_AssertBooleanEquals (Len(ExpectedCode) = 0), Clean, _
                Scenario & ".Compared"

        End If

    'Cleanup is passed as OK, so only the case inventory can fail the run
        TST_CertComposeEvidence _
            Rec:=Rec, _
            CleanupOK:=True, _
            CleanupDetail:=vbNullString, _
            UnitsFailed:=UnitsFailed, _
            Complete:=Complete, _
            Passed:=Passed, _
            Verdict:=Verdict, _
            RecordingDetail:=RecordingDetail, _
            JsonText:=JsonText, _
            ReportText:=ReportText

'------------------------------------------------------------------------------
' THE COUNTS AND THE CASES ARE LISTED IN BOTH DOCUMENTS
'------------------------------------------------------------------------------
        CasesLine = "  CASES  expected=" & CStr(TST_CertIdCount(ExpectedIds)) & _
            " started=" & CStr(TST_CertIdCount(StartIds)) & _
            " results=" & CStr(TST_CertIdCount(EndIds)) & _
            " manifest=" & CStr(TEST_CERT_MANIFEST_VERSION) & _
            " inventory=" & IIf(Len(ExpectedCode) = 0, "OK", "FAILED")

        TST_AssertTrue _
            (InStr(1, ReportText, vbNewLine & CasesLine & vbNewLine, vbBinaryCompare) > 0), _
            Scenario & ".Report.CarriesTheCounts"

        TST_AssertTrue _
            (InStr(1, ReportText, vbNewLine & "  EXPECTED  U  A" & vbNewLine & _
                "  EXPECTED  U  B" & vbNewLine, vbBinaryCompare) > 0), _
            Scenario & ".Report.ListsTheExpectedCases"

        TST_AssertTrue _
            (InStr(1, ReportText, vbNewLine & "  CASE  PASS  U  A" & vbNewLine, _
                vbBinaryCompare) > 0), _
            Scenario & ".Report.ListsTheFirstCase"

        TST_AssertTrue _
            (InStr(1, JsonText, """expectedCases"":[" & _
                "{""seq"":1,""unit"":""U"",""case"":""A""}," & _
                "{""seq"":2,""unit"":""U"",""case"":""B""}],""caseResults"":[" & _
                "{""seq"":1,""unit"":""U"",""case"":""A"",""started"":true," & _
                """status"":""PASS"",""detail"":""""}", vbBinaryCompare) > 0), _
            Scenario & ".Json.ListsTheExpectedAndObservedCases"

        TST_AssertTrue _
            (InStr(1, JsonText, """unitsFailed"":0", vbBinaryCompare) > 0), _
            Scenario & ".Json.UnitCountersAreClean"

'------------------------------------------------------------------------------
' THE VERDICT
'------------------------------------------------------------------------------
        If Len(ExpectedCode) = 0 Then

            TST_AssertBooleanEquals True, Passed, Scenario & ".Passed"
            TST_AssertBooleanEquals True, Complete, Scenario & ".Complete"

            TST_AssertTrue _
                (Verdict = "RESULT: PASS | COMPLETE | units=1 failed=0 skipped=0 cleanup=OK"), _
                Scenario & ".Verdict"

            TST_AssertTrue _
                (InStr(1, JsonText, """inventory"":""OK"",""inventoryDetail"":""""," & _
                    """expectedCases"":[", vbBinaryCompare) > 0) And _
                (InStr(1, JsonText, """inventoryFindings"":[]", vbBinaryCompare) > 0), _
                Scenario & ".Json.InventoryOK"

        Else

            TST_AssertBooleanEquals False, Passed, Scenario & ".NotPassed"
            TST_AssertBooleanEquals False, Complete, Scenario & ".NotComplete"

        'The unit passed and its counters are clean: only the inventory fails
            TST_AssertTrue _
                (InStr(1, Verdict, _
                    "RESULT: FAIL | INCOMPLETE | units=1 failed=0 skipped=0 cleanup=OK", _
                    vbBinaryCompare) = 1), _
                Scenario & ".Verdict.FailIncomplete"

            TST_AssertTrue _
                (InStr(1, JsonText, """inventory"":""FAILED""", vbBinaryCompare) > 0) And _
                (InStr(1, JsonText, """complete"":false,""passed"":false", _
                    vbBinaryCompare) > 0), _
                Scenario & ".Json.InventoryFailed"

            If DoCompare Then

                TST_AssertTrue _
                    (InStr(1, TST_CertEntryCodes(Rec, TEST_CERT_ENTRY_INVENTORY), _
                        "|" & ExpectedCode & "|", vbBinaryCompare) > 0), _
                    Scenario & ".FindingRecorded"

                TST_AssertTrue _
                    (InStr(1, JsonText, """code"":""" & ExpectedCode & """", _
                        vbBinaryCompare) > 0), _
                    Scenario & ".Json.ListsTheFinding"

                TST_AssertTrue _
                    (InStr(1, ReportText, vbNewLine & "  INVENTORY  " & ExpectedCode & _
                        " | ", vbBinaryCompare) > 0), _
                    Scenario & ".Report.ListsTheFinding"

            Else

                TST_AssertTrue _
                    (InStr(1, JsonText, """inventory"":""FAILED"",""inventoryDetail"":" & _
                        """the case inventory was not compared""", vbBinaryCompare) > 0), _
                    Scenario & ".Json.NamesTheMissingComparison"

            End If

        End If

End Sub

Private Function TST_CertStoreCaseIds( _
    ByRef Rec As tCertRecord, _
    ByVal Kind As Long, _
    ByVal Ids As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                       STORE A LIST OF CASE IDENTIFIERS
'------------------------------------------------------------------------------
' PURPOSE
'   Store one entry of one kind for each identifier of a "|"-joined list.
'
' INPUTS
'   Rec
'     ByRef. The record to add to.
'
'   Kind
'     TEST_CERT_ENTRY_EXPECTED, TEST_CERT_ENTRY_CASE_START or
'     TEST_CERT_ENTRY_CASE_END. An expected entry names the unit U, and a case
'     status passes.
'
'   Ids
'     Identifiers joined by "|"; empty for none.
'
' RETURNS
'   Boolean
'     TRUE when every entry was stored.
'
' ERROR POLICY
'   - Does not raise.
'
' CALLED FROM
'   - TST_CertCheckInventoryScenario
'
' HISTORY
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_CertStoreCaseIds"

    Dim Parts() As String   'The identifiers
    Dim PartIdx As Long     'Cursor over the identifiers

'------------------------------------------------------------------------------
' STORE
'------------------------------------------------------------------------------
        TST_CertStoreCaseIds = True

        If Len(Ids) > 0 Then

            Parts = Split(Ids, "|")

            For PartIdx = LBound(Parts) To UBound(Parts)

                If Not TST_CertTryAppendEntry(Rec, Kind, Parts(PartIdx), _
                    (Kind = TEST_CERT_ENTRY_CASE_END), _
                    IIf(Kind = TEST_CERT_ENTRY_EXPECTED, "U", vbNullString)) Then

                    TST_CertStoreCaseIds = False

                End If

            Next PartIdx

        End If

End Function

Private Function TST_CertIdCount( _
    ByVal Ids As String) _
    As Long
'
'------------------------------------------------------------------------------
'                            COUNT CASE IDENTIFIERS
'------------------------------------------------------------------------------
' PURPOSE
'   Count the identifiers of a "|"-joined list.
'
' INPUTS
'   Ids
'     Identifiers joined by "|"; empty for none.
'
' RETURNS
'   Long
'     The number of identifiers.
'
' ERROR POLICY
'   - Does not raise.
'
' CALLED FROM
'   - TST_CertCheckInventoryScenario
'
' HISTORY
'   2026-11-27 - Added (#42).
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

        If Len(Ids) = 0 Then
            TST_CertIdCount = 0
        Else
            TST_CertIdCount = UBound(Split(Ids, "|")) - LBound(Split(Ids, "|")) + 1
        End If

End Function

Private Sub TST_Case_CertUnitIsolatesCaptureFailure()

'
'------------------------------------------------------------------------------
'                   VERIFY A UNIT ISOLATES A CAPTURE FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that a certification unit which fails after a capture reports the
'   failure list the capture returned, leaves no snapshot behind, and does not
'   stop the next unit from running.
'
' WHY THIS EXISTS
'   The first real-host certification run reported three failed units and a
'   cleanup failure for one defect. A capture failed, the assertion on it
'   raised "expected=True actual=False" without the failure list that named
'   the element and the reason, and the snapshot that capture had created was
'   left behind. Both later units then refused to run over it.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   1  failing unit      fails; its detail carries the failure count and the
'                        injected TitleBar entry; the snapshot it left behind
'                        is released and reported
'   2  following unit    passes; nothing is left behind
'
' ERROR POLICY
'   - Raises on assertion failure, after disarming the seam and releasing any
'     snapshot this case created.
'
' DEPENDENCIES
'   - TST_CertExecuteUnit
'   - TST_AssertBooleanEquals
'   - TST_AssertTrue
'   - TST_AssertSnapshotAvailability
'
' NOTES
'   The case drives TST_CertExecuteUnit, not TST_CertRunUnit. Recording would
'   add these two units to the certification run executing this case, and
'   their deliberate failure would become that run's verdict.
'
'   The detail is the text certification writes to its report and its JSON
'   evidence, so asserting it here asserts what reaches the evidence.
'
' CALLED FROM
'   - TST_RunRegressionPack
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = "TST_Case_CertUnitIsolatesCaptureFailure"

    Dim Passed          As Boolean  'Unit outcome
    Dim Detail          As String   'Unit failure and release detail
    Dim LeftSnapshot    As Boolean  'TRUE when the unit left one

    Dim HasFailure      As Boolean  'TRUE when a test failure occurred
    Dim FailNumber      As Long     'Captured failure number
    Dim FailSource      As String   'Captured failure source
    Dim FailDescription As String   'Captured failure description

    Const INJECTED_ENTRY As String = _
        "TitleBar | the active Excel Window is not the active native frame"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Every snapshot below is this case's only if the slot is empty now. This is
    'asserted before the handler is armed, so a failure here cannot reach the
    'release below and clear a snapshot this case never owned.
        TST_AssertSnapshotAvailability False, PROC_NAME & ".NoSnapshotOnEntry"

        On Error GoTo ErrorHandler

        TST_Log PROC_NAME, "START", _
            "Validating that a unit failing after a capture is reported and isolated"

'------------------------------------------------------------------------------
' A UNIT THAT FAILS AFTER A CAPTURE
'------------------------------------------------------------------------------
        TST_CertExecuteUnit _
            UnitName:="SelfTest.CaptureFailure", _
            Passed:=Passed, _
            Detail:=Detail, _
            LeftSnapshot:=LeftSnapshot

    'Logged before it is asserted, so a failing assertion keeps what was seen
        TST_Log PROC_NAME, "OBSERVED", Detail

        TST_AssertBooleanEquals False, Passed, PROC_NAME & ".Failing.Failed"

    'The count and the entry that names the element are what the host run lost
        TST_AssertTrue _
            (InStr(1, Detail, "| FailureCount=", vbBinaryCompare) > 0), _
            PROC_NAME & ".Failing.DetailCarriesCount"

        TST_AssertTrue _
            (InStr(1, Detail, INJECTED_ENTRY, vbBinaryCompare) > 0), _
            PROC_NAME & ".Failing.DetailCarriesFailureList"

    'The leak is released, and said to be, rather than hidden
        TST_AssertBooleanEquals True, LeftSnapshot, PROC_NAME & ".Failing.LeakReported"

        TST_AssertTrue _
            (InStr(1, Detail, "released before the next unit", vbBinaryCompare) > 0), _
            PROC_NAME & ".Failing.ReleaseRecorded"

        TST_AssertSnapshotAvailability False, PROC_NAME & ".Failing.SnapshotReleased"

'------------------------------------------------------------------------------
' THE NEXT UNIT STILL RUNS
'------------------------------------------------------------------------------
        TST_CertExecuteUnit _
            UnitName:="SelfTest.FollowingUnit", _
            Passed:=Passed, _
            Detail:=Detail, _
            LeftSnapshot:=LeftSnapshot

        TST_AssertBooleanEquals True, Passed, PROC_NAME & ".Following.Ran"

        TST_AssertTrue (Len(Detail) = 0), PROC_NAME & ".Following.NoDetail"

        TST_AssertBooleanEquals False, LeftSnapshot, PROC_NAME & ".Following.NothingLeft"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "The failed unit reported its failure list and left nothing for the next unit"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Disarm the seam and release anything left. The slot was empty on entry,
    'so any snapshot here was created by this case.
        On Error Resume Next
        UI_InternalInjectFramePairFault TEST_PAIR_FAULT_NONE
        UI_ClearExcelUIStateSnapshot
        On Error GoTo 0

    'Raise the captured failure after cleanup when needed
        If HasFailure Then
            Err.Raise FailNumber, FailSource, FailDescription
        End If

        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        FailNumber = Err.Number
        FailSource = Err.Source
        FailDescription = Err.Description
        HasFailure = True

        Resume SafeExit

End Sub

Private Sub TST_Case_DestructiveRunnersPreserveCallerSnapshot()

'
'------------------------------------------------------------------------------
'                    VERIFY RUNNERS KEEP A CALLER SNAPSHOT
'------------------------------------------------------------------------------
' PURPOSE
'   Verify that every destructive public runner refuses a caller-owned snapshot
'   and leaves it intact and restorable.
'
' WHY THIS EXISTS
'   All four runners raised their refusal after arming a local error handler.
'   The handler captured it, resumed at Safe_Exit, and the unconditional clear
'   there deleted the snapshot the refusal existed to protect. The caller
'   received the error and lost the state anyway, and nothing asserted
'   otherwise. Two of the four are certification units, so this was on the
'   release path.
'
'   A test that only checked UI_HasExcelUIStateSnapshot would be too weak: the
'   flag can survive while the captured content does not. Each block therefore
'   mutates the host and restores from the preserved snapshot, and asserts the
'   original state came back.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Four independent blocks, one per runner. Each establishes a distinguishable
'   state, captures it, invokes the runner, asserts the exact refusal, proves
'   the snapshot survived by restoring through it, and clears before the next
'   block starts.
'
' ERROR POLICY
'   - Raises on assertion failure
'   - Leaves no snapshot behind on the success path
'
' DEPENDENCIES
'   - UI_SetExcelUI
'   - UI_CaptureExcelUIState
'   - UI_ClearExcelUIStateSnapshot
'   - UI_ResetExcelUIToSnapshot
'   - TST_AssertRefusal
'   - TST_AssertSnapshotAvailability
'   - TST_AssertApplicationProperty
'
' NOTES
'   The blocks are independent on purpose. Sharing one snapshot across all four
'   would mean the first failure invalidated the evidence for the other three,
'   and the point of the case is to know which runners are safe.
'
'   The refusal is the entire interaction. Every guard now precedes handler
'   arming and initialization, so no runner reaches workbook or window
'   creation, Ribbon manipulation, logging or certification-counter reset. The
'   only host mutation here is this case's own capture, mutate and restore.
'
' CALLED FROM
'   - TST_RunRegressionPack
'
' HISTORY
'   2026-11-06
'   2026-08-29
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The value is deliberate: it stays the bare procedure name, without the module prefix
    Const PROC_NAME As String = _
        "TST_Case_DestructiveRunnersPreserveCallerSnapshot"

    Dim RaisedNumber        As Long     'Error number reaching this case
    Dim RaisedSource        As String   'Error source reaching this case
    Dim RaisedDescription   As String   'Error text reaching this case

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "START", _
            "Validating that destructive runners preserve a caller snapshot"

    'The pack reaches this case only when no explicit snapshot pre-existed, but
    'assert it rather than assume it: every block below depends on owning the
    'slot outright.
        TST_AssertSnapshotAvailability False, PROC_NAME & ".NoSnapshotOnEntry"

'------------------------------------------------------------------------------
' BLOCK 1 - TEST_EXCEL_UI_RUNCERTIFICATIONSELFTEST
'------------------------------------------------------------------------------
        UI_SetExcelUI StatusBar:=UI_Hide, FormulaBar:=UI_Show
        TST_WaitUI TEST_WAIT_SECONDS

        UI_CaptureExcelUIState
        TST_AssertSnapshotAvailability True, PROC_NAME & ".SelfTest.Captured"

    'Capture immediately, before anything else can clear Err
        On Error Resume Next

        Test_EXCEL_UI_RunCertificationSelfTest

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo 0

        TST_AssertRefusal _
            ExpectedNumber:=TEST_CERT_ERR_BASE + 21, _
            ExpectedSource:="Test_EXCEL_UI_RunCertificationSelfTest", _
            ExpectedDescription:= _
                "an explicit EXCEL_UI snapshot already exists; clear or " & _
                "restore it before running this destructive test", _
            ActualNumber:=RaisedNumber, _
            ActualSource:=RaisedSource, _
            ActualDescription:=RaisedDescription, _
            AssertionName:=PROC_NAME & ".SelfTest.Refusal"

        TST_AssertSnapshotAvailability True, PROC_NAME & ".SelfTest.Survived"

    'The flag can survive while the captured content does not, so restore
    'through it and assert the original state came back
        UI_SetExcelUI StatusBar:=UI_Show, FormulaBar:=UI_Hide
        TST_WaitUI TEST_WAIT_SECONDS

        UI_ResetExcelUIToSnapshot
        TST_WaitUI TEST_WAIT_SECONDS

        TST_AssertApplicationProperty _
            False, "DisplayStatusBar", PROC_NAME & ".SelfTest.StatusBarRestored"
        TST_AssertApplicationProperty _
            True, "DisplayFormulaBar", PROC_NAME & ".SelfTest.FormulaBarRestored"

        UI_ClearExcelUIStateSnapshot
        TST_AssertSnapshotAvailability False, PROC_NAME & ".SelfTest.Cleared"

'------------------------------------------------------------------------------
' BLOCK 2 - TEST_EXCEL_UI_RUNRIBBONSDIPROBE
'------------------------------------------------------------------------------
        UI_SetExcelUI StatusBar:=UI_Show, FormulaBar:=UI_Hide
        TST_WaitUI TEST_WAIT_SECONDS

        UI_CaptureExcelUIState
        TST_AssertSnapshotAvailability True, PROC_NAME & ".RibbonProbe.Captured"

        On Error Resume Next

        Test_EXCEL_UI_RunRibbonSdiProbe

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo 0

        TST_AssertRefusal _
            ExpectedNumber:=TEST_RIBBON_ERR_BASE + 1, _
            ExpectedSource:="Test_EXCEL_UI_RunRibbonSdiProbe", _
            ExpectedDescription:= _
                "an explicit EXCEL_UI snapshot already exists; clear or " & _
                "restore it before probing", _
            ActualNumber:=RaisedNumber, _
            ActualSource:=RaisedSource, _
            ActualDescription:=RaisedDescription, _
            AssertionName:=PROC_NAME & ".RibbonProbe.Refusal"

        TST_AssertSnapshotAvailability True, PROC_NAME & ".RibbonProbe.Survived"

        UI_SetExcelUI StatusBar:=UI_Hide, FormulaBar:=UI_Show
        TST_WaitUI TEST_WAIT_SECONDS

        UI_ResetExcelUIToSnapshot
        TST_WaitUI TEST_WAIT_SECONDS

        TST_AssertApplicationProperty _
            True, "DisplayStatusBar", PROC_NAME & ".RibbonProbe.StatusBarRestored"
        TST_AssertApplicationProperty _
            False, "DisplayFormulaBar", PROC_NAME & ".RibbonProbe.FormulaBarRestored"

        UI_ClearExcelUIStateSnapshot
        TST_AssertSnapshotAvailability False, PROC_NAME & ".RibbonProbe.Cleared"

'------------------------------------------------------------------------------
' BLOCK 3 - TEST_EXCEL_UI_RUNSNAPSHOTIDENTITY
'------------------------------------------------------------------------------
        UI_SetExcelUI StatusBar:=UI_Hide, FormulaBar:=UI_Hide
        TST_WaitUI TEST_WAIT_SECONDS

        UI_CaptureExcelUIState
        TST_AssertSnapshotAvailability True, PROC_NAME & ".SnapshotIdentity.Captured"

        On Error Resume Next

        Test_EXCEL_UI_RunSnapshotIdentity

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo 0

        TST_AssertRefusal _
            ExpectedNumber:=TEST_SNAPSHOT_ID_ERR_BASE + 1, _
            ExpectedSource:="Test_EXCEL_UI_RunSnapshotIdentity", _
            ExpectedDescription:= _
                "an explicit EXCEL_UI snapshot already exists; clear or " & _
                "restore it before running this destructive test", _
            ActualNumber:=RaisedNumber, _
            ActualSource:=RaisedSource, _
            ActualDescription:=RaisedDescription, _
            AssertionName:=PROC_NAME & ".SnapshotIdentity.Refusal"

        TST_AssertSnapshotAvailability True, PROC_NAME & ".SnapshotIdentity.Survived"

        UI_SetExcelUI StatusBar:=UI_Show, FormulaBar:=UI_Show
        TST_WaitUI TEST_WAIT_SECONDS

        UI_ResetExcelUIToSnapshot
        TST_WaitUI TEST_WAIT_SECONDS

        TST_AssertApplicationProperty _
            False, "DisplayStatusBar", _
            PROC_NAME & ".SnapshotIdentity.StatusBarRestored"
        TST_AssertApplicationProperty _
            False, "DisplayFormulaBar", _
            PROC_NAME & ".SnapshotIdentity.FormulaBarRestored"

        UI_ClearExcelUIStateSnapshot
        TST_AssertSnapshotAvailability False, PROC_NAME & ".SnapshotIdentity.Cleared"

'------------------------------------------------------------------------------
' BLOCK 4 - TEST_EXCEL_UI_RUNTITLEBARSDIIDENTITY
'------------------------------------------------------------------------------
        UI_SetExcelUI StatusBar:=UI_Show, FormulaBar:=UI_Show
        TST_WaitUI TEST_WAIT_SECONDS

        UI_CaptureExcelUIState
        TST_AssertSnapshotAvailability True, PROC_NAME & ".TitleBarSdi.Captured"

        On Error Resume Next

        Test_EXCEL_UI_RunTitleBarSdiIdentity

        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedDescription = Err.Description

        Err.Clear

        On Error GoTo 0

        TST_AssertRefusal _
            ExpectedNumber:=TEST_TITLEBAR_SDI_ERR_BASE + 1, _
            ExpectedSource:="Test_EXCEL_UI_RunTitleBarSdiIdentity", _
            ExpectedDescription:= _
                "an explicit EXCEL_UI snapshot already exists; clear or " & _
                "restore it before running this destructive test", _
            ActualNumber:=RaisedNumber, _
            ActualSource:=RaisedSource, _
            ActualDescription:=RaisedDescription, _
            AssertionName:=PROC_NAME & ".TitleBarSdi.Refusal"

        TST_AssertSnapshotAvailability True, PROC_NAME & ".TitleBarSdi.Survived"

        UI_SetExcelUI StatusBar:=UI_Hide, FormulaBar:=UI_Hide
        TST_WaitUI TEST_WAIT_SECONDS

        UI_ResetExcelUIToSnapshot
        TST_WaitUI TEST_WAIT_SECONDS

        TST_AssertApplicationProperty _
            True, "DisplayStatusBar", PROC_NAME & ".TitleBarSdi.StatusBarRestored"
        TST_AssertApplicationProperty _
            True, "DisplayFormulaBar", PROC_NAME & ".TitleBarSdi.FormulaBarRestored"

        UI_ClearExcelUIStateSnapshot
        TST_AssertSnapshotAvailability False, PROC_NAME & ".TitleBarSdi.Cleared"

'------------------------------------------------------------------------------
' LOG PASS
'------------------------------------------------------------------------------
        TST_Log PROC_NAME, "PASS", _
            "All four destructive runners refused and preserved the snapshot"

End Sub

Private Sub TST_LogHostWindows( _
    ByVal Tag As String)
'
'------------------------------------------------------------------------------
'                          LOG THE HOST WINDOW STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Log the windows Excel holds and their state, so a run that fails because a
'   window refused a property can be compared with one that did not.
'
' WHY THIS EXISTS
'   The cleanup cases alter windows and their properties. Logging the state of
'   every window at chosen points of a run, named by Tag, lets a run in which a
'   window refused a property be compared with one in which none did. Added to
'   diagnose DisplayHeadings refusals after the self-test cases (#35).
'
' INPUTS
'   Tag
'     The label of the point in the run
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Suppresses errors, so a read that fails is left out of the line.
'   - Builds one line: the window count, the caption of the active window,
'     ScreenUpdating and DisplayStatusBar.
'   - Appends, for each window, its index, caption, Visible, WindowState and
'     the type of its active sheet.
'   - Logs the line with TST_Log under Tag.
'
' ERROR POLICY
'   - Does not raise. Every read runs under On Error Resume Next.
'
' DEPENDENCIES
'   - Application.Windows, Application.ActiveWindow
'   - Application.ScreenUpdating, Application.DisplayStatusBar
'   - TST_Log
'
' NOTES
'   - Writes one TST_Log line and changes nothing.
'   - A read that fails is left out of the line; this helper never raises.
'
' HISTORY
'   2026-11-19 - Added to diagnose DisplayHeadings refusals after the
'                self-test cases (#35).
'
' UPDATED
'   2026-11-19
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TEST_CERTIFICATION.TST_LogHostWindows"

    Dim Index       As Long     'Window index
    Dim StateText   As String   'Text logged

'------------------------------------------------------------------------------
' READ THE HOST STATE
'------------------------------------------------------------------------------
    'A read that fails is left out of the line, so this helper never raises
        On Error Resume Next

        StateText = "windows=" & CStr(Application.Windows.Count) & _
            " active=" & Application.ActiveWindow.Caption & _
            " screenUpdating=" & CStr(Application.ScreenUpdating) & _
            " statusBar=" & CStr(Application.DisplayStatusBar)

        For Index = 1 To Application.Windows.Count
            StateText = StateText & " | " & CStr(Index) & ":" & _
                Application.Windows(Index).Caption & _
                " visible=" & CStr(Application.Windows(Index).Visible) & _
                " state=" & CStr(Application.Windows(Index).WindowState) & _
                " sheet=" & TypeName(Application.Windows(Index).ActiveSheet)
        Next Index

'------------------------------------------------------------------------------
' LOG THE STATE
'------------------------------------------------------------------------------
    'Write the line under the caller's tag
        TST_Log "TST_LogHostWindows", Tag, StateText

End Sub
