Attribute VB_Name = "M_EXCEL_UI_TITLEBAR"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: M_EXCEL_UI_TITLEBAR
'==============================================================================
' PURPOSE
'   Owns every WinAPI declaration, mutable frame state and style-merging rule
'   required to show or hide the title bar of a specified top-level Excel
'   window.
'
' WHY THIS EXISTS
'   Excel provides no object-model control over title-bar visibility, so the
'   only route is a GWL_STYLE update on the top-level window. That makes this
'   the single operating-system-sensitive part of the package.
'
'   Isolating it keeps M_EXCEL_UI free of WinAPI declarations and handle-scoped
'   mutable state, and confines the blast radius of any Windows or Office
'   behavior change to one module. It also lets the style-merge policy be
'   tested as pure arithmetic, with no window and no host required.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Resolves a top-level window handle, either one the caller supplies or
'     the active Excel Window paired with its own handle, and refuses an
'     active pair the host does not agree on.
'   - Keeps one frame-state entry per handle, created only for a handle that
'     an open Excel Window in Application.Windows reports, and retains that
'     Window as the entry's generation token. Before each new entry is
'     appended it reclaims every entry that fails the ownership test.
'   - Reads GWL_STYLE, merges only the five owned bits into the live style,
'     writes the result and repaints the frame with SetWindowPos. A repaint
'     that fails is recorded as a debt and paid first on the next call.
'   - Confirms every show from a live readback of the complete WS_CAPTION
'     mask before it reports success.
'   - Offers regression seams that arm faults, reset the registry, and read
'     or rebind registry state without a window. Not every UI_Internal
'     procedure is a seam: UI_InternalIsTitleBarFrameAlive and
'     UI_InternalMergeTitleBarStyleBits also serve production paths.
'
' ERROR POLICY
'   - Internal entry points return False plus diagnostic text.
'   - A zero API return is disambiguated from a genuine failure before being
'     reported.
'   - No user-interface message is displayed.
'
' DEPENDENCIES
'   None at project level. This module deliberately has no project-module
'   dependency, which is why it carries its own error-text builders rather
'   than calling the one in M_EXCEL_UI_RUNTIME. It calls user32
'   (GetWindowLong[Ptr]A, SetWindowLong[Ptr]A, SetWindowPos, IsWindow),
'   kernel32 (SetLastError) and the Excel Application object (ActiveWindow,
'   hWnd, Windows).
'
' NOTES
'   - Title-bar behavior can vary with Excel version, window state, Windows
'     desktop-composition settings and other loaded add-ins. It is documented
'     as best effort throughout.
'   - The merge arithmetic relies on GWL_STYLE never setting bit 31 on Excel's
'     main window, which holds because that window is not WS_POPUP. Were it
'     set, the Long mask would sign-extend when widened to LongPtr.
'   - Module state is lost on a VBA project reset while the window style
'     itself survives, because the style belongs to the running Excel process.
'   - Windows reissues window handles once the window that held one has
'     closed, and IsWindow cannot tell a reissued handle from the original: it
'     answers for whatever window holds the handle now. An entry is therefore
'     reused only while its retained Window object still reports the stored
'     handle. An entry that also claims the frame, by having hidden it or by
'     owing a repaint, must in addition find the live owned bits equal to
'     LastWrittenBits; that comparison checks state consistency, not
'     identity. The deliberate cost is that a frame change made by Excel or
'     another add-in while this component holds the frame hidden also discards
'     the entry. The baseline is then recaptured from the live bits, which is
'     the same self-healing rule that already applies while the component
'     owns nothing. The regression for ICR-UI-112-P2-02 (#32) keeps the
'     stored handle value unchanged and attributes the entry to another
'     window generation, with equal-zero and equal-nonzero owned bits.
'   - The frame-state registry is bounded by compaction, not by growth alone.
'     Before each new entry is appended, every entry that fails the ownership
'     test in UI_FrameStateEntryHolds is reclaimed, which includes every entry
'     whose handle no longer passes IsWindow, so a long session that opens and
'     closes many workbook windows does not accumulate dead entries.
'   - Conditional compilation appears inside the frame-state Type so that one
'     declaration serves both handle widths. The alternative, declaring the
'     whole Type twice, duplicates the member list and lets the two copies
'     drift apart.
'
' INTERNAL SURFACE
'   Entry points used by the snapshot engine:
'   - UI_TryGetActiveFramePair
'   - UI_TryGetTitleBarVisibleForHwnd
'   - UI_TrySetTitleBarVisibleForHwndIfNeeded
'   - UI_InternalIsTitleBarFrameAlive
'
'   Active-window wrappers, kept for callers that have no target of their own:
'   - UI_TryGetActiveTitleBarHwnd
'   - UI_TryGetTitleBarVisible
'   - UI_TrySetTitleBarVisibleIfNeeded
'
'   Regression seams:
'   - UI_InternalMergeTitleBarStyleBits
'   - UI_InternalResetTitleBarBaseline
'   - UI_InternalIsFrameRefreshPending
'   - UI_InternalInjectFrameRefreshFailure
'   - UI_InternalInjectFramePairFault
'   - UI_InternalInjectWindowStyleFault
'   - UI_InternalSimulateFrameGenerationReuse
'   - UI_InternalTryReadFrameState
'
' OWNERSHIP MODEL
'   This module claims exactly five GWL_STYLE bits and nothing else:
'
'       WS_CAPTION      &HC00000    caption bar (WS_BORDER Or WS_DLGFRAME)
'       WS_SYSMENU      &H80000     system menu
'       WS_THICKFRAME   &H40000     sizing frame
'       WS_MINIMIZEBOX  &H20000     minimize box
'       WS_MAXIMIZEBOX  &H10000     maximize box
'
'   Their union is TITLEBAR_OWNED_STYLE_MASK (&HCF0000).
'
'   WS_CAPTION is a composite: WS_BORDER (&H800000) Or WS_DLGFRAME (&H400000).
'   A title bar is visible only when BOTH bits are set. A style carrying just
'   one of them is a plain border or a dialog frame, not a caption, so every
'   visibility decision in this module tests the complete mask,
'   (style And WS_CAPTION) = WS_CAPTION, and never "any caption bit".
'
'   Restoring a whole previously captured GWL_STYLE value would overwrite
'   unrelated style changes made later by Excel, another add-in or caller code.
'   Every write therefore merges only the owned bits into the CURRENT style and
'   leaves every other bit exactly as found.
'
' TARGET MODEL
'   Under the Single Document Interface used by modern Excel, each workbook
'   window is its own top-level window and Application.Hwnd returns whichever
'   one is active at the moment it is read. A module that resolves the target
'   on every call therefore cannot promise that a value read from one window is
'   written back to the same window.
'
'   Every operation in this module consequently takes an explicit handle. The
'   caller decides which frame it means and holds that decision for the whole
'   capture/restore round trip. The no-argument wrappers resolve the active
'   window once and are documented as active-window operations, which is a
'   contract this module can actually keep.
'
' FRAME STATE REGISTRY
'   Frame state is keyed by handle. Each entry pairs a tTitleBarFrameState
'   with the Excel Window retained beside it in m_FrameStateWindows:
'
'       hWnd             the top-level window the entry belongs to
'       OwnedStyleBits   the baseline a show will re-apply
'       HasBaseline      whether OwnedStyleBits has ever been captured
'       ComponentHidden  whether THIS component hid the frame
'       RefreshPending   whether a style write succeeded but its frame
'                        refresh did not, and must be retried first
'       LastWrittenBits  the owned bits this component last wrote there
'       Window           the retained generation identity paired with hWnd
'
'   ComponentHidden is what makes the baseline self-healing. While the
'   component does not own a hidden state, the live owned bits are the truth
'   and the baseline is recaptured from them on every call, so a legitimate
'   frame change made by Excel or another add-in is adopted rather than
'   overwritten. Once the component has hidden the frame, the live bits are
'   the component's own zeros and the stored baseline is the only surviving
'   record of what to restore, so it is left alone.
'
'   The retained Window object is the generation token. Its current Window.hWnd
'   must still equal the stored native handle before any slot is reused.
'   LastWrittenBits remains a state-consistency check, never identity proof:
'   equal zero or equal non-zero style bits can occur on unrelated windows.
'
'   v1.1.2 proved an entry by owned-bit equality alone. That proof was
'   partial: a window that inherited a closed window's handle and carried the
'   same owned bits passed it, and took over the closed window's baseline,
'   ownership flag and refresh debt. v1.1.3 adds the retained Window as the
'   generation identity, so such an entry is discarded before any of that
'   state is used.
'
' DESIGN PRINCIPLES
'   - The merge policy is a pure function, deliberately separated from the
'     WinAPI write so it can be validated deterministically.
'   - Frame state is per handle. Operating on a second window never destroys
'     the state of the first.
'   - An entry is reused only while its retained Window still reports the
'     stored handle and the handle names a live window; an entry that claims
'     the frame must also find the live owned bits equal to LastWrittenBits.
'     Neither a handle nor equal style bits is an identity on its own.
'   - A style write and its frame refresh are treated as one unit of work. If
'     the refresh fails the debt is recorded and paid before the next call is
'     allowed to conclude that there is nothing to do.
'   - Entry points are fail-soft and report through a ByRef FailMsg.
'
' WINAPI ERROR CAPTURE
'   Err.LastDllError is the only source of a native error code here. VBA sets
'   it after every Declare call, the next Declare call replaces it, and
'   Err.Clear or any On Error statement resets it. Every native call whose
'   error is reported therefore follows one sequence, with nothing between
'   its three statements:
'
'       SetLastError 0                  clear the thread last-error
'       Result = <API>(...)             call, result copied to a local
'       DllError = Err.LastDllError     capture, the very next statement
'
'   No other call, formatting or logging helper, or On Error statement may sit
'   inside that sequence. GetWindowLong[Ptr] and SetWindowLong[Ptr] can return
'   zero legitimately, so a zero result with a captured error of zero is a
'   valid value and a zero result with a non-zero captured error is a failure.
'   A non-zero result is success, whatever error the thread still holds. The
'   failure text names the exported API, the operation, the captured error and
'   the target hWnd. GetLastError is not declared: a second route to the same
'   state is a second place for the ordering rule to drift. The static gate
'   checks the sequence in every compilation.
'
' PLATFORM / COMPATIBILITY
'   - Windows only.
'   - Compiles for 32-bit and 64-bit Office through conditional compilation:
'       VBA7 + Win64  => GetWindowLongPtr / SetWindowLongPtr
'       VBA7 + Win32  => GetWindowLong / SetWindowLong with LongPtr handles
'       pre-VBA7      => GetWindowLong / SetWindowLong with Long handles
'     Releases are certified on 64-bit Office only.
'
' AUTHOR
'   Daniele Penza
'
' VERSION
'   1.2.0
'
' HISTORY
'   2026-12-17 - The platform note says the module compiles for 32-bit
'                Office, not that it supports it: releases are certified on
'                64-bit Office only (#318). No behavior change.
'   2026-12-13 - Module header reviewed against the v1.1.3 behavior: entry
'                reuse is proved by the retained Window, entries are created
'                only for an open Excel Window, the production UI_Internal
'                procedures, the external calls and the registry fields (#36).
'                Two worker comments no longer call equal style bits an
'                identity. No behavior change.
'   2026-12-11 - Dropped the Alias that repeated the SetLastError name: the
'                VBE removes it, so the exported module now matches the
'                source (#46). No behavior change.
'   2026-11-18 - Every title-bar visibility decision now tests the complete
'                WS_CAPTION mask, (style And WS_CAPTION) = WS_CAPTION: the
'                visibility reader, the show fallback condition and both show
'                readbacks. A baseline or frame that carries only WS_BORDER or
'                only WS_DLGFRAME is no longer taken for a visible caption
'                (#6).
'   2026-11-16 - Replaced the UI_InternalSimulateFrameHandleReuse seam, which
'                also changed the stored hWnd, with
'                UI_InternalSimulateFrameGenerationReuse, which keeps the hWnd
'                and changes only the retained Window, and added the
'                read-only UI_InternalTryReadFrameState seam (#32).
'   2026-11-06 - Captured the native error through Err.LastDllError straight
'                after each WinAPI call and removed the GetLastError
'                declarations. A failure now names the API, operation, error
'                and hWnd. Added the UI_InternalInjectWindowStyleFault seam
'                (#27).
'   2026-11-06 - Header and comments aligned with the code (#114).
'   2026-09-03 - Bound each frame-state entry to the retained Excel Window
'                that owns its handle and applied the full ownership test
'                during compaction. Added UI_TryGetActiveFramePair, which
'                refuses an active pair the host does not agree on, and a
'                WS_CAPTION readback before a show reports success. Added the
'                UI_InternalInjectFramePairFault and
'                UI_InternalSimulateFrameHandleReuse seams.
'                ICR-UI-112-P2-02 (#32) and ICR-UI-112-P2-03 (#6) remain
'                open.
'   2026-08-21 - Recorded the owned bits each write leaves behind and made the
'                registry prove an entry before reusing it, so a reissued
'                handle that carries different owned bits no longer inherits
'                the state of the window that used to hold it. Addressed
'                ICR-UI-111-P2-01; the equal-bits case was reopened as
'                ICR-UI-112-P2-02 (#32).
'   2026-08-19 - Removed the unused per-handle baseline-reset seam.
'   2026-08-19 - Replaced the singleton frame baseline with a per-handle
'                registry, added the explicit-target entry points, and made a
'                failed frame refresh a recorded debt rather than a silent
'                one. Fixes ICR-UI-P1-01, ICR-UI-P2-04 and ICR-UI-P2-03.
'   2026-08-18 - Reformatted to the project house style. No behavior change.
'
' UPDATED
'   2026-12-17
'==============================================================================

'------------------------------------------------------------------------------
' WIN32 / WIN64 API DECLARATIONS
'------------------------------------------------------------------------------
#If VBA7 Then

    #If Win64 Then

        Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias _
            "GetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As _
            LongPtr

        Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias _
            "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, _
            ByVal dwNewLong As LongPtr) As LongPtr

    #Else

        Private Declare PtrSafe Function GetWindowLong Lib "user32" Alias _
            "GetWindowLongA" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As Long

        Private Declare PtrSafe Function SetWindowLong Lib "user32" Alias _
            "SetWindowLongA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, _
            ByVal dwNewLong As Long) As Long

    #End If

    Private Declare PtrSafe Function SetWindowPos Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal hWndInsertAfter As LongPtr, _
        ByVal X As Long, _
        ByVal Y As Long, _
        ByVal cx As Long, _
        ByVal cy As Long, _
        ByVal uFlags As Long) As Long

    Private Declare PtrSafe Function IsWindow Lib "user32" ( _
        ByVal hWnd As LongPtr) As Long

    Private Declare PtrSafe Sub SetLastError Lib "kernel32" ( _
        ByVal dwErrCode As Long)

#Else

    Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" ( _
        ByVal hWnd As Long, _
        ByVal nIndex As Long) As Long

    Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" ( _
        ByVal hWnd As Long, _
        ByVal nIndex As Long, _
        ByVal dwNewLong As Long) As Long

    Private Declare Function SetWindowPos Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal hWndInsertAfter As Long, _
        ByVal X As Long, _
        ByVal Y As Long, _
        ByVal cx As Long, _
        ByVal cy As Long, _
        ByVal uFlags As Long) As Long

    Private Declare Function IsWindow Lib "user32" ( _
        ByVal hWnd As Long) As Long

    Private Declare Sub SetLastError Lib "kernel32" ( _
        ByVal dwErrCode As Long)

#End If

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Window-style index passed to the GetWindowLong / SetWindowLong family.
    Private Const GWL_STYLE As Long = -16

    'Exported names of the GWL_STYLE read and write in this compilation. Failure
    'text quotes them, so a report names the function that actually ran.
#If VBA7 Then
    #If Win64 Then
        Private Const API_GET_WINDOW_STYLE  As String = "GetWindowLongPtrA"
        Private Const API_SET_WINDOW_STYLE  As String = "SetWindowLongPtrA"
    #Else
        Private Const API_GET_WINDOW_STYLE  As String = "GetWindowLongA"
        Private Const API_SET_WINDOW_STYLE  As String = "SetWindowLongA"
    #End If
#Else
    Private Const API_GET_WINDOW_STYLE  As String = "GetWindowLongA"
    Private Const API_SET_WINDOW_STYLE  As String = "SetWindowLongA"
#End If

    'The five frame bits this module claims. Nothing outside this set is written.
    Private Const WS_CAPTION        As Long = &HC00000
    Private Const WS_SYSMENU        As Long = &H80000
    Private Const WS_THICKFRAME     As Long = &H40000
    Private Const WS_MINIMIZEBOX    As Long = &H20000
    Private Const WS_MAXIMIZEBOX    As Long = &H10000

    'Union of the five owned bits above, held as a literal so the merge helper
    'needs a single mask rather than five OR-ed constants on every call.
    Private Const TITLEBAR_OWNED_STYLE_MASK As Long = &HCF0000

    'Owned bits assumed when a show is requested and no baseline was ever captured
    'for the current handle. Restoring the full owned frame is the only safe
    'assumption in that case: the alternative is to re-apply the current hidden
    'bits, which silently leaves the title bar hidden and reports success.
    Private Const TITLEBAR_DEFAULT_STYLE_BITS   As Long = &HCF0000

    'SetWindowPos flags. Only the frame is recalculated: position, size, Z-order
    'and owner Z-order are all left untouched.
    Private Const SWP_NOSIZE        As Long = &H1
    Private Const SWP_NOMOVE        As Long = &H2
    Private Const SWP_NOZORDER      As Long = &H4
    Private Const SWP_FRAMECHANGED  As Long = &H20
    Private Const SWP_NOOWNERZORDER As Long = &H200

    'Slots added each time the frame-state registry has to grow. Excel sessions
    'rarely hold more than a handful of workbook windows, so a small step keeps the
    'registry compact without reallocating on every new window.
    Private Const FRAME_STATE_GROWTH_SLOTS  As Long = 8

'------------------------------------------------------------------------------
' PRIVATE TYPES
'------------------------------------------------------------------------------
    'One registry entry per top-level window this module has operated on. See the
    'FRAME STATE REGISTRY section of the module header for the invariants.
    Private Type tTitleBarFrameState
#If VBA7 Then
    hWnd                As LongPtr             'Window the entry belongs to
    OwnedStyleBits      As LongPtr             'Baseline a show re-applies
    LastWrittenBits     As LongPtr             'Owned bits last written here
#Else
    hWnd                As Long                'Window the entry belongs to
    OwnedStyleBits      As Long                'Baseline a show re-applies
    LastWrittenBits     As Long                'Owned bits last written here
#End If
        HasBaseline         As Boolean             'OwnedStyleBits ever captured
        ComponentHidden     As Boolean             'This component hid the frame
        RefreshPending      As Boolean             'Frame refresh still owed
    End Type

'------------------------------------------------------------------------------
' PRIVATE MODULE STATE
'------------------------------------------------------------------------------
    'Frame state per top-level window. Held only in memory and lost on a VBA
    'project reset, while the window styles themselves survive in the Excel process.
    Private m_FrameStates()         As tTitleBarFrameState
    Private m_FrameStateWindows()   As Object
    Private m_FrameStateCount       As Long

    'Regression seam. When True the next frame refresh reports failure without
    'calling SetWindowPos, so the refresh-debt path can be exercised without a
    'way to make Windows fail on demand.
    Private m_InjectFrameRefreshFailure As Boolean

    'Regression seam for the active-frame pair. The mismatch it stands in for is an
    'SDI activation transition observed mid-call, which cannot be provoked on
    'demand, so the fail-closed branch would otherwise never execute. Kinds are
    'private: the seam takes a Long rather than exporting an enumeration.
    '
    '   0  no fault
    '   1  the sampled Application.hWnd disagrees with the resolved Window.hWnd
    Private Const FRAME_PAIR_FAULT_NONE     As Long = 0
    Private Const FRAME_PAIR_FAULT_MISMATCH As Long = 1

    Private m_InjectFramePairFault  As Long

    'Regression seam for the GWL_STYLE read and write. Windows cannot be made to
    'return a valid zero, fail with a chosen error or leave a stale last-error on
    'demand, so each of those branches is reached by replacing what the capture
    'took, after it took it. Operations and kinds are private Longs, mirrored in
    'M_EXCEL_UI_TEST_TITLEBAR.
    '
    '   Operation   0  none   1  GWL_STYLE read   2  GWL_STYLE write
    '   Kind        0  no fault
    '               1  valid zero: the captured result becomes zero
    '               2  DLL error: the captured result becomes zero and the
    '                  captured error becomes the armed error
    '               3  stale error: the armed error is left in the thread
    '                  last-error before the clear, and the captured result
    '                  becomes zero
    Private Const WINDOW_STYLE_OP_NONE  As Long = 0
    Private Const WINDOW_STYLE_OP_READ  As Long = 1
    Private Const WINDOW_STYLE_OP_WRITE As Long = 2

    Private Const WINDOW_STYLE_FAULT_NONE           As Long = 0
    Private Const WINDOW_STYLE_FAULT_VALID_ZERO     As Long = 1
    Private Const WINDOW_STYLE_FAULT_DLL_ERROR      As Long = 2
    Private Const WINDOW_STYLE_FAULT_STALE_ERROR    As Long = 3

    Private m_InjectWindowStyleOperation    As Long
    Private m_InjectWindowStyleFault        As Long
    Private m_InjectWindowStyleError        As Long


#If VBA7 Then
Public Function UI_TryGetActiveFramePair( _
    ByRef WindowOut As Object, _
    ByRef HwndOut As LongPtr, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Public Function UI_TryGetActiveFramePair( _
    ByRef WindowOut As Object, _
    ByRef HwndOut As Long, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                          RESOLVE ACTIVE FRAME PAIR
'------------------------------------------------------------------------------
' PURPOSE
'   Resolve the active Excel Window together with the native handle read from
'   that same object, and refuse the pair when the host does not agree it is
'   the active frame.
'
' WHY THIS EXISTS
'   Two callers need this pair and were each resolving it themselves:
'   UI_TryGetActiveTitleBarHwnd here, and the title-bar capture in
'   M_EXCEL_UI_SNAPSHOT. One of them wanted the handle, the other wanted the
'   Window as well, so the snapshot could not reuse the handle-only helper and
'   duplicated the logic instead. A rule expressed twice is a rule that will
'   diverge.
'
'   Reading Window.hWnd from the Window that was just resolved makes the pair
'   internally consistent. It does not make it current. During an SDI
'   activation transition Application.ActiveWindow can return a Window that is
'   no longer the active native frame, and nothing in the pair itself reveals
'   that. A fire-and-forget title-bar write would then modify the previously
'   active window, and a snapshot would capture that frame and later restore it
'   reporting success.
'
' INPUTS
'   WindowOut
'     ByRef. Receives the resolved Excel Window, or Nothing on failure.
'
'   HwndOut
'     ByRef. Receives the handle read from that same Window, or zero.
'
'   FailMsg
'     ByRef. Receives the reason on failure, or an empty string.
'
' RETURNS
'   TRUE only when a live frame was resolved and the host agreed it is active.
'
' BEHAVIOR
'   no active Window            FALSE, Nothing, zero
'   sampled handle disagrees    FALSE, Nothing, zero - fail closed
'   frame is not alive          FALSE, Nothing, zero
'   otherwise                   TRUE with the paired Window and handle
'
' ERROR POLICY
'   - Never raises. An unexpected runtime error is reported through FailMsg.
'
' DEPENDENCIES
'   - UI_InternalIsTitleBarFrameAlive
'   - UI_TitleBarBuildRuntimeErrorText
'
' NOTES
'   The comparison narrows the race; it does not close it. Both values can move
'   during a transition, so no sampling order makes the pair provably current.
'   What it buys is that a disagreement becomes visible instead of being acted
'   on, which is the difference between failing and silently changing the wrong
'   window.
'
'   No retry is attempted. A retry would be a second unverified observation,
'   and the caller is better served by a refusal it can report than by a pair
'   that happened to agree on the second look.
'
' CALLED FROM
'   - UI_TryGetActiveTitleBarHwnd
'   - M_EXCEL_UI_SNAPSHOT
'
' UPDATED
'   2026-09-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TryGetActiveFramePair"

    Dim ActiveTargetWindow  As Object   'Window the handle is read from

#If VBA7 Then
    Dim SampledHwnd As LongPtr  'Application-level active handle
#Else
    Dim SampledHwnd As Long 'Application-level active handle
#End If

    Dim Fault   As Long 'Armed regression fault, if any

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until a live, agreed pair has been resolved
        UI_TryGetActiveFramePair = False

        Set WindowOut = Nothing
        HwndOut = 0
        FailMsg = vbNullString

    'One-shot: consumed here whether or not it fires, so a test that forgets to
    'disarm cannot fault every later resolution in the session
        Fault = m_InjectFramePairFault
        m_InjectFramePairFault = FRAME_PAIR_FAULT_NONE

'------------------------------------------------------------------------------
' RESOLVE THE PAIR
'------------------------------------------------------------------------------
    'Resolve one Excel Window first, then read the native handle from that same
    'object, so the two describe each other rather than being collected
    'independently
        Set ActiveTargetWindow = Application.ActiveWindow

        If ActiveTargetWindow Is Nothing Then
            FailMsg = "no active Excel Window is available"
            GoTo SafeExit
        End If

        HwndOut = ActiveTargetWindow.hWnd

'------------------------------------------------------------------------------
' AGREE WITH THE HOST
'------------------------------------------------------------------------------
    'An internally consistent pair can still be stale. Sample the
    'application-level active handle and refuse when the two disagree.
        SampledHwnd = Application.hWnd

        If Fault = FRAME_PAIR_FAULT_MISMATCH Then
            SampledHwnd = HwndOut + 1
        End If

        If SampledHwnd <> HwndOut Then
            HwndOut = 0
            FailMsg = "the active Excel Window is not the active native frame"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' VALIDATE THE FRAME
'------------------------------------------------------------------------------
    'Reject a handle that is absent or no longer refers to a window
        If Not UI_InternalIsTitleBarFrameAlive(HwndOut) Then
            HwndOut = 0
            FailMsg = "invalid Excel window handle"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
        Set WindowOut = ActiveTargetWindow
        UI_TryGetActiveFramePair = True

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
        Set WindowOut = Nothing
        HwndOut = 0
        FailMsg = UI_TitleBarBuildRuntimeErrorText
        Resume SafeExit

End Function

Public Sub UI_InternalInjectFramePairFault( _
    ByVal FaultKind As Long)
'
'------------------------------------------------------------------------------
'                             ARM FRAME PAIR FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Arm a one-shot fault for the next active-frame pair resolution.
'
' WHY THIS EXISTS
'   UI_TryGetActiveFramePair refuses a pair the host does not agree is active.
'   That branch is reached only during an SDI activation transition observed
'   mid-call, which cannot be provoked on demand, so without a seam the
'   fail-closed path would never execute. An untested fail-closed path is the
'   defect this pairing exists to prevent.
'
' INPUTS
'   FaultKind
'     0  no fault
'     1  force the sampled application handle to disagree with the resolved
'        Window handle
'
'     Values are plain Longs so this seam adds one procedure and no type. The
'     mapping is mirrored by private constants here and in the regression
'     module; neither is exported.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Records the fault for the next resolution to consume.
'   - The armed value is consumed whether or not it fires, so a test that
'     forgets to disarm cannot fault every later resolution in the session.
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
'     keeps it off the external facade, so this is project-public surface.
'   - Production code must never call it.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_TITLEBAR
'   - M_EXCEL_UI_TEST_CERTIFICATION
'
' UPDATED
'   2026-09-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET SEAM
'------------------------------------------------------------------------------
    'Record the armed state for the next resolution to consume
        m_InjectFramePairFault = FaultKind

End Sub

#If VBA7 Then
Public Function UI_TryGetActiveTitleBarHwnd( _
    ByRef HwndOut As LongPtr, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Public Function UI_TryGetActiveTitleBarHwnd( _
    ByRef HwndOut As Long, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                       RESOLVE ACTIVE TITLE BAR HANDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Resolves and validates the top-level window handle Excel currently reports
'   as active.
'
' WHY THIS EXISTS
'   Under the Single Document Interface, Application.Hwnd is not a property of
'   the process: it is a property of whichever workbook window happens to be
'   active when it is read. Any caller that must read a frame now and write it
'   back later has to resolve the handle ONCE and keep it, or the two ends of
'   the operation can address different windows.
'
'   The snapshot engine needs the Window as well and calls
'   UI_TryGetActiveFramePair directly. This wrapper serves the active-window
'   entry points, which need only the handle. It is deliberately separate from
'   the read and write helpers so that the caller, not this module, owns the
'   decision about which frame is meant.
'
' INPUTS
'   HwndOut
'     ByRef. Receives the active top-level window handle. Zero on failure.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => HwndOut holds a handle that currently passes IsWindow.
'     False => no usable active handle; see UI_TryGetActiveFramePair.
'
' BEHAVIOR
'   - Delegates to UI_TryGetActiveFramePair and releases the Window it
'     returns.
'   - Fails when no active Window is available, when Application.Hwnd names
'     a different frame, or when the handle is not a live window.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_TryGetActiveFramePair
'
' NOTES
'   The handle is valid only for as long as that window is open. Callers that
'   retain it must re-probe with UI_InternalIsTitleBarFrameAlive before use.
'
' CALLED FROM
'   - UI_TryGetTitleBarVisible
'   - UI_TrySetTitleBarVisibleIfNeeded
'   - M_EXCEL_UI_TEST_TITLEBAR
'
' HISTORY
'   2026-09-03 - Paired the active Excel Window with its own hWnd, then
'                delegated to UI_TryGetActiveFramePair.
'   2026-08-19
'
' UPDATED
'   2026-09-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TryGetActiveTitleBarHwnd"

    Dim ResolvedWindow  As Object   'Discarded; this caller wants the handle

'------------------------------------------------------------------------------
' DELEGATE
'------------------------------------------------------------------------------
    'One implementation of the identity rule lives in UI_TryGetActiveFramePair.
    'This wrapper exists because two of its three callers want only the handle,
    'and keeping its signature unchanged meant no caller had to move.
        UI_TryGetActiveTitleBarHwnd = _
            UI_TryGetActiveFramePair(ResolvedWindow, HwndOut, FailMsg)

    'Release the Window this caller did not ask for
        Set ResolvedWindow = Nothing

End Function

#If VBA7 Then
Public Function UI_TryGetTitleBarVisibleForHwnd( _
    ByVal TargetHwnd As LongPtr, _
    ByRef IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Public Function UI_TryGetTitleBarVisibleForHwnd( _
    ByVal TargetHwnd As Long, _
    ByRef IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                     READ TITLE BAR VISIBILITY FOR HANDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Reads title-bar visibility from the window style of an explicitly supplied
'   top-level window.
'
' WHY THIS EXISTS
'   The snapshot engine must be able to say which window a captured Boolean
'   came from. Reading through Application.Hwnd cannot support that claim,
'   because the answer changes with the active window.
'
' INPUTS
'   TargetHwnd
'     Top-level window to read.
'
'   IsVisible
'     ByRef. Receives True when the complete WS_CAPTION mask is set, that is
'     when both WS_BORDER and WS_DLGFRAME are set.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the style was read and IsVisible is meaningful.
'     False => the handle or the style read was unusable.
'
' BEHAVIOR
'   - Rejects a handle that no longer refers to a window.
'   - Reads GWL_STYLE using the API matching the host bitness.
'   - Reports visibility from the complete WS_CAPTION mask:
'     (style And WS_CAPTION) = WS_CAPTION. A style with only WS_BORDER or only
'     WS_DLGFRAME reports False.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_InternalIsTitleBarFrameAlive
'   - UI_TryGetWindowStyle
'   - UI_TitleBarBuildRuntimeErrorText
'
' NOTES
'   The complete WS_CAPTION mask is the visibility signal; the other four owned
'   bits travel with it but do not participate in this decision.
'
' CALLED FROM
'   - M_EXCEL_UI_SNAPSHOT
'   - UI_TryGetTitleBarVisible
'
' HISTORY
'   2026-11-18 - Tests the complete mask instead of any caption bit (#6).
'   2026-08-19
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TryGetTitleBarVisibleForHwnd"

#If VBA7 Then
    Dim StyleValue  As LongPtr  'Live GWL_STYLE value
#Else
    Dim StyleValue  As Long 'Live GWL_STYLE value
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the style has been read
        UI_TryGetTitleBarVisibleForHwnd = False

    'Initialize the output and the failure message buffer
        IsVisible = False
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject a handle that is absent or no longer refers to a window
        If Not UI_InternalIsTitleBarFrameAlive(TargetHwnd) Then
            FailMsg = "target window is not available; hWnd=" & CStr(TargetHwnd)
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' READ STYLE
'------------------------------------------------------------------------------
    'Read the live style through the shared bitness-aware helper
        If Not UI_TryGetWindowStyle(TargetHwnd, StyleValue, FailMsg) Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RETURN RESULT
'------------------------------------------------------------------------------
    'Visibility requires the complete caption mask. WS_CAPTION is WS_BORDER Or
    'WS_DLGFRAME, and a style carrying only one of the two is not a caption.
        IsVisible = ((StyleValue And WS_CAPTION) = WS_CAPTION)
        UI_TryGetTitleBarVisibleForHwnd = True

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
        FailMsg = UI_TitleBarBuildRuntimeErrorText
        Resume SafeExit

End Function

Public Function UI_TryGetTitleBarVisible( _
    ByRef IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                       READ ACTIVE TITLE BAR VISIBILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Reads title-bar visibility from the top-level window Excel currently
'   reports as active.
'
' WHY THIS EXISTS
'   Retained as an active-window convenience wrapper for callers that have no
'   target of their own. It is deliberately no longer used by the snapshot
'   engine, which resolves and retains its own handle.
'
' INPUTS
'   IsVisible
'     ByRef. Receives True when the complete WS_CAPTION mask is set on the
'     active window.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the style was read and IsVisible is meaningful.
'     False => no active handle was available, or the read failed.
'
' BEHAVIOR
'   - Resolves the active handle, then delegates to the explicit-target read.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_TryGetActiveTitleBarHwnd
'   - UI_TryGetTitleBarVisibleForHwnd
'
' NOTES
'   The value describes the active window at the instant of the call and must
'   not be stored for later restoration. Use the explicit-target entry points
'   for anything that spans two operations.
'
' CALLED FROM
'   M_EXCEL_UI_TEST_TITLEBAR.TST_Case_TitleBarVisibilityRequiresCompleteCaption
'   and M_DEMO_CLEANUP_TESTS.Demo_Test_TitleBarState. No production procedure
'   calls it.
'
' UPDATED
'   2026-08-19
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TryGetTitleBarVisible"

#If VBA7 Then
    Dim TargetHwnd  As LongPtr  'Active top-level window handle
#Else
    Dim TargetHwnd  As Long 'Active top-level window handle
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Assume failure until the delegate reports otherwise
        UI_TryGetTitleBarVisible = False

    'Initialize the output and the failure message buffer
        IsVisible = False
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' RESOLVE ACTIVE TARGET
'------------------------------------------------------------------------------
    'Resolve the active handle once and hand it to the explicit-target read
        If Not UI_TryGetActiveTitleBarHwnd(TargetHwnd, FailMsg) Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Delegate to the single implementation of the read
        UI_TryGetTitleBarVisible = UI_TryGetTitleBarVisibleForHwnd( _
            TargetHwnd:=TargetHwnd, _
            IsVisible:=IsVisible, _
            FailMsg:=FailMsg)

End Function

#If VBA7 Then
Public Function UI_TrySetTitleBarVisibleForHwndIfNeeded( _
    ByVal TargetHwnd As LongPtr, _
    ByVal IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Public Function UI_TrySetTitleBarVisibleForHwndIfNeeded( _
    ByVal TargetHwnd As Long, _
    ByVal IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                     SET TITLE BAR VISIBILITY FOR HANDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Applies the requested title-bar state to an explicitly supplied top-level
'   window through the owned-style-bit worker.
'
' WHY THIS EXISTS
'   Title-bar visibility alone is not a sufficient basis for no-op detection,
'   because another owned frame bit may still require restoration while
'   WS_CAPTION already matches, and because a previous call may have left a
'   frame refresh outstanding. The worker evaluates both before deciding that
'   there is nothing to do.
'
' INPUTS
'   TargetHwnd
'     Top-level window to update.
'
'   IsVisible
'     Requested title-bar visibility.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the owned bits and the frame are in the requested state.
'     False => the update was attempted and failed.
'
' BEHAVIOR
'   - Delegates to UI_TrySetTitleBarVisibleForHwndWorker.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_TrySetTitleBarVisibleForHwndWorker
'   - UI_TitleBarBuildRuntimeErrorText
'
' NOTES
'   The IfNeeded decision itself lives in the worker; this entry point exists to
'   present the same naming shape as the M_EXCEL_UI_RUNTIME helpers.
'
' CALLED FROM
'   - M_EXCEL_UI_SNAPSHOT
'   - UI_TrySetTitleBarVisibleIfNeeded
'
' UPDATED
'   2026-08-19
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TrySetTitleBarVisibleForHwndIfNeeded"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the worker reports otherwise
        UI_TrySetTitleBarVisibleForHwndIfNeeded = False

    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
    'Delegate the owned-bit merge, write and frame refresh
        UI_TrySetTitleBarVisibleForHwndIfNeeded = _
            UI_TrySetTitleBarVisibleForHwndWorker( _
                TargetHwnd:=TargetHwnd, _
                IsVisible:=IsVisible, _
                FailMsg:=FailMsg)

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
        FailMsg = UI_TitleBarBuildRuntimeErrorText
        Resume SafeExit

End Function

Public Function UI_TrySetTitleBarVisibleIfNeeded( _
    ByVal IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                       SET ACTIVE TITLE BAR VISIBILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Applies the requested title-bar state to the top-level window Excel
'   currently reports as active.
'
' WHY THIS EXISTS
'   Retained as an active-window convenience wrapper for the fire-and-forget
'   show/hide entry points, whose documented scope IS the active window. The
'   snapshot engine deliberately does not use it: restoring through whichever
'   window happens to be active is the defect this module was reworked to
'   remove.
'
' INPUTS
'   IsVisible
'     Requested title-bar visibility.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the owned bits and the frame are in the requested state.
'     False => no active handle was available, or the update failed.
'
' BEHAVIOR
'   - Resolves the active handle, then delegates to the explicit-target write.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_TryGetActiveTitleBarHwnd
'   - UI_TrySetTitleBarVisibleForHwndIfNeeded
'
' NOTES
'   The result describes the window that was active at the instant of the
'   call. A caller that must write back to the same window later retains the
'   handle and uses UI_TrySetTitleBarVisibleForHwndIfNeeded.
'
' CALLED FROM
'   - M_EXCEL_UI
'
' UPDATED
'   2026-08-19
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TrySetTitleBarVisibleIfNeeded"

#If VBA7 Then
    Dim TargetHwnd  As LongPtr  'Active top-level window handle
#Else
    Dim TargetHwnd  As Long 'Active top-level window handle
#End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Assume failure until the delegate reports otherwise
        UI_TrySetTitleBarVisibleIfNeeded = False

    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' RESOLVE ACTIVE TARGET
'------------------------------------------------------------------------------
    'Resolve the active handle once and hand it to the explicit-target write
        If Not UI_TryGetActiveTitleBarHwnd(TargetHwnd, FailMsg) Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
    'Delegate to the single implementation of the write
        UI_TrySetTitleBarVisibleIfNeeded = _
            UI_TrySetTitleBarVisibleForHwndIfNeeded( _
                TargetHwnd:=TargetHwnd, _
                IsVisible:=IsVisible, _
                FailMsg:=FailMsg)

End Function

#If VBA7 Then
Public Function UI_InternalIsTitleBarFrameAlive( _
    ByVal TargetHwnd As LongPtr) _
    As Boolean
#Else
Public Function UI_InternalIsTitleBarFrameAlive( _
    ByVal TargetHwnd As Long) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                         PROBE FRAME HANDLE LIVENESS
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a retained handle still refers to a live window.
'
' WHY THIS EXISTS
'   A captured handle outlives the window it names. Windows is free to reuse a
'   handle value once the original window is destroyed, so a snapshot that
'   retained only a handle could restore state into an unrelated window and
'   report success. Probing before every use turns that silent misdirection
'   into a reported failure.
'
' INPUTS
'   TargetHwnd
'     Handle to probe.
'
' RETURNS
'   Boolean
'     True  => the handle currently refers to a window.
'     False => the handle is zero, destroyed, or could not be probed.
'
' BEHAVIOR
'   - Treats a zero handle as not alive without calling the API.
'
' ERROR POLICY
'   - Does not raise. Any unexpected error is reported as not alive.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   Handle reuse means a True result proves a window exists, not that it is the
'   same window. Every caller therefore pairs this probe with something a handle
'   cannot carry: the snapshot engine and the frame registry each hold a
'   retained Window object, which cannot be reissued, and require its
'   Window.hWnd to equal the stored handle. The registry's comparison of the
'   live owned bits with LastWrittenBits checks state consistency, not
'   identity.
'
' CALLED FROM
'   - M_EXCEL_UI_SNAPSHOT
'   - This module
'
' HISTORY
'   2026-09-03 - Both pairings now rest on a retained Window object.
'   2026-08-21 - Recorded the second pairing, added with the frame-registry
'                proof.
'   2026-08-19
'
' UPDATED
'   2026-09-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_InternalIsTitleBarFrameAlive"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume not alive until the probe says otherwise
        UI_InternalIsTitleBarFrameAlive = False

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A zero handle never refers to a window, so do not call the API for it
        If TargetHwnd = 0 Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' PROBE HANDLE
'------------------------------------------------------------------------------
    'IsWindow returns a BOOL, so any non-zero result means the window exists
        UI_InternalIsTitleBarFrameAlive = (IsWindow(TargetHwnd) <> 0)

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
    'A probe that cannot complete must never claim the window is usable
        UI_InternalIsTitleBarFrameAlive = False

End Function

Public Sub UI_InternalResetTitleBarBaseline()

'
'------------------------------------------------------------------------------
'                          RESET FRAME STATE REGISTRY
'------------------------------------------------------------------------------
' PURPOSE
'   Discards the entire frame-state registry, returning this module to the
'   state it holds before its first title-bar call of the session.
'
' WHY THIS EXISTS
'   The show-recovery defect only appears when a show is requested while no
'   baseline has been captured and the frame is already hidden. That is the
'   state left by a VBA project reset, because the window style belongs to the
'   Excel process and survives, while this module's state does not.
'
'   A regression case cannot reach that state on its own. VBA offers no
'   supported way to clear another module's private variables, and any earlier
'   title-bar operation in the same session, including the round-trip case that
'   runs before it, captures a baseline first. Without this entry point the
'   guarding case silently exercises the ordinary path and passes whether or
'   not the defect is present.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Discards every registry entry, including any outstanding refresh debt.
'   - Touches no window style. Live frames are left exactly as they are.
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
'   - Not part of the supported public API. Production code must never call it:
'     doing so discards the frame every pending show would restore.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_TITLEBAR
'
' HISTORY
'   2026-11-06 - Also disarms the window-style seam (#27).
'   2026-08-19
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CLEAR REGISTRY
'------------------------------------------------------------------------------
    'Release every entry and reset the count, leaving live windows untouched
        Erase m_FrameStates
        Erase m_FrameStateWindows
        m_FrameStateCount = 0

    'Drop any armed regression seam so one test cannot leak into the next
        m_InjectFrameRefreshFailure = False
        m_InjectWindowStyleOperation = WINDOW_STYLE_OP_NONE
        m_InjectWindowStyleFault = WINDOW_STYLE_FAULT_NONE
        m_InjectWindowStyleError = 0

End Sub

#If VBA7 Then
Public Function UI_InternalIsFrameRefreshPending( _
    ByVal TargetHwnd As LongPtr) _
    As Boolean
#Else
Public Function UI_InternalIsFrameRefreshPending( _
    ByVal TargetHwnd As Long) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                           READ FRAME REFRESH DEBT
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a style write succeeded for a window while its frame
'   refresh did not, leaving a repaint owed.
'
' WHY THIS EXISTS
'   The refresh-debt behavior is invisible from the outside: a caller sees a
'   failure, and the retry happens inside the next call. Without a seam the
'   regression case can only assert that the second call succeeded, which it
'   would also do if the debt had simply been forgotten.
'
' INPUTS
'   TargetHwnd
'     Window to query. An unknown handle reports False.
'
' RETURNS
'   Boolean
'     True  => a frame refresh is owed for this window.
'     False => no debt is recorded, or the window is unknown.
'
' BEHAVIOR
'   - Looks the handle up with UI_FrameStateIndexForHwnd and creates no
'     entry.
'   - Reports False when the lookup finds no entry. The lookup proves an
'     entry before it returns it, so one that fails the proof is discarded
'     and reads as unknown.
'   - Otherwise reports the RefreshPending flag of the entry.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - UI_FrameStateIndexForHwnd
'
' NOTES
'   Public only for same-project regression access. Not part of the supported
'   public API.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_TITLEBAR
'
' UPDATED
'   2026-08-19
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_InternalIsFrameRefreshPending"

    Dim Slot    As Long 'Registry index for TargetHwnd

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume no debt until an entry says otherwise
        UI_InternalIsFrameRefreshPending = False

'------------------------------------------------------------------------------
' READ ENTRY
'------------------------------------------------------------------------------
    'Look the handle up without creating an entry for it
        Slot = UI_FrameStateIndexForHwnd(TargetHwnd, False)

        If Slot < 1 Then
            GoTo SafeExit
        End If

        UI_InternalIsFrameRefreshPending = m_FrameStates(Slot).RefreshPending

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
    'A seam must never raise into the harness that called it
        UI_InternalIsFrameRefreshPending = False

End Function

Public Sub UI_InternalInjectFrameRefreshFailure( _
    ByVal FailNextRefresh As Boolean)
'
'------------------------------------------------------------------------------
'                          ARM FRAME REFRESH FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   Arms or disarms a one-shot failure of the next non-client frame refresh.
'
' WHY THIS EXISTS
'   The transactional defect this module now guards against requires a style
'   write to succeed and its SetWindowPos refresh to fail. There is no
'   supported way to make Windows fail that call on demand, so the boundary
'   itself has to provide the seam. Without it the recovery path can be
'   reasoned about but never executed, which is indistinguishable from not
'   having written it.
'
' INPUTS
'   FailNextRefresh
'     True arms the seam; False disarms it.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - The armed state is consumed by the next refresh attempt and is not
'     re-armed, so a test cannot leave the module permanently broken by
'     omitting its own cleanup.
'   - No window is touched while the seam is armed.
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
'   - M_EXCEL_UI_TEST_TITLEBAR
'
' UPDATED
'   2026-08-19
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET SEAM
'------------------------------------------------------------------------------
    'Record the armed state for the next refresh attempt to consume
        m_InjectFrameRefreshFailure = FailNextRefresh

End Sub

Public Sub UI_InternalInjectWindowStyleFault( _
    ByVal Operation As Long, _
    ByVal FaultKind As Long, _
    ByVal DllError As Long)
'
'------------------------------------------------------------------------------
'                            ARM WINDOW STYLE FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Arm a one-shot fault for the next GWL_STYLE read or write.
'
' WHY THIS EXISTS
'   GetWindowLong[Ptr] and SetWindowLong[Ptr] return zero both for a valid
'   zero and for a failure, and only the captured Err.LastDllError tells them
'   apart. Windows cannot be asked for a valid zero, a chosen error or a stale
'   last-error on demand, so without a seam none of the three branches would
'   ever execute, and a reversed test or a missing clear would ship unseen.
'
' INPUTS
'   Operation
'     0  none
'     1  the next GWL_STYLE read
'     2  the next GWL_STYLE write
'
'   FaultKind
'     0  no fault
'     1  valid zero: the captured result is replaced with zero and the
'        captured error is kept
'     2  DLL error: the captured result is replaced with zero and the
'        captured error with DllError
'     3  stale error: DllError is left in the thread last-error before the
'        clear, and the captured result is replaced with zero
'
'   DllError
'     The error kinds 2 and 3 use. Ignored by kind 1.
'
'     Values are plain Longs so this seam adds one procedure and no type. The
'     mapping is mirrored by private constants here and in the regression
'     module; neither is exported.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Records the fault for the next call of the named operation.
'   - That call consumes it whether or not it fires, so a test that forgets to
'     disarm cannot fault every later call in the session. A call of the other
'     operation leaves it armed.
'   - The real API call still runs. Only the values the capture took are
'     replaced, and only after it took them, so the capture sequence itself is
'     never altered. A faulted write has therefore really written the style.
'   - An unrecognised operation or kind behaves as no fault.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   - Public only for same-project regression access. Option Private Module
'     keeps it off the external facade, so this is project-public surface.
'   - Production code must never call it.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_TITLEBAR
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET SEAM
'------------------------------------------------------------------------------
    'Record the armed state for the next call of that operation to consume
        m_InjectWindowStyleOperation = Operation
        m_InjectWindowStyleFault = FaultKind
        m_InjectWindowStyleError = DllError

End Sub

#If VBA7 Then
Public Function UI_InternalSimulateFrameGenerationReuse( _
    ByVal TargetHwnd As LongPtr, _
    ByVal PriorOwner As Object) _
    As Boolean
#Else
Public Function UI_InternalSimulateFrameGenerationReuse( _
    ByVal TargetHwnd As Long, _
    ByVal PriorOwner As Object) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                        REBIND SLOT TO ANOTHER WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Attributes the registry slot that holds TargetHwnd to another window
'   generation, leaving its numeric hWnd and every state field unchanged.
'
' WHY THIS EXISTS
'   Windows reissues a closed window's handle to a later window, but not on
'   demand. Once it has, the registry holds a slot whose numeric hWnd equals
'   the live window's handle, whose baseline, ownership flag and refresh debt
'   were recorded for the closed window, and whose retained Window object is
'   the closed window's. This seam produces exactly that slot: the numeric
'   scan still matches, the recorded owned bits are untouched, and only the
'   retained generation token differs. A seam that also
'   changes the stored handle cannot show that generation identity, rather
'   than a plain numeric mismatch, is what rejects the slot.
'
' INPUTS
'   TargetHwnd
'     The numeric handle whose slot is rebound. The slot keeps it.
'
'   PriorOwner
'     The Excel Window object the slot retains from now on: the wrapper of a
'     window that has closed, or the Window of another live window. It is
'     retained as given and never read here, because a closed window's
'     wrapper raises when it is read.
'
' RETURNS
'   Boolean
'     True  => the slot now retains PriorOwner.
'     False => PriorOwner is Nothing, no slot holds TargetHwnd, or the
'              rebinding failed.
'
' BEHAVIOR
'   - Finds the slot by numeric handle, as the production scan does, without
'     proving or discarding it.
'   - Replaces only the retained Window. hWnd, OwnedStyleBits, HasBaseline,
'     ComponentHidden, RefreshPending and LastWrittenBits stay as they are.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - UI_FrameStateSlotForHwnd
'
' NOTES
'   - Public only for same-project regression access. Option Private Module
'     keeps it off the external facade, so this is project-public surface.
'   - Production code must never call it.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_TITLEBAR
'
' HISTORY
'   2026-11-16 - Replaced UI_InternalSimulateFrameHandleReuse, which also
'                rewrote the stored hWnd and the last-written bits (#32).
'
' UPDATED
'   2026-11-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_InternalSimulateFrameGenerationReuse"

    Dim Slot    As Long 'Registry index for TargetHwnd

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume nothing was rebound until the slot has changed
        UI_InternalSimulateFrameGenerationReuse = False

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A slot always retains an object, so an absent one is not a generation
        If PriorOwner Is Nothing Then
            GoTo SafeExit
        End If

    'Find the slot by numeric handle alone, as the production scan does
        Slot = UI_FrameStateSlotForHwnd(TargetHwnd)

        If Slot < 1 Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' REBIND GENERATION
'------------------------------------------------------------------------------
    'Change the generation the slot is attributed to, and nothing else
        Set m_FrameStateWindows(Slot) = PriorOwner

        UI_InternalSimulateFrameGenerationReuse = True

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
    'A seam must never raise into the harness that called it
        UI_InternalSimulateFrameGenerationReuse = False

End Function

#If VBA7 Then
Public Function UI_InternalTryReadFrameState( _
    ByVal TargetHwnd As LongPtr, _
    ByRef OwnedStyleBits As LongPtr, _
    ByRef HasBaseline As Boolean, _
    ByRef ComponentHidden As Boolean, _
    ByRef RefreshPending As Boolean, _
    ByRef LastWrittenBits As LongPtr) _
    As Boolean
#Else
Public Function UI_InternalTryReadFrameState( _
    ByVal TargetHwnd As Long, _
    ByRef OwnedStyleBits As Long, _
    ByRef HasBaseline As Boolean, _
    ByRef ComponentHidden As Boolean, _
    ByRef RefreshPending As Boolean, _
    ByRef LastWrittenBits As Long) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                          READ REGISTRY SLOT FIELDS
'------------------------------------------------------------------------------
' PURPOSE
'   Reports the fields of the registry slot that holds a numeric handle,
'   without proving the slot, discarding it or creating one.
'
' WHY THIS EXISTS
'   A window generation that inherits a handle must not inherit the slot's
'   baseline, ownership flag or refresh debt. The production lookup proves a
'   slot before it returns one, so it can only answer for a slot that passed.
'   A regression has to ask the opposite question, whether a slot that should
'   have failed is still there, and this read answers it field by field so a
'   failure names each piece of state that crossed.
'
' INPUTS
'   TargetHwnd
'     The numeric handle to look up.
'
'   OwnedStyleBits, HasBaseline, ComponentHidden, RefreshPending,
'   LastWrittenBits
'     ByRef. Receive the slot's fields; zero and False when no slot holds
'     TargetHwnd.
'
' RETURNS
'   Boolean
'     True  => a slot holds TargetHwnd and its fields were copied.
'     False => no slot holds TargetHwnd, or the read failed.
'
' BEHAVIOR
'   - Scans by numeric handle alone and never reads the retained Window.
'   - Never mutates the registry.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - UI_FrameStateSlotForHwnd
'
' NOTES
'   - Public only for same-project regression access. Option Private Module
'     keeps it off the external facade, so this is project-public surface.
'   - Production code must never call it.
'
' CALLED FROM
'   - M_EXCEL_UI_TEST_TITLEBAR
'
' HISTORY
'   2026-11-16 (#32)
'
' UPDATED
'   2026-11-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_InternalTryReadFrameState"

    Dim Slot    As Long 'Registry index for TargetHwnd

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Report an empty slot until one is found
        UI_InternalTryReadFrameState = False
        OwnedStyleBits = 0
        HasBaseline = False
        ComponentHidden = False
        RefreshPending = False
        LastWrittenBits = 0

'------------------------------------------------------------------------------
' FIND SLOT
'------------------------------------------------------------------------------
    'Find the slot by numeric handle alone, as the production scan does
        Slot = UI_FrameStateSlotForHwnd(TargetHwnd)

        If Slot < 1 Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' COPY FIELDS
'------------------------------------------------------------------------------
    'Copy every field a later generation must not inherit
        OwnedStyleBits = m_FrameStates(Slot).OwnedStyleBits
        HasBaseline = m_FrameStates(Slot).HasBaseline
        ComponentHidden = m_FrameStates(Slot).ComponentHidden
        RefreshPending = m_FrameStates(Slot).RefreshPending
        LastWrittenBits = m_FrameStates(Slot).LastWrittenBits

        UI_InternalTryReadFrameState = True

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
    'A seam must never raise into the harness that called it
        UI_InternalTryReadFrameState = False

End Function

#If VBA7 Then
Public Function UI_InternalMergeTitleBarStyleBits( _
    ByVal CurrentStyle As LongPtr, _
    ByVal OwnedStyleBits As LongPtr) _
    As LongPtr
#Else
Public Function UI_InternalMergeTitleBarStyleBits( _
    ByVal CurrentStyle As Long, _
    ByVal OwnedStyleBits As Long) _
    As Long
#End If
'
'------------------------------------------------------------------------------
'                            MERGE OWNED STYLE BITS
'------------------------------------------------------------------------------
' PURPOSE
'   Merges the title-bar style bits owned by this module into a current
'   GWL_STYLE value without altering any unrelated style bit.
'
' WHY THIS EXISTS
'   The merge policy is the whole correctness argument for title-bar control, so
'   it is deliberately isolated from the WinAPI write. As pure arithmetic it can
'   be validated deterministically by the regression harness, with no window, no
'   host and no dependence on Windows normalizing particular bits on Excel's
'   top-level window.
'
' INPUTS
'   CurrentStyle
'     Live GWL_STYLE value whose unrelated bits must be preserved exactly.
'
'   OwnedStyleBits
'     Desired values for TITLEBAR_OWNED_STYLE_MASK. Bits outside that mask are
'     ignored defensively, so a caller cannot widen this module's ownership by
'     passing a richer value.
'
' RETURNS
'   CurrentStyle with only TITLEBAR_OWNED_STYLE_MASK replaced.
'
' BEHAVIOR
'   - Clears only TITLEBAR_OWNED_STYLE_MASK from CurrentStyle.
'   - Applies only TITLEBAR_OWNED_STYLE_MASK from OwnedStyleBits.
'   - Preserves every unrelated bit exactly.
'
' ERROR POLICY
'   - Does not raise. The operation is pure arithmetic on two style values.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   - Public only for same-project regression access. Option Private Module
'     keeps it out of the cross-project automation namespace.
'   - Passing zero owned bits is the hide case; passing captured bits is the
'     show case. The helper itself has no notion of show or hide.
'
' CALLED FROM
'   - UI_TrySetTitleBarVisibleForHwndWorker
'   - M_EXCEL_UI_TEST_TITLEBAR
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' MERGE OWNED BITS
'------------------------------------------------------------------------------
    'Keep every unrelated bit, then overlay only the owned bits requested
        UI_InternalMergeTitleBarStyleBits = _
            (CurrentStyle And Not TITLEBAR_OWNED_STYLE_MASK) Or _
            (OwnedStyleBits And TITLEBAR_OWNED_STYLE_MASK)

End Function

#If VBA7 Then
Private Function UI_TrySetTitleBarVisibleForHwndWorker( _
    ByVal TargetHwnd As LongPtr, _
    ByVal IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Private Function UI_TrySetTitleBarVisibleForHwndWorker( _
    ByVal TargetHwnd As Long, _
    ByVal IsVisible As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                          APPLY TITLE BAR VISIBILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Shows or hides the title bar of one explicitly supplied top-level window.
'
' WHY THIS EXISTS
'   Restoring an entire previously captured GWL_STYLE value would overwrite
'   unrelated style changes made later by Excel, another add-in or caller code.
'   This routine therefore reads the live style on every call and rewrites only
'   the five bits this module claims, for the one window it was given.
'
' INPUTS
'   TargetHwnd
'     Top-level window to update.
'
'   IsVisible
'     Requested title-bar visibility.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the owned bits and the frame are in the requested state.
'     False => the read, the write or the frame refresh failed.
'
' BEHAVIOR
'   - Rejects a handle that no longer refers to a window.
'   - Resolves the registry entry for the window, creating it on first contact.
'   - Settles any outstanding frame refresh BEFORE evaluating the no-op case.
'   - Refreshes the baseline from the live style while this component does not
'     own a hidden state for the window.
'   - Hiding supplies zero owned bits; showing supplies the stored baseline.
'   - A show uses the stored baseline only when one was captured and it
'     carries the complete WS_CAPTION mask. A missing baseline, an all-zero
'     one, a non-zero one without a caption and one with only WS_BORDER or only
'     WS_DLGFRAME all fall back to the full owned frame, merged into the live
'     style so every unrelated bit is preserved.
'   - Short-circuits when no owned bit would change and nothing is owed.
'   - Confirms every show, including the short circuit, from a live style
'     readback that carries the complete WS_CAPTION mask. A show whose
'     readback lacks it returns False with a TitleBar diagnostic, whatever the
'     merge computed.
'   - Records the owned bits left behind wherever it adopts ownership, whether
'     it wrote them or found them already in place, so a later call can check
'     that the frame still carries the state this component left.
'   - Records a refresh debt when the style write succeeds and the repaint
'     does not.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on the first failing step.
'
' DEPENDENCIES
'   - UI_InternalIsTitleBarFrameAlive
'   - UI_FrameStateIndexForHwnd
'   - UI_TryGetWindowStyle
'   - UI_InternalMergeTitleBarStyleBits
'   - UI_TrySetWindowStyle
'   - UI_TryRefreshWindowFrame
'   - UI_TitleBarBuildRuntimeErrorText
'
' NOTES
'   Registry state lives only in module memory. A VBA project reset discards it
'   while the window styles themselves survive in the running Excel process, so
'   the two can disagree after a reset. The visible-baseline fallback below is
'   what keeps a show a real recovery path in that situation.
'
' CALLED FROM
'   - UI_TrySetTitleBarVisibleForHwndIfNeeded
'
' HISTORY
'   2026-11-18 - The fallback condition and both readbacks test the complete
'                WS_CAPTION mask instead of any caption bit (#6).
'   2026-08-21 - Recorded the owned bits behind every adoption of ownership.
'   2026-08-19
'
' UPDATED
'   2026-11-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TrySetTitleBarVisibleForHwndWorker"

#If VBA7 Then
    Dim CurrentStyle    As LongPtr  'Live GWL_STYLE value
    Dim NewStyle        As LongPtr  'Merged GWL_STYLE value to write
    Dim RestoreBits     As LongPtr  'Owned bits a show will re-apply
    Dim VerifiedStyle   As LongPtr  'Post-operation visibility readback
#Else
    Dim CurrentStyle    As Long 'Live GWL_STYLE value
    Dim NewStyle        As Long 'Merged GWL_STYLE value to write
    Dim RestoreBits     As Long 'Owned bits a show will re-apply
    Dim VerifiedStyle   As Long 'Post-operation visibility readback
#End If

    Dim Slot    As Long 'Registry index for TargetHwnd

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until every step has completed
        UI_TrySetTitleBarVisibleForHwndWorker = False

    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Refuse to write into a handle that no longer names a window. Reporting the
    'miss is the whole point: silently writing through whatever handle is to
    'hand is the failure mode this module was reworked to remove.
        If Not UI_InternalIsTitleBarFrameAlive(TargetHwnd) Then
            FailMsg = "target window is not available; hWnd=" & CStr(TargetHwnd)
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RESOLVE REGISTRY ENTRY
'------------------------------------------------------------------------------
    'Obtain the per-window entry, creating it on first contact with this frame
        Slot = UI_FrameStateIndexForHwnd(TargetHwnd, True)

        If Slot < 1 Then
            FailMsg = "unable to allocate title-bar frame state"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' READ CURRENT STYLE
'------------------------------------------------------------------------------
    'Read the live style; unrelated bits will be preserved from this value
        If Not UI_TryGetWindowStyle(TargetHwnd, CurrentStyle, FailMsg) Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' SETTLE OUTSTANDING FRAME REFRESH
'------------------------------------------------------------------------------
    'A previous call wrote the style but could not repaint the frame. Pay that
    'debt before the no-op test below: the style already matches the request, so
    'the short circuit would otherwise report success over a frame Windows has
    'never re-measured.
        If m_FrameStates(Slot).RefreshPending Then

            If Not UI_TryRefreshWindowFrame(TargetHwnd, FailMsg) Then
                GoTo SafeExit
            End If

            m_FrameStates(Slot).RefreshPending = False
        End If

'------------------------------------------------------------------------------
' REFRESH BASELINE
'------------------------------------------------------------------------------
    'While this component does not own a hidden state, the live owned bits are
    'the truth: adopt them, so a legitimate frame change made by Excel or
    'another add-in survives the next hide and show. Once the component has
    'hidden the frame the live bits are its own zeros, and the stored baseline
    'is the only surviving record of what a show must restore.
        If Not m_FrameStates(Slot).ComponentHidden Then

            m_FrameStates(Slot).OwnedStyleBits = _
                CurrentStyle And TITLEBAR_OWNED_STYLE_MASK

            m_FrameStates(Slot).HasBaseline = True
        End If

    'Take the baseline a show would re-apply
        RestoreBits = m_FrameStates(Slot).OwnedStyleBits

'------------------------------------------------------------------------------
' COMPUTE NEW STYLE
'------------------------------------------------------------------------------
    'Showing restores the captured owned bits; hiding supplies none. Either way
    'the helper preserves every unrelated bit from CurrentStyle.
        If IsVisible Then

        'A show must never re-apply a baseline that is not a visible frame.
        'That happens when the first title-bar call after a VBA project
        'reset is a show while the frame is already hidden: the capture
        'above then records zero owned bits, the merge becomes a no-op,
        'and the short circuit below would report success while the title
        'bar stays hidden. A non-zero baseline without the caption, and
        'one with only WS_BORDER or only WS_DLGFRAME, fail the same way.
        'WS_CAPTION is a composite, so the baseline is usable only when
        'the complete mask is present. Falling back to the full owned
        'frame keeps UI_ShowExcelUI a real recovery path.
            If Not m_FrameStates(Slot).HasBaseline _
               Or (RestoreBits And WS_CAPTION) <> WS_CAPTION Then
                RestoreBits = TITLEBAR_DEFAULT_STYLE_BITS
            End If

            NewStyle = UI_InternalMergeTitleBarStyleBits( _
                CurrentStyle:=CurrentStyle, _
                OwnedStyleBits:=RestoreBits)
        Else
            NewStyle = UI_InternalMergeTitleBarStyleBits( _
                CurrentStyle:=CurrentStyle, _
                OwnedStyleBits:=0)
        End If

'------------------------------------------------------------------------------
' SHORT-CIRCUIT
'------------------------------------------------------------------------------
    'Skip the write and the frame refresh when no owned bit would change. Any
    'refresh debt was already settled above, so this really is a no-op.
        If NewStyle = CurrentStyle Then

        'Nothing is written here, but the component still adopts the state
        'as its own. Record the owned bits the entry now claims, so a later
        'call can check that the frame still carries the state this
        'component left.
            m_FrameStates(Slot).LastWrittenBits = _
                NewStyle And TITLEBAR_OWNED_STYLE_MASK

            m_FrameStates(Slot).ComponentHidden = Not IsVisible

        'A style-equality no-op is not proof that a show achieved a visible
        'caption. Read the live frame again and require the complete
        'WS_CAPTION mask before reporting success.
            If IsVisible Then
                If Not UI_TryGetWindowStyle( _
                    TargetHwnd, VerifiedStyle, FailMsg) Then

                    GoTo SafeExit
                End If

                If (VerifiedStyle And WS_CAPTION) <> WS_CAPTION Then
                    FailMsg = _
                        "title-bar show completed without a visible caption"
                    GoTo SafeExit
                End If
            End If

            UI_TrySetTitleBarVisibleForHwndWorker = True
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' WRITE STYLE
'------------------------------------------------------------------------------
    'Write the merged style
        If Not UI_TrySetWindowStyle(TargetHwnd, NewStyle, FailMsg) Then
            GoTo SafeExit
        End If

    'The style is committed, so this component now owns the resulting state
    'whether or not the repaint below succeeds. Recording what was written is
    'what lets a later call prove the entry still describes this window.
        m_FrameStates(Slot).LastWrittenBits = _
            NewStyle And TITLEBAR_OWNED_STYLE_MASK

        m_FrameStates(Slot).ComponentHidden = Not IsVisible

'------------------------------------------------------------------------------
' REFRESH FRAME
'------------------------------------------------------------------------------
    'Recalculate and repaint the non-client frame. A failure here leaves the
    'window in a state Windows has not re-measured, so record the debt before
    'reporting it: the next call must retry the repaint rather than conclude
    'from the matching style bits that there is nothing left to do.
        If Not UI_TryRefreshWindowFrame(TargetHwnd, FailMsg) Then
            m_FrameStates(Slot).RefreshPending = True
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' VERIFY SHOW RESULT
'------------------------------------------------------------------------------
    'A successful API write and repaint still do not prove the requested state.
    'Confirm the complete WS_CAPTION mask from the live frame before
    'publishing success.
        If IsVisible Then
            If Not UI_TryGetWindowStyle( _
                TargetHwnd, VerifiedStyle, FailMsg) Then

                GoTo SafeExit
            End If

            If (VerifiedStyle And WS_CAPTION) <> WS_CAPTION Then
                FailMsg = "title-bar show did not produce a visible caption"
                GoTo SafeExit
            End If
        End If

    'Report success
        UI_TrySetTitleBarVisibleForHwndWorker = True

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
        FailMsg = UI_TitleBarBuildRuntimeErrorText
        Resume SafeExit

End Function

#If VBA7 Then
Private Function UI_TryResolveWindowForHwnd( _
    ByVal TargetHwnd As LongPtr, _
    ByRef WindowOut As Object) _
    As Boolean
#Else
Private Function UI_TryResolveWindowForHwnd( _
    ByVal TargetHwnd As Long, _
    ByRef WindowOut As Object) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                          RESOLVE WINDOW FOR HANDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Resolves the live Excel Window that currently owns TargetHwnd.
'
' ERROR POLICY
'   Fails closed. A handle without a provable Excel Window is never given a
'   persistent frame-state slot.
'
' DEPENDENCIES
'   None.
'
' CALLED FROM
'   - UI_FrameStateIndexForHwnd
'
' UPDATED
'   2026-09-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TryResolveWindowForHwnd"

    Dim Candidate   As Object   'Window under test

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume no window until one reports the handle
        Set WindowOut = Nothing

'------------------------------------------------------------------------------
' SCAN OPEN WINDOWS
'------------------------------------------------------------------------------
    'Return the first open Window whose handle matches
        For Each Candidate In Application.Windows
            If Candidate.hWnd = TargetHwnd Then
                Set WindowOut = Candidate
                UI_TryResolveWindowForHwnd = True
                Exit Function
            End If
        Next Candidate

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error-handler block
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report no window when the scan cannot complete
        Set WindowOut = Nothing
        UI_TryResolveWindowForHwnd = False

End Function

#If VBA7 Then
Private Function UI_FrameStateIndexForHwnd( _
    ByVal TargetHwnd As LongPtr, _
    ByVal CreateIfMissing As Boolean) _
    As Long
#Else
Private Function UI_FrameStateIndexForHwnd( _
    ByVal TargetHwnd As Long, _
    ByVal CreateIfMissing As Boolean) _
    As Long
#End If
'
'------------------------------------------------------------------------------
'                       FIND OR CREATE FRAME STATE ENTRY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the registry index holding the frame state for one window,
'   optionally creating the entry.
'
' WHY THIS EXISTS
'   Frame state used to be a single handle-and-value pair for the whole
'   process. Under the Single Document Interface that meant operating on a
'   second workbook window destroyed the baseline captured for the first, and
'   a show could then restore the wrong frame or none at all. Keying the state
'   by handle is what makes per-window ownership possible.
'
'   A linear scan is deliberate. An Excel session holds a handful of workbook
'   windows, so the cost is trivial and a Collection or Dictionary would add a
'   dependency and a string-keying step for no measurable gain.
'
' INPUTS
'   TargetHwnd
'     Window to look up.
'
'   CreateIfMissing
'     True to append an entry when the handle is unknown; False to report the
'     miss without creating one. Neither setting preserves an entry that has
'     been disproved: evidence about another window is dropped on sight.
'
' RETURNS
'   Long
'     1-based registry index, or -1 when the handle is zero, when no Excel
'     Window in Application.Windows reports the handle, when the handle is
'     unknown and was not created, or when allocation failed.
'
' BEHAVIOR
'   - Returns -1 without touching the registry for a zero handle, and for a
'     handle that no Excel Window reports.
'   - Scans the live entries for a matching handle.
'   - Discards a matched entry that can no longer be proved to describe the
'     window its handle names, and reports the handle as unknown instead.
'   - Reclaims entries whose window no longer exists before extending the
'     registry, so a long session cannot accumulate dead slots.
'   - Initializes a new entry with no baseline, no ownership and no debt, and
'     retains the Excel Window that owns the handle.
'
' ERROR POLICY
'   - Does not raise. Any unexpected error is reported as -1.
'
' DEPENDENCIES
'   - UI_CompactFrameStates
'   - UI_DiscardFrameStateEntry
'   - UI_FrameStateEntryHolds
'   - UI_FrameStateSlotForHwnd
'   - UI_TryResolveWindowForHwnd
'
' NOTES
'   - UI_TrySetTitleBarVisibleForHwndWorker reports every -1 as "unable to
'     allocate title-bar frame state", so its message does not distinguish a
'     handle no Excel Window reports from an allocation failure (#114).
'
' CALLED FROM
'   - UI_TrySetTitleBarVisibleForHwndWorker
'   - UI_InternalIsFrameRefreshPending
'
' HISTORY
'   2026-09-03 - Returns -1 when no Excel Window reports the handle, and
'                retains that Window with each new entry.
'   2026-08-21
'
' UPDATED
'   2026-09-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_FrameStateIndexForHwnd"

    Dim Slot            As Long     'Entry already held, if any
    Dim Capacity        As Long     'Slots currently allocated
    Dim TargetWindow    As Object   'Excel Window owning TargetHwnd

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume the handle is unknown until the scan or the append says otherwise
        UI_FrameStateIndexForHwnd = -1

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A zero handle never names a window and must never be given an entry
        If TargetHwnd = 0 Then
            GoTo SafeExit
        End If

    'A numeric handle alone has no generation identity. Resolve the owning
    'Excel Window now and retain that object with any new slot.
        If Not UI_TryResolveWindowForHwnd(TargetHwnd, TargetWindow) Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RESOLVE EXISTING ENTRY
'------------------------------------------------------------------------------
    'Find the entry holding this handle, if the registry has one
        Slot = UI_FrameStateSlotForHwnd(TargetHwnd)

        If Slot >= 1 Then

        'Hand it back only while it can still be proved to describe the
        'window the handle names now
            If UI_FrameStateEntryHolds(Slot) Then
                UI_FrameStateIndexForHwnd = Slot
                GoTo SafeExit
            End If

        'It cannot. Either Windows has issued this handle to a different
        'window or the frame has moved out from under the claim; in both
        'cases the entry is evidence about a window that is not this one,
        'so it is dropped rather than applied to whatever answers now.
            UI_DiscardFrameStateEntry Slot
        End If

'------------------------------------------------------------------------------
' STOP WHEN NOT CREATING
'------------------------------------------------------------------------------
    'A pure lookup reports the miss and leaves the registry untouched
        If Not CreateIfMissing Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RECLAIM DEAD ENTRIES
'------------------------------------------------------------------------------
    'Drop entries whose window has closed before growing the registry
        UI_CompactFrameStates

'------------------------------------------------------------------------------
' ENSURE CAPACITY
'------------------------------------------------------------------------------
    'Allocate on first use, then grow in fixed steps as windows are added
        If m_FrameStateCount = 0 Then
            ReDim m_FrameStates(1 To FRAME_STATE_GROWTH_SLOTS)
            ReDim m_FrameStateWindows(1 To FRAME_STATE_GROWTH_SLOTS)
        Else
            Capacity = UBound(m_FrameStates)

            If m_FrameStateCount >= Capacity Then
                ReDim Preserve m_FrameStates( _
                    1 To Capacity + FRAME_STATE_GROWTH_SLOTS)
                ReDim Preserve m_FrameStateWindows( _
                    1 To Capacity + FRAME_STATE_GROWTH_SLOTS)
            End If
        End If

'------------------------------------------------------------------------------
' APPEND ENTRY
'------------------------------------------------------------------------------
    'Initialize the new entry explicitly rather than relying on array defaults
        m_FrameStateCount = m_FrameStateCount + 1

        m_FrameStates(m_FrameStateCount).hWnd = TargetHwnd
        m_FrameStates(m_FrameStateCount).OwnedStyleBits = 0
        m_FrameStates(m_FrameStateCount).HasBaseline = False
        m_FrameStates(m_FrameStateCount).ComponentHidden = False
        m_FrameStates(m_FrameStateCount).RefreshPending = False
        m_FrameStates(m_FrameStateCount).LastWrittenBits = 0
        Set m_FrameStateWindows(m_FrameStateCount) = TargetWindow

        UI_FrameStateIndexForHwnd = m_FrameStateCount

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
    'A registry that cannot be extended must report the miss, not a bad index
        UI_FrameStateIndexForHwnd = -1

End Function

#If VBA7 Then
Private Function UI_FrameStateSlotForHwnd( _
    ByVal TargetHwnd As LongPtr) _
    As Long
#Else
Private Function UI_FrameStateSlotForHwnd( _
    ByVal TargetHwnd As Long) _
    As Long
#End If
'
'------------------------------------------------------------------------------
'                         FIND REGISTRY SLOT BY HANDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the registry index whose stored handle matches, saying nothing
'   about whether the entry still describes the window that handle names now.
'
' WHY THIS EXISTS
'   Finding an entry and trusting it are two decisions, and running them
'   together is what let a reissued handle inherit the state of the window
'   that used to hold it. Keeping the scan a pure read leaves the judgement
'   with the caller that can act on it, and keeps this loop worth reading.
'
' INPUTS
'   TargetHwnd
'     Window to look up. Never zero; the caller rejects that first.
'
' RETURNS
'   Long
'     1-based registry index, or -1 when no entry holds this handle.
'
' BEHAVIOR
'   - Linear scan over the live entries, first match wins.
'   - Never mutates the registry.
'
' ERROR POLICY
'   - Does not raise. Any unexpected error is reported as -1.
'
' DEPENDENCIES
'   None.
'
' CALLED FROM
'   - UI_FrameStateIndexForHwnd
'   - UI_InternalSimulateFrameGenerationReuse
'   - UI_InternalTryReadFrameState
'
' HISTORY
'   2026-11-16 - Called by the two registry seams (#32).
'   2026-09-03
'   2026-08-21
'
' UPDATED
'   2026-11-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_FrameStateSlotForHwnd"

    Dim ScanIdx As Long 'Cursor over the live entries

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume the handle is unknown until the scan says otherwise
        UI_FrameStateSlotForHwnd = -1

'------------------------------------------------------------------------------
' SCAN EXISTING ENTRIES
'------------------------------------------------------------------------------
    'Return the first entry whose stored handle matches
        For ScanIdx = 1 To m_FrameStateCount

            If m_FrameStates(ScanIdx).hWnd = TargetHwnd Then
                UI_FrameStateSlotForHwnd = ScanIdx
                GoTo SafeExit
            End If

        Next ScanIdx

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
    'A scan that cannot complete must report a miss, not a doubtful index
        UI_FrameStateSlotForHwnd = -1

End Function

Private Function UI_FrameStateEntryHolds( _
    ByVal Slot As Long) _
    As Boolean
'
'------------------------------------------------------------------------------
'                           PROVE FRAME STATE ENTRY
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a registry entry can still be proved to describe the
'   window its stored handle names.
'
' WHY THIS EXISTS
'   Windows reissues a window handle once the window that held it has closed,
'   and IsWindow answers for whichever window holds the handle now. A handle
'   match is therefore not evidence of identity, and acting on one was enough
'   to restore a closed window's captured frame onto an unrelated window that
'   happened to inherit its handle.
'
'   The retained Excel Window object is the generation token. It must still
'   report the stored hWnd. Owned bits are checked separately as state
'   consistency when the component claims a hidden frame or refresh debt.
'
' INPUTS
'   Slot
'     1-based registry index. Anything outside the live range fails the check.
'
' RETURNS
'   Boolean
'     True  => the entry may be reused for this window.
'     False => the entry cannot be shown to belong here and must be dropped.
'
' BEHAVIOR
'   - Fails an entry whose retained Window is absent, closed or reports another
'     hWnd.
'   - Passes an entry that neither hid the frame nor owes a repaint.
'   - Otherwise compares the live owned bits with LastWrittenBits.
'   - Fails when the style cannot be read, since nothing is then proved.
'
' ERROR POLICY
'   - Does not raise. Any unexpected error fails the check, which discards an
'     entry rather than trusting one, and is the safe direction to fail in.
'
' DEPENDENCIES
'   - UI_InternalIsTitleBarFrameAlive
'   - UI_TryGetWindowStyle
'
' NOTES
'   - A frame change made by Excel or another add-in while this component
'     holds the frame hidden also fails the check. Discarding the entry is
'     correct in that case too: the live bits are then the only description of
'     the window this component can defend, and adopting them is the same
'     self-healing rule that applies while it owns nothing.
'
' CALLED FROM
'   - UI_FrameStateIndexForHwnd
'   - UI_CompactFrameStates
'
' HISTORY
'   2026-09-03 - Required retained Window/hWnd generation identity; also
'                applied by UI_CompactFrameStates.
'   2026-08-21
'
' UPDATED
'   2026-09-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_FrameStateEntryHolds"

#If VBA7 Then
    Dim CurrentStyle    As LongPtr  'Live GWL_STYLE value
    Dim RetainedHwnd    As LongPtr  'Handle read from retained Window
#Else
    Dim CurrentStyle    As Long 'Live GWL_STYLE value
    Dim RetainedHwnd    As Long 'Handle read from retained Window
#End If

    Dim ProbeMsg    As String   'Style-read diagnostic, unused

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume the entry cannot be proved until a check says it can
        UI_FrameStateEntryHolds = False

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A slot outside the live range names no entry at all
        If Slot < 1 Or Slot > m_FrameStateCount Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' PROVE RETAINED WINDOW GENERATION
'------------------------------------------------------------------------------
    'The retained COM object is the generation token. A closed object raises or
    'returns a different handle; either result discards the slot before any
    'baseline, ownership flag or refresh debt can cross generations.
        If m_FrameStateWindows(Slot) Is Nothing Then
            GoTo SafeExit
        End If

        RetainedHwnd = m_FrameStateWindows(Slot).hWnd

        If RetainedHwnd <> m_FrameStates(Slot).hWnd Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' PROBE WINDOW LIVENESS
'------------------------------------------------------------------------------
    'An entry whose window has closed describes nothing, whoever holds the
    'handle next
        If Not UI_InternalIsTitleBarFrameAlive(m_FrameStates(Slot).hWnd) Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' ACCEPT AN ENTRY THAT CLAIMS NOTHING
'------------------------------------------------------------------------------
    'While the entry neither owns a hidden frame nor owes a repaint it asserts
    'nothing about this window. Its baseline is recaptured from the live bits
    'before it is used, so a reissued handle inherits no stale value from it.
        If Not m_FrameStates(Slot).ComponentHidden Then

            If Not m_FrameStates(Slot).RefreshPending Then
                UI_FrameStateEntryHolds = True
                GoTo SafeExit
            End If

        End If

'------------------------------------------------------------------------------
' PROVE THE CLAIM
'------------------------------------------------------------------------------
    'A style that cannot be read confirms nothing
        If Not UI_TryGetWindowStyle( _
            m_FrameStates(Slot).hWnd, CurrentStyle, ProbeMsg) Then

            GoTo SafeExit
        End If

    'The claim holds only while the window still carries the owned bits this
    'component last wrote to it
        If (CurrentStyle And TITLEBAR_OWNED_STYLE_MASK) = _
            m_FrameStates(Slot).LastWrittenBits Then

            UI_FrameStateEntryHolds = True
        End If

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
    'Fail closed: an unproved entry is discarded, never applied
        UI_FrameStateEntryHolds = False

End Function

Private Sub UI_DiscardFrameStateEntry( _
    ByVal Slot As Long)
'
'------------------------------------------------------------------------------
'                          DISCARD FRAME STATE ENTRY
'------------------------------------------------------------------------------
' PURPOSE
'   Removes one registry entry and closes the gap it leaves behind.
'
' WHY THIS EXISTS
'   Compaction runs only when a new entry is about to be appended, so it
'   cannot be relied on to remove a disproved entry in time. An entry
'   disproved by UI_FrameStateEntryHolds has to go immediately: leaving it in
'   place would let the very next call match it again.
'
' INPUTS
'   Slot
'     1-based registry index to remove. Anything outside the live range is
'     ignored rather than treated as an error.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Moves every later entry down one slot, preserving order.
'   - Reduces the live count; allocated capacity is deliberately kept.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   Only the trailing retained Window is released explicitly. The Type
'   element above the live count keeps its old values, and
'   UI_FrameStateIndexForHwnd overwrites every field of it when it reuses
'   the slot.
'
' CALLED FROM
'   - UI_FrameStateIndexForHwnd
'
' HISTORY
'   2026-09-03
'   2026-08-21
'
' UPDATED
'   2026-09-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_DiscardFrameStateEntry"

    Dim MoveIdx As Long 'Cursor over the entries above

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A slot outside the live range names no entry to remove
        If Slot < 1 Or Slot > m_FrameStateCount Then
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' CLOSE THE GAP
'------------------------------------------------------------------------------
    'Move every entry above the removed one down a slot
        For MoveIdx = Slot To m_FrameStateCount - 1
            m_FrameStates(MoveIdx) = m_FrameStates(MoveIdx + 1)
            Set m_FrameStateWindows(MoveIdx) = _
                m_FrameStateWindows(MoveIdx + 1)
        Next MoveIdx

    'Release the trailing retained object before reducing the live count
        Set m_FrameStateWindows(m_FrameStateCount) = Nothing

    'Adopt the reduced count; capacity above it is left allocated for reuse
        m_FrameStateCount = m_FrameStateCount - 1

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
    'Leave the registry exactly as it was rather than truncating it on error
        Resume SafeExit

End Sub

Private Sub UI_CompactFrameStates()

'
'------------------------------------------------------------------------------
'                         COMPACT FRAME STATE REGISTRY
'------------------------------------------------------------------------------
' PURPOSE
'   Removes registry entries that fail the ownership test in
'   UI_FrameStateEntryHolds, which includes every entry whose window no longer
'   exists.
'
' WHY THIS EXISTS
'   Keying state by handle trades one stale singleton for a collection that
'   would otherwise grow for the life of the Excel session, one entry per
'   workbook window ever touched. Reclaiming closed windows at the moment the
'   registry would have to grow bounds it by the number of windows actually
'   open rather than by the number ever opened.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Keeps only entries that pass UI_FrameStateEntryHolds: the retained
'     Window still reports the stored handle, the handle names a live window,
'     and an entry that claims the frame still finds its LastWrittenBits.
'   - Compacts survivors toward the front of the array, preserving order.
'   - Reduces the live count; the allocated capacity is deliberately kept, so
'     a session that repeatedly opens and closes windows does not reallocate.
'   - Discards any refresh debt held by a removed entry, which is correct:
'     its window has closed or can no longer be shown to be the same window.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   - UI_FrameStateEntryHolds
'
' NOTES
'   - UI_FrameStateIndexForHwnd calls it only when a new entry is about to
'     be appended, that is when CreateIfMissing is True and no entry holds
'     the handle.
'   - An entry is tested before any survivor is moved onto or past its slot,
'     so every test reads the entry in its original position.
'
' CALLED FROM
'   - UI_FrameStateIndexForHwnd
'
' HISTORY
'   2026-09-03 - Applies the full ownership test in UI_FrameStateEntryHolds
'                instead of a liveness probe.
'   2026-08-19
'
' UPDATED
'   2026-09-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_CompactFrameStates"

    Dim ReadIdx     As Long 'Cursor over existing entries
    Dim KeepCount   As Long 'Entries retained so far

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Nothing to compact before the registry has been allocated
        If m_FrameStateCount = 0 Then
            GoTo SafeExit
        End If

        KeepCount = 0

'------------------------------------------------------------------------------
' COMPACT SURVIVORS
'------------------------------------------------------------------------------
    'Copy every entry that still passes the ownership test toward the front
        For ReadIdx = 1 To m_FrameStateCount

            If UI_FrameStateEntryHolds(ReadIdx) Then

                KeepCount = KeepCount + 1

                If KeepCount <> ReadIdx Then
                    m_FrameStates(KeepCount) = m_FrameStates(ReadIdx)
                    Set m_FrameStateWindows(KeepCount) = _
                        m_FrameStateWindows(ReadIdx)
                End If

            End If

        Next ReadIdx

    'Release retained objects outside the compacted live range
        For ReadIdx = KeepCount + 1 To m_FrameStateCount
            Set m_FrameStateWindows(ReadIdx) = Nothing
        Next ReadIdx

    'Adopt the retained count; capacity above it is left allocated for reuse
        m_FrameStateCount = KeepCount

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
    'Leave the registry exactly as it was rather than truncating it on error
        Resume SafeExit

End Sub

#If VBA7 Then
Private Function UI_TryGetWindowStyle( _
    ByVal hWnd As LongPtr, _
    ByRef StyleOut As LongPtr, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Private Function UI_TryGetWindowStyle( _
    ByVal hWnd As Long, _
    ByRef StyleOut As Long, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                              READ WINDOW STYLE
'------------------------------------------------------------------------------
' PURPOSE
'   Reads GWL_STYLE using the API matching the host bitness.
'
' WHY THIS EXISTS
'   Keeping the bitness branch in one place means the callers work with a single
'   Boolean contract and never repeat the conditional compilation.
'
' INPUTS
'   hWnd
'     Target window handle.
'
'   StyleOut
'     ByRef. Receives the style value. Zero when the read fails.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the style was read.
'     False => the handle was invalid or the API reported a failure.
'
' BEHAVIOR
'   - Rejects a zero handle explicitly.
'   - Clears the thread last-error immediately before the call, copies the
'     result and Err.LastDllError to locals immediately after it, and runs
'     nothing in between.
'   - A zero result with a captured error of zero is a valid style.
'   - A zero result with a non-zero captured error is a failure.
'   - StyleOut receives the value only once it is known to be valid.
'
' ERROR POLICY
'   - Does not raise.
'   - Reports a native failure as the exported API name, the operation, the
'     captured Err.LastDllError and the target hWnd.
'
' DEPENDENCIES
'   - UI_TakeWindowStyleFault
'   - UI_TitleBarBuildApiFailureText
'   - UI_TitleBarBuildRuntimeErrorText
'
' NOTES
'   - UI_TakeWindowStyleFault consumes any armed read fault before the
'     capture sequence, so the seam never runs between the call and its
'     capture. An armed fault then replaces only values the capture already
'     took.
'   - The failure text quotes API_GET_WINDOW_STYLE, the exported name of the
'     function this compilation calls.
'
' CALLED FROM
'   - UI_TryGetTitleBarVisibleForHwnd
'   - UI_TrySetTitleBarVisibleForHwndWorker
'   - UI_FrameStateEntryHolds
'
' HISTORY
'   2026-11-06 - Captured Err.LastDllError immediately after the call in
'                place of GetLastError, and named the API, operation, error
'                and hWnd in the failure text (#27).
'   2026-08-21 - Recorded the two callers the list had never named.
'   2026-08-18
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TryGetWindowStyle"

#If VBA7 Then
    Dim ApiResult   As LongPtr  'Value the read API returned
#Else
    Dim ApiResult   As Long 'Value the read API returned
#End If

    Dim DllError    As Long 'Err.LastDllError after the read
    Dim Fault       As Long 'Armed regression fault, if any
    Dim FaultError  As Long 'Error the armed fault supplies

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the style has been read
        UI_TryGetWindowStyle = False

    'Initialize the output and the failure message buffer
        StyleOut = 0
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate the window handle
        If hWnd = 0 Then
            FailMsg = "invalid window handle"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' CONSUME REGRESSION SEAM
'------------------------------------------------------------------------------
    'Take any armed fault now, before the capture sequence, so the seam never
    'runs between the call and its capture
        Fault = UI_TakeWindowStyleFault(WINDOW_STYLE_OP_READ, FaultError)

    'A stale-error fault leaves an error behind that the clear must remove
        If Fault = WINDOW_STYLE_FAULT_STALE_ERROR Then
            SetLastError FaultError
        End If

'------------------------------------------------------------------------------
' READ STYLE
'------------------------------------------------------------------------------
    'Clear, call the API matching the host bitness and capture, with nothing
    'in between. The next Declare call or On Error would replace the error.
        SetLastError 0
#If VBA7 Then
    #If Win64 Then
        ApiResult = GetWindowLongPtr(hWnd, GWL_STYLE)
    #Else
        ApiResult = GetWindowLong(hWnd, GWL_STYLE)
    #End If
#Else
        ApiResult = GetWindowLong(hWnd, GWL_STYLE)
#End If
        DllError = Err.LastDllError

    'An armed fault replaces only what the capture already took
        If Fault <> WINDOW_STYLE_FAULT_NONE Then
            ApiResult = 0
        End If

        If Fault = WINDOW_STYLE_FAULT_DLL_ERROR Then
            DllError = FaultError
        End If

'------------------------------------------------------------------------------
' INTERPRET RESULT
'------------------------------------------------------------------------------
    'A zero style is valid unless the captured error says the call failed
        If ApiResult = 0 And DllError <> 0 Then
            FailMsg = UI_TitleBarBuildApiFailureText( _
                ApiName:=API_GET_WINDOW_STYLE, _
                Operation:="read GWL_STYLE", _
                DllError:=DllError, _
                TargetHwnd:=hWnd)

            GoTo SafeExit
        End If

    'Publish the value only once it is known to be valid
        StyleOut = ApiResult
        UI_TryGetWindowStyle = True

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
        FailMsg = UI_TitleBarBuildRuntimeErrorText

End Function

#If VBA7 Then
Private Function UI_TrySetWindowStyle( _
    ByVal hWnd As LongPtr, _
    ByVal NewStyle As LongPtr, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Private Function UI_TrySetWindowStyle( _
    ByVal hWnd As Long, _
    ByVal NewStyle As Long, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                              WRITE WINDOW STYLE
'------------------------------------------------------------------------------
' PURPOSE
'   Writes GWL_STYLE using the API matching the host bitness.
'
' WHY THIS EXISTS
'   SetWindowLong returns the PREVIOUS style, so zero is an ambiguous result:
'   it means either "the previous style was zero" or "the call failed". The
'   last-error is cleared beforehand and Err.LastDllError captured afterwards
'   so the two can be told apart.
'
' INPUTS
'   hWnd
'     Target window handle.
'
'   NewStyle
'     Merged style value to write.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the style was written.
'     False => the handle was invalid or the API reported a failure.
'
' BEHAVIOR
'   - Rejects a zero handle explicitly.
'   - Clears the thread last-error immediately before the call, copies the
'     result and Err.LastDllError to locals immediately after it, and runs
'     nothing in between.
'   - Treats a zero return as a failure only when the captured error agrees.
'
' ERROR POLICY
'   - Does not raise.
'   - Reports a native failure as the exported API name, the operation, the
'     captured Err.LastDllError and the target hWnd.
'
' DEPENDENCIES
'   - UI_TakeWindowStyleFault
'   - UI_TitleBarBuildApiFailureText
'   - UI_TitleBarBuildRuntimeErrorText
'
' NOTES
'   - UI_TakeWindowStyleFault consumes any armed write fault before the
'     capture sequence, so the seam never runs between the call and its
'     capture. An armed fault then replaces only values the capture already
'     took, and the style has really been written.
'   - The failure text quotes API_SET_WINDOW_STYLE, the exported name of the
'     function this compilation calls.
'
' CALLED FROM
'   - UI_TrySetTitleBarVisibleForHwndWorker
'
' HISTORY
'   2026-11-06 - Captured Err.LastDllError immediately after the call in
'                place of GetLastError, and named the API, operation, error
'                and hWnd in the failure text (#27).
'   2026-08-18
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TrySetWindowStyle"

#If VBA7 Then
    Dim ApiResult   As LongPtr  'Style value replaced by the write
#Else
    Dim ApiResult   As Long 'Style value replaced by the write
#End If

    Dim DllError    As Long 'Err.LastDllError after the write
    Dim Fault       As Long 'Armed regression fault, if any
    Dim FaultError  As Long 'Error the armed fault supplies

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the style has been written
        UI_TrySetWindowStyle = False

    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate the window handle
        If hWnd = 0 Then
            FailMsg = "invalid window handle"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' CONSUME REGRESSION SEAM
'------------------------------------------------------------------------------
    'Take any armed fault now, before the capture sequence, so the seam never
    'runs between the call and its capture
        Fault = UI_TakeWindowStyleFault(WINDOW_STYLE_OP_WRITE, FaultError)

    'A stale-error fault leaves an error behind that the clear must remove
        If Fault = WINDOW_STYLE_FAULT_STALE_ERROR Then
            SetLastError FaultError
        End If

'------------------------------------------------------------------------------
' WRITE STYLE
'------------------------------------------------------------------------------
    'Clear, call the API matching the host bitness and capture, with nothing
    'in between. The next Declare call or On Error would replace the error.
        SetLastError 0
#If VBA7 Then
    #If Win64 Then
        ApiResult = SetWindowLongPtr(hWnd, GWL_STYLE, NewStyle)
    #Else
        ApiResult = SetWindowLong(hWnd, GWL_STYLE, NewStyle)
    #End If
#Else
        ApiResult = SetWindowLong(hWnd, GWL_STYLE, NewStyle)
#End If
        DllError = Err.LastDllError

    'An armed fault replaces only what the capture already took
        If Fault <> WINDOW_STYLE_FAULT_NONE Then
            ApiResult = 0
        End If

        If Fault = WINDOW_STYLE_FAULT_DLL_ERROR Then
            DllError = FaultError
        End If

'------------------------------------------------------------------------------
' INTERPRET RESULT
'------------------------------------------------------------------------------
    'A zero previous style is valid unless the captured error says the call
    'failed
        If ApiResult = 0 And DllError <> 0 Then
            FailMsg = UI_TitleBarBuildApiFailureText( _
                ApiName:=API_SET_WINDOW_STYLE, _
                Operation:="write GWL_STYLE", _
                DllError:=DllError, _
                TargetHwnd:=hWnd)

            GoTo SafeExit
        End If

    'Report success
        UI_TrySetWindowStyle = True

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
        FailMsg = UI_TitleBarBuildRuntimeErrorText

End Function

#If VBA7 Then
Private Function UI_TryRefreshWindowFrame( _
    ByVal hWnd As LongPtr, _
    ByRef FailMsg As String) _
    As Boolean
#Else
Private Function UI_TryRefreshWindowFrame( _
    ByVal hWnd As Long, _
    ByRef FailMsg As String) _
    As Boolean
#End If
'
'------------------------------------------------------------------------------
'                             REFRESH WINDOW FRAME
'------------------------------------------------------------------------------
' PURPOSE
'   Recalculates and repaints the non-client frame after a style change.
'
' WHY THIS EXISTS
'   Writing GWL_STYLE alone does not make Windows re-measure the non-client
'   area. Without an explicit SWP_FRAMECHANGED the caption can remain drawn
'   after it has already been removed from the style.
'
' INPUTS
'   hWnd
'     Target window handle.
'
'   FailMsg
'     ByRef diagnostic message. Empty on success.
'
' RETURNS
'   Boolean
'     True  => the frame was recalculated.
'     False => the handle was invalid or SetWindowPos failed.
'
' BEHAVIOR
'   - Rejects a zero handle explicitly.
'   - Requests a frame change while suppressing move, size, Z-order and owner
'     Z-order effects, so only the frame is affected.
'
' ERROR POLICY
'   - Does not raise.
'   - Returns False and populates FailMsg on failure.
'
' DEPENDENCIES
'   - UI_TitleBarBuildRuntimeErrorText
'
' NOTES
'   SetWindowPos returns a BOOL, so zero is unambiguously a failure here and no
'   zero disambiguation is required. The capture sequence still applies: the
'   error the failure text reports must be the one this call left.
'
' CALLED FROM
'   - UI_TrySetTitleBarVisibleForHwndWorker
'
' HISTORY
'   2026-11-06 - Captured Err.LastDllError immediately after the call in
'                place of GetLastError, and named the API, operation, error
'                and hWnd in the failure text (#27).
'   2026-08-18
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TryRefreshWindowFrame"

    Dim ApiOK       As Long 'SetWindowPos BOOL result
    Dim DllError    As Long 'Err.LastDllError after the call

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo ErrorHandler

    'Assume failure until the frame has been recalculated
        UI_TryRefreshWindowFrame = False

    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate the window handle
        If hWnd = 0 Then
            FailMsg = "invalid window handle"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' CONSUME REGRESSION SEAM
'------------------------------------------------------------------------------
    'When armed, report failure without touching the window. The seam is
    'one-shot, so a test that forgets to disarm it cannot leave the module
    'permanently unable to repaint a frame.
        If m_InjectFrameRefreshFailure Then
            m_InjectFrameRefreshFailure = False
            FailMsg = "SetWindowPos failure injected by the regression harness"
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' REFRESH FRAME
'------------------------------------------------------------------------------
    'Clear, request a frame change only and capture, with nothing in between.
    'Position, size and Z-order are untouched.
        SetLastError 0
        ApiOK = SetWindowPos( _
            hWnd, _
            0, _
            0, _
            0, _
            0, _
            0, _
            SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or _
                SWP_NOOWNERZORDER Or SWP_FRAMECHANGED)
        DllError = Err.LastDllError

    'SetWindowPos returns a BOOL, so zero is unambiguously a failure
        If ApiOK = 0 Then
            FailMsg = UI_TitleBarBuildApiFailureText( _
                ApiName:="SetWindowPos", _
                Operation:="refresh the non-client frame", _
                DllError:=DllError, _
                TargetHwnd:=hWnd)

            GoTo SafeExit
        End If

    'Report success
        UI_TryRefreshWindowFrame = True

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
        FailMsg = UI_TitleBarBuildRuntimeErrorText

End Function

Private Function UI_TakeWindowStyleFault( _
    ByVal Operation As Long, _
    ByRef FaultErrorOut As Long) _
    As Long
'
'------------------------------------------------------------------------------
'                        TAKE ARMED WINDOW STYLE FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Consumes the window-style fault armed for one operation.
'
' WHY THIS EXISTS
'   The two style wrappers must take the armed fault before their capture
'   sequence starts. Reading and clearing the seam in one place keeps that
'   step to a single call ahead of SetLastError 0.
'
' INPUTS
'   Operation
'     The operation about to run: 1 read, 2 write.
'
'   FaultErrorOut
'     ByRef. Receives the armed error, or zero when no fault applies.
'
' RETURNS
'   Long
'     The armed fault kind when it targets Operation and is recognised;
'     otherwise zero.
'
' BEHAVIOR
'   - A fault armed for the other operation is left in place.
'   - A fault armed for this operation is cleared whether or not its kind is
'     recognised, so it fires at most once.
'
' ERROR POLICY
'   - Does not raise.
'
' DEPENDENCIES
'   None.
'
' CALLED FROM
'   - UI_TryGetWindowStyle
'   - UI_TrySetWindowStyle
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Assume no fault applies
        UI_TakeWindowStyleFault = WINDOW_STYLE_FAULT_NONE
        FaultErrorOut = 0

'------------------------------------------------------------------------------
' CONSUME SEAM
'------------------------------------------------------------------------------
    'Only the operation the fault was armed for may consume it
        If m_InjectWindowStyleOperation = Operation _
           And Operation <> WINDOW_STYLE_OP_NONE Then

            If m_InjectWindowStyleFault = WINDOW_STYLE_FAULT_VALID_ZERO _
               Or m_InjectWindowStyleFault = WINDOW_STYLE_FAULT_DLL_ERROR _
               Or m_InjectWindowStyleFault = WINDOW_STYLE_FAULT_STALE_ERROR Then

                UI_TakeWindowStyleFault = m_InjectWindowStyleFault
                FaultErrorOut = m_InjectWindowStyleError
            End If

            m_InjectWindowStyleOperation = WINDOW_STYLE_OP_NONE
            m_InjectWindowStyleFault = WINDOW_STYLE_FAULT_NONE
            m_InjectWindowStyleError = 0
        End If

End Function

#If VBA7 Then
Private Function UI_TitleBarBuildApiFailureText( _
    ByVal ApiName As String, _
    ByVal Operation As String, _
    ByVal DllError As Long, _
    ByVal TargetHwnd As LongPtr) _
    As String
#Else
Private Function UI_TitleBarBuildApiFailureText( _
    ByVal ApiName As String, _
    ByVal Operation As String, _
    ByVal DllError As Long, _
    ByVal TargetHwnd As Long) _
    As String
#End If
'
'------------------------------------------------------------------------------
'                            BUILD API FAILURE TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Builds the failure text for a native call that reported an error.
'
' WHY THIS EXISTS
'   A report that says only "failed" cannot be acted on. Every native failure
'   is described by the same four facts, so one builder keeps them in the
'   same order and wording wherever they are reported.
'
' INPUTS
'   ApiName
'     Exported name of the function that ran.
'
'   Operation
'     What the call was doing, for example "read GWL_STYLE".
'
'   DllError
'     The Err.LastDllError value the caller captured immediately after the
'     call. This builder never reads Err itself: by the time it runs, the
'     value would no longer belong to that call.
'
'   TargetHwnd
'     The window handle the call addressed.
'
' RETURNS
'   String
'     "<API> failed; operation=<operation>; LastDllError=<n>; hWnd=<h>"
'
' ERROR POLICY
'   - Suppresses formatting errors locally.
'
' DEPENDENCIES
'   None.
'
' CALLED FROM
'   - UI_TryGetWindowStyle
'   - UI_TrySetWindowStyle
'   - UI_TryRefreshWindowFrame
'
' UPDATED
'   2026-11-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' BUILD DIAGNOSTIC TEXT
'------------------------------------------------------------------------------
    'Never let diagnostic formatting raise into a failure path
        On Error Resume Next

    'Compose the API, operation, captured error and handle
        UI_TitleBarBuildApiFailureText = _
            ApiName & " failed; operation=" & Operation & _
            "; LastDllError=" & CStr(DllError) & _
            "; hWnd=" & CStr(TargetHwnd)

End Function

Private Function UI_TitleBarBuildRuntimeErrorText() _
    As String
'
'------------------------------------------------------------------------------
'                           BUILD RUNTIME ERROR TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Builds a consistent diagnostic string from the active Err object.
'
' WHY THIS EXISTS
'   Functionally identical to UI_RuntimeBuildErrorText, but duplicated here on
'   purpose: it is what keeps M_EXCEL_UI_TITLEBAR free of any project-module
'   dependency, so the WinAPI subsystem can be reasoned about and tested on its
'   own. The duplication is the price of that isolation and is intentional.
'
' INPUTS
'   None
'
' RETURNS
'   String
'     Best-effort error number, description, source and Erl text.
'
' BEHAVIOR
'   - Copies Err.Number, Err.Description, Err.Source and Erl into locals
'     before any On Error statement runs.
'   - Then suppresses formatting errors with On Error Resume Next.
'   - Joins "<number>: <description>" with " | Source: <source>" when the
'     source is not empty and " | Line: <line>" when Erl is not zero.
'
' ERROR POLICY
'   - Suppresses formatting errors locally.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   Every caller is the error handler of a procedure in this module and calls
'   it before any statement that resets Err, such as an On Error statement,
'   Err.Clear or Resume.
'
' CALLED FROM
'   - This module
'
' UPDATED
'   2026-08-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_EXCEL_UI_TITLEBAR.UI_TitleBarBuildRuntimeErrorText"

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
        UI_TitleBarBuildRuntimeErrorText = _
            CStr(ErrNumber) & ": " & ErrDescription & _
            IIf(Len(ErrSource) > 0, _
                " | Source: " & ErrSource, _
                vbNullString) & _
            IIf(ErrLine <> 0, _
                " | Line: " & CStr(ErrLine), _
                vbNullString)

End Function
