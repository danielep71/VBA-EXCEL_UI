Attribute VB_Name = "M_DEMO_BUILDER"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: M_DEMO_BUILDER
'==============================================================================
' PURPOSE
'   Lays out the DEMO_UI sheet: the sheet itself, its bands and sections,
'   the shape buttons and the Forms check boxes, and reads and writes those
'   check boxes.
'
' WHY THIS EXISTS
'   M_EXCEL_UI_DEMO keeps the demo actions; the layout helpers live here so
'   the actions stay readable. The helpers serve this one sheet only and are
'   not a general sheet-building library (#330).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Runs nothing at load time and keeps no module-level state
'   - DEMO_Sheet_Prepare clears or creates the sheet and applies its fixed
'     layout
'   - DEMO_Write_BandHeader, DEMO_Prepare_LabeledInputSection and
'     DEMO_Set_RangeBorder format ranges
'   - DEMO_Btn_Add and DEMO_Btn_AddGrid add shape buttons; DEMO_Btn_Macro
'     names a button macro
'   - DEMO_CB_AddForms adds Forms check boxes; DEMO_CB_TryGetState and
'     DEMO_CB_TrySetState read and write them
'
' ERROR POLICY
'   - The build helpers raise: Excel's own errors pass through unchanged, and
'     a refused input raises vbObjectError + 2xxx with the procedure name as
'     the source
'   - DEMO_CB_TryGetState and DEMO_CB_TrySetState do not raise: they return
'     False and the reason
'
' DEPENDENCIES
'   - Excel object model: Workbook, Worksheet, Window (ActiveWindow), Range,
'     Shape and CheckBox
'   - No other project module and no WinAPI declaration
'
' NOTES
'   - Option Private Module keeps the public routines out of other VBA
'     projects
'   - Every check box is a Forms check box; an ActiveX check box is refused
'
' PUBLIC SURFACE
'   Called by M_EXCEL_UI_DEMO:
'     - DEMO_Sheet_Prepare
'     - DEMO_Prepare_LabeledInputSection, DEMO_Write_BandHeader and
'       DEMO_Set_RangeBorder
'     - DEMO_Btn_Add, DEMO_Btn_AddGrid and DEMO_Btn_Macro
'     - DEMO_CB_AddForms, DEMO_CB_TryGetState and DEMO_CB_TrySetState
'
' AUTHOR
'   Daniele Penza
'
' VERSION
'   1.3.0
'
' HISTORY
'   2026-12-23 - Reduced to the helpers the DEMO_UI sheet uses: the fast
'                mode, the protected-sheet reset, the page-break handling,
'                the cleanup probe, the button click effect, validation lists,
'                workbook names and ActiveX check boxes are removed (#330).
'   2026-12-23 - A workbook name with an apostrophe no longer unbinds the
'                buttons (#346).
'
' UPDATED
'   2026-12-23
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const COLOR_TITLE       As Long = 0         'Title band fill: black
    Private Const COLOR_TITLE_FONT  As Long = 49407     'Title band font: RGB(255, 192, 0)
    Private Const COLOR_SUBTITLE    As Long = 6568980   'Subtitle band, section and tab colour
    Private Const COLOR_INPUT       As Long = 13172735  'Input cell fill
    Private Const COLOR_LABEL_BACK  As Long = 15787740  'Label cell fill
    Private Const COLOR_BUTTON      As Long = 13145700  'Button fill
    Private Const COLOR_BUTTON_LINE As Long = 5921370   'Button outline: RGB(90, 90, 90)

    Private Const LAST_COLUMN       As String = "I" 'Last content column
    Private Const FIRST_HIDDEN_ROW  As Long = 40    'Rows from here on are hidden
    Private Const FREEZE_ROW        As Long = 3     'First row below the frozen bands

    Private Const BUTTON_WIDTH      As Double = 150 'Grid button width, in points
    Private Const BUTTON_HEIGHT     As Double = 25  'Grid button height, in points
    Private Const BUTTON_GAP_X      As Double = 20  'Horizontal gap between grid buttons
    Private Const BUTTON_GAP_Y      As Double = 13  'Vertical gap between grid buttons
    Private Const BUTTON_OFFSET_X   As Double = 4   'Grid offset from the anchor cell left
    Private Const BUTTON_OFFSET_Y   As Double = 8   'Grid offset from the anchor cell top
    Private Const BUTTONS_PER_ROW   As Long = 2     'Grid buttons per row

    Private Const CHECKBOX_WIDTH    As Double = 18  'Check-box width, in points
    Private Const CHECKBOX_HEIGHT   As Double = 16  'Check-box height, in points

    'Errors raised for refused inputs
    Private Const DEMO_ERR_PROTECTED    As Long = 2001  'The sheet to prepare is protected
    Private Const DEMO_ERR_NAME_COUNT   As Long = 2002  'Check-box names do not match the cells

    Private Const DEMO_CB_MIXED_STATE   As String = "check box state is mixed: neither checked nor unchecked"


'
'------------------------------------------------------------------------------
'
'                                 SHEET LAYOUT
'
'------------------------------------------------------------------------------
'

Public Function DEMO_Sheet_Prepare( _
    ByVal SheetName As String, _
    ByVal Title As String, _
    ByVal SubTitle As String) _
    As Worksheet
'
'------------------------------------------------------------------------------
'                          PREPARE THE DEMO WORKSHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the worksheet SheetName of this workbook, emptied and laid out
'   with its title and subtitle bands
'
' WHY THIS EXISTS
'   A rebuild must start from an empty sheet with the same layout every time,
'   whatever an earlier build or the user left on it
'
' INPUTS
'   SheetName
'     Name of the worksheet; it is added when this workbook has none by that
'     name
'
'   Title
'     Text of the title band in row 1
'
'   SubTitle
'     Text of the subtitle band in row 2
'
' RETURNS
'   The prepared worksheet
'
' BEHAVIOR
'   - Finds the worksheet by name, ignoring case, or adds one after the last
'     sheet
'   - Deletes every shape and every cell, so values, formats, merges,
'     validation and hidden rows and columns are gone
'   - Sets the fonts, the column widths (A:B and J narrow, C:I wide) and the
'     row heights, writes the two bands and hides the columns from K and the
'     rows from 40
'   - Activates the sheet, hides its gridlines, shows its headings and scroll
'     bars, freezes rows 1 and 2, and shows the formula bar
'
' ERROR POLICY
'   - Raises vbObjectError + DEMO_ERR_PROTECTED when the sheet is protected
'   - Any Excel error passes through; a sheet added before it stays
'
' DEPENDENCIES
'   - DEMO_Write_BandHeader
'
' NOTES
'   - The layout is fixed for DEMO_UI: content in C:I, a separator in J
'
' HISTORY
'   2026-12-23 - Replaces DEMO_Sheet_BuildTemplate and DEMO_Sheet_Reset
'                (#330).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_Prepare"

    Dim WB          As Workbook     'This workbook
    Dim WS          As Worksheet    'Prepared worksheet
    Dim Candidate   As Worksheet    'Worksheet under test
    Dim ShapeIndex  As Long         'Shape being deleted, last first

'------------------------------------------------------------------------------
' FIND OR ADD THE WORKSHEET
'------------------------------------------------------------------------------
    'Target the workbook that contains this module
        Set WB = ThisWorkbook
    'Find the worksheet by name, ignoring case like Excel does
        For Each Candidate In WB.Worksheets
            If StrComp(Candidate.Name, SheetName, vbTextCompare) = 0 Then
                Set WS = Candidate
                Exit For
            End If
        Next Candidate
    'Add it after the last sheet when the workbook has none
        If WS Is Nothing Then
            Set WS = WB.Worksheets.Add(After:=WB.Sheets(WB.Sheets.Count))
            WS.Name = SheetName
        End If
    'Refuse a protected sheet rather than fail part-way through the clearing
        If WS.ProtectContents Or WS.ProtectDrawingObjects Then
            Err.Raise vbObjectError + DEMO_ERR_PROTECTED, PROC_NAME, _
                "Unprotect the worksheet " & WS.Name & " before rebuilding it."
        End If

'------------------------------------------------------------------------------
' CLEAR THE WORKSHEET
'------------------------------------------------------------------------------
    'Delete every shape: buttons, check boxes and anything a user added
        For ShapeIndex = WS.Shapes.Count To 1 Step -1
            WS.Shapes(ShapeIndex).Delete
        Next ShapeIndex
    'Delete every cell, which also resets widths, heights and hidden rows
        WS.Cells.Delete
        WS.ScrollArea = vbNullString

'------------------------------------------------------------------------------
' APPLY THE LAYOUT
'------------------------------------------------------------------------------
    'Set the sheet-wide font and alignment
        WS.Tab.Color = COLOR_SUBTITLE
        With WS.Cells
            .Font.Name = "Aptos"
            .Font.Size = 9
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
        End With
    'Size the margin, content and separator columns
        WS.Columns("A:B").ColumnWidth = 2
        WS.Columns("C:" & LAST_COLUMN).ColumnWidth = 20
        WS.Columns("J:J").ColumnWidth = 2
    'Size the band rows and the body rows
        WS.Rows(1).RowHeight = 24
        WS.Rows(2).RowHeight = 28
        WS.Rows(FREEZE_ROW & ":" & FIRST_HIDDEN_ROW - 1).RowHeight = 20
    'Write the title and subtitle bands
        DEMO_Write_BandHeader WS.Range("B1:" & LAST_COLUMN & "1"), Title, _
            COLOR_TITLE, COLOR_TITLE_FONT, 14, False
        DEMO_Write_BandHeader WS.Range("B2:" & LAST_COLUMN & "2"), SubTitle, _
            COLOR_SUBTITLE, vbWhite, 16, False
    'Hide everything right of the separator and below the content
        WS.Range(WS.Columns("K"), WS.Columns(WS.Columns.Count)).EntireColumn.Hidden = True
        WS.Rows(FIRST_HIDDEN_ROW & ":" & WS.Rows.Count).Hidden = True

'------------------------------------------------------------------------------
' SET THE VIEW
'------------------------------------------------------------------------------
    'Show the sheet in its window with the bands frozen
        WB.Activate
        WS.Activate
        With ActiveWindow
            .DisplayGridlines = False
            .DisplayHeadings = True
            .DisplayHorizontalScrollBar = True
            .DisplayVerticalScrollBar = True
            .FreezePanes = False
            .SplitColumn = 0
            .SplitRow = FREEZE_ROW - 1
            .FreezePanes = True
        End With
        Application.DisplayFormulaBar = True

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the prepared worksheet
        Set DEMO_Sheet_Prepare = WS

End Function

Public Sub DEMO_Write_BandHeader( _
    ByVal TargetRange As Range, _
    ByVal HeaderText As String, _
    Optional ByVal FillColor As Long = COLOR_SUBTITLE, _
    Optional ByVal FontColor As Long = vbWhite, _
    Optional ByVal FontSize As Double = 11, _
    Optional ByVal IsCentered As Boolean = True)
'
'------------------------------------------------------------------------------
'                             WRITE A BAND HEADER
'------------------------------------------------------------------------------
' PURPOSE
'   Writes a bold header text across a range filled with one colour
'
' WHY THIS EXISTS
'   The title, the subtitle and every section of the sheet start with the
'   same kind of band
'
' INPUTS
'   TargetRange
'     Range the band covers; the text goes in its first cell
'
'   HeaderText
'     Header text
'
'   FillColor
'     Band fill colour
'
'   FontColor
'     Text colour
'
'   FontSize
'     Text size, in points
'
'   IsCentered
'     True centres the text across the range; False aligns it left
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes the text, fills the range and draws its outline
'
' ERROR POLICY
'   - Excel errors pass through
'
' DEPENDENCIES
'   - DEMO_Set_RangeBorder
'
' NOTES
'   None
'
' HISTORY
'   2026-12-23 - Drops the bold and border options, which every call left at
'                their defaults (#330).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE THE BAND
'------------------------------------------------------------------------------
    'Write the text in the first cell
        TargetRange.Cells(1, 1).Value = HeaderText
    'Format the band
        With TargetRange
            .Interior.Color = FillColor
            .Font.Color = FontColor
            .Font.Bold = True
            .Font.Size = FontSize
            If IsCentered Then
                .HorizontalAlignment = xlCenterAcrossSelection
            Else
                .HorizontalAlignment = xlLeft
            End If
        End With
    'Draw the outline only
        DEMO_Set_RangeBorder TargetRange, False

End Sub

Public Sub DEMO_Prepare_LabeledInputSection( _
    ByVal SectionHeaderRange As Range, _
    ByVal SectionTitle As String, _
    ByVal LabelRange As Range, _
    ByVal ValueRange As Range)
'
'------------------------------------------------------------------------------
'                       FORMAT A LABELLED INPUT SECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Writes a section band and formats its label and value cells
'
' WHY THIS EXISTS
'   The two check-box sections and the OPTIONS section share this layout
'
' INPUTS
'   SectionHeaderRange
'     Range of the section band
'
'   SectionTitle
'     Section title
'
'   LabelRange
'     Cells that hold the labels
'
'   ValueRange
'     Cells that hold the check boxes or the option values
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes the band, then fills the labels and the values with their
'     colours and borders
'
' ERROR POLICY
'   - Excel errors pass through
'
' DEPENDENCIES
'   - DEMO_Write_BandHeader
'   - DEMO_Set_RangeBorder
'
' NOTES
'   None
'
' HISTORY
'   2026-12-23 - Formats the labels and values itself (#330).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FORMAT THE SECTION
'------------------------------------------------------------------------------
    'Write the section band
        DEMO_Write_BandHeader SectionHeaderRange, SectionTitle
    'Format the label cells
        With LabelRange
            .Interior.Color = COLOR_LABEL_BACK
            .Font.Bold = True
        End With
        DEMO_Set_RangeBorder LabelRange
    'Format the value cells
        With ValueRange
            .Interior.Color = COLOR_INPUT
            .HorizontalAlignment = xlCenter
        End With
        DEMO_Set_RangeBorder ValueRange

End Sub

Public Sub DEMO_Set_RangeBorder( _
    ByVal Target As Range, _
    Optional ByVal IncludeInside As Boolean = True)
'
'------------------------------------------------------------------------------
'                              DRAW RANGE BORDERS
'------------------------------------------------------------------------------
' PURPOSE
'   Draws a thin black outline around a range and, optionally, thin white
'   lines between its cells
'
' WHY THIS EXISTS
'   Every block of the sheet is framed the same way
'
' INPUTS
'   Target
'     Range to frame
'
'   IncludeInside
'     True also draws the inside lines
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Sets the four edges, then the inside lines when asked
'
' ERROR POLICY
'   - Excel errors pass through
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' HISTORY
'   2026-12-23 - Fixed colours and weight, which no call changed (#330).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Set_RangeBorder"

    Dim Edge    As Variant  'Border index

'------------------------------------------------------------------------------
' DRAW THE BORDERS
'------------------------------------------------------------------------------
    'Draw the outline
        For Each Edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight)
            With Target.Borders(Edge)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .Color = vbBlack
            End With
        Next Edge
    'Draw the lines between cells when asked
        If IncludeInside Then
            For Each Edge In Array(xlInsideHorizontal, xlInsideVertical)
                With Target.Borders(Edge)
                    .LineStyle = xlContinuous
                    .Weight = xlThin
                    .Color = vbWhite
                End With
            Next Edge
        End If

End Sub

'
'------------------------------------------------------------------------------
'
'                                   BUTTONS
'
'------------------------------------------------------------------------------
'

Public Sub DEMO_Btn_Add( _
    ByVal WS As Worksheet, _
    ByVal ShapeName As String, _
    ByVal CaptionText As String, _
    ByVal LeftPos As Double, _
    ByVal TopPos As Double, _
    ByVal ShapeWidth As Double, _
    ByVal ShapeHeight As Double, _
    ByVal ActionMacro As String)
'
'------------------------------------------------------------------------------
'                              ADD A SHAPE BUTTON
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a rounded-rectangle button that runs a macro of this workbook
'
' WHY THIS EXISTS
'   Every action of the sheet is a button
'
' INPUTS
'   WS
'     Worksheet that receives the button
'
'   ShapeName
'     Shape name
'
'   CaptionText
'     Button caption
'
'   LeftPos
'     Left position, in points
'
'   TopPos
'     Top position, in points
'
'   ShapeWidth
'     Width, in points
'
'   ShapeHeight
'     Height, in points
'
'   ActionMacro
'     Name of a Public, parameterless macro of this workbook; not empty
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds the shape, names it, assigns the macro qualified with this
'     workbook's name, and formats the caption
'
' ERROR POLICY
'   - Excel errors pass through
'
' DEPENDENCIES
'   None
'
' NOTES
'   - The macro is qualified with ThisWorkbook.Name, so the button keeps
'     working while another workbook is active. An apostrophe in that name
'     is doubled, as Excel requires inside a quoted workbook name
'   - An empty ActionMacro is not rejected: the button gets the workbook
'     prefix and no macro name, so it runs nothing
'
' HISTORY
'   2026-12-23 - The macro is required and the fill colour fixed (#330).
'   2026-12-23 - Doubles an apostrophe in the workbook name, which left the
'                button without its macro (#346).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Btn_Add"

    Dim Shp As Shape    'Created button

'------------------------------------------------------------------------------
' ADD THE BUTTON
'------------------------------------------------------------------------------
    'Create and name the shape
        Set Shp = WS.Shapes.AddShape(msoShapeRoundedRectangle, LeftPos, TopPos, _
            ShapeWidth, ShapeHeight)
        Shp.Name = ShapeName
    'Assign the macro of this workbook, its name quoted with apostrophes doubled
        Shp.OnAction = "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!" & ActionMacro
    'Format the shape and its caption
        With Shp
            .Fill.ForeColor.RGB = COLOR_BUTTON
            .Line.ForeColor.RGB = COLOR_BUTTON_LINE
            .TextFrame2.TextRange.Text = CaptionText
            .TextFrame2.TextRange.Font.Size = 10
            .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = vbWhite
            .TextFrame2.TextRange.Font.Bold = msoTrue
            .TextFrame2.VerticalAnchor = msoAnchorMiddle
            .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        End With

End Sub

Public Sub DEMO_Btn_AddGrid( _
    ByVal WS As Worksheet, _
    ByVal AnchorCell As Range, _
    ByVal ButtonSpecs As Variant)
'
'------------------------------------------------------------------------------
'                            ADD A GRID OF BUTTONS
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a group of buttons, two per row, below and right of an anchor cell
'
' WHY THIS EXISTS
'   The action, selection, preset and snapshot groups are laid out the same
'   way
'
' INPUTS
'   WS
'     Worksheet that receives the buttons
'
'   AnchorCell
'     Cell of WS the grid starts from
'
'   ButtonSpecs
'     Array of Array(ShapeName, Caption, DEMO_Btn_Macro("Macro"))
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds each button in order, left to right and top to bottom
'
' ERROR POLICY
'   - Errors of DEMO_Btn_Add pass through
'
' DEPENDENCIES
'   - DEMO_Btn_Add
'
' NOTES
'   - Each specification is read as Spec(0), Spec(1) and Spec(2), so it
'     must be zero-based, as Array() builds it without Option Base 1
'   - AnchorCell is not checked against WS: only its Left and Top are read,
'     so a cell of another sheet places the grid at that position on WS
'
' HISTORY
'   2026-12-23 - Fixed sizes, gaps and colour, which no call changed (#330).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Btn_AddGrid"

    Dim Index   As Long     'Position of the button in the grid
    Dim Spec    As Variant  'Specification of one button

'------------------------------------------------------------------------------
' ADD THE BUTTONS
'------------------------------------------------------------------------------
    'Place each button by its row and column in the grid
        For Index = LBound(ButtonSpecs) To UBound(ButtonSpecs)
            Spec = ButtonSpecs(Index)
            DEMO_Btn_Add WS, CStr(Spec(0)), CStr(Spec(1)), _
                AnchorCell.Left + BUTTON_OFFSET_X + _
                    ((Index - LBound(ButtonSpecs)) Mod BUTTONS_PER_ROW) * (BUTTON_WIDTH + BUTTON_GAP_X), _
                AnchorCell.Top + BUTTON_OFFSET_Y + _
                    ((Index - LBound(ButtonSpecs)) \ BUTTONS_PER_ROW) * (BUTTON_HEIGHT + BUTTON_GAP_Y), _
                BUTTON_WIDTH, BUTTON_HEIGHT, CStr(Spec(2))
        Next Index

End Sub

Public Function DEMO_Btn_Macro(ByVal MacroName As String) As String

'
'------------------------------------------------------------------------------
'                          NAME A BUTTON ACTION MACRO
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the macro name it is given, marking it as a button action
'
' WHY THIS EXISTS
'   A macro name inside a DEMO_Btn_AddGrid specification is only data: no
'   compiler and no call site checks it, so a renamed, Private or
'   parameterized target would leave a button that does nothing. The static
'   call checker treats the argument of every DEMO_Btn_Macro call as a macro
'   that runs with no argument and resolves it against the demo project.
'
' INPUTS
'   MacroName
'     Name of a Public, parameterless procedure of the demo project
'
' RETURNS
'   MacroName, unchanged
'
' BEHAVIOR
'   - Returns MacroName without reading or changing anything else
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   - tools/vba-projects.json lists DEMO_Btn_Macro in macro_name_functions;
'     docs/VBA_CALL_CHECKER.md describes the check
'   - Example:
'       ButtonSpecs = Array(Array("btn_Run", "RUN", DEMO_Btn_Macro("Demo_Run")))
'
' HISTORY
'   2026-12-10 - Added so the button grid targets are checked statically
'                (#227).
'
' UPDATED
'   2026-12-10
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the macro name unchanged
        DEMO_Btn_Macro = MacroName

End Function

'
'------------------------------------------------------------------------------
'
'                                 CHECK BOXES
'
'------------------------------------------------------------------------------
'

Public Sub DEMO_CB_AddForms( _
    ByVal WS As Worksheet, _
    ByVal AnchorRange As Range, _
    ByVal CheckBoxNames As Variant)
'
'------------------------------------------------------------------------------
'                            ADD FORMS CHECK BOXES
'------------------------------------------------------------------------------
' PURPOSE
'   Adds one unchecked Forms check box centred in each cell of a range
'
' WHY THIS EXISTS
'   The selection of the demo is one check box per UI element
'
' INPUTS
'   WS
'     Worksheet that receives the check boxes
'
'   AnchorRange
'     Cells that receive one check box each, in order
'
'   CheckBoxNames
'     Array with one check-box name per cell
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Refuses a name list whose length differs from the cell count
'   - Adds each check box unchecked, without caption or linked cell
'
' ERROR POLICY
'   - Raises vbObjectError + DEMO_ERR_NAME_COUNT for a mismatched name list
'   - Excel errors pass through
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' HISTORY
'   2026-12-23 - Names are required; the name validation and default names
'                are removed (#330).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_CB_AddForms"

    Dim TargetCell  As Range    'Cell that receives the check box
    Dim NameIndex   As Long     'Index of its name in CheckBoxNames
    Dim Cb          As CheckBox 'Created check box

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Require one name per cell
        If UBound(CheckBoxNames) - LBound(CheckBoxNames) + 1 <> AnchorRange.Cells.Count Then
            Err.Raise vbObjectError + DEMO_ERR_NAME_COUNT, PROC_NAME, _
                "CheckBoxNames must hold exactly one name per cell of AnchorRange."
        End If

'------------------------------------------------------------------------------
' ADD THE CHECK BOXES
'------------------------------------------------------------------------------
    'Centre one unchecked check box in each cell
        NameIndex = LBound(CheckBoxNames)
        For Each TargetCell In AnchorRange.Cells
            Set Cb = WS.CheckBoxes.Add( _
                TargetCell.Left + (TargetCell.Width - CHECKBOX_WIDTH) / 2, _
                TargetCell.Top + (TargetCell.Height - CHECKBOX_HEIGHT) / 2, _
                CHECKBOX_WIDTH, CHECKBOX_HEIGHT)
            Cb.Name = CStr(CheckBoxNames(NameIndex))
            Cb.Caption = vbNullString
            Cb.Value = xlOff
            NameIndex = NameIndex + 1
        Next TargetCell

End Sub

Public Function DEMO_CB_TryGetState( _
    ByVal WS As Worksheet, _
    ByVal ControlName As String, _
    ByRef IsChecked As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                            READ A FORMS CHECK BOX
'------------------------------------------------------------------------------
' PURPOSE
'   Reads whether a Forms check box is checked
'
' WHY THIS EXISTS
'   The demo actions read the selection without stopping on a missing or
'   damaged check box
'
' INPUTS
'   WS
'     Worksheet that holds the check box
'
'   ControlName
'     Check-box name
'
'   IsChecked
'     Receives True when checked; False otherwise
'
'   FailMsg
'     Receives why the read failed; empty on success
'
' RETURNS
'   True when the check box was read as checked or unchecked
'
' BEHAVIOR
'   - Finds the check box, then reads its value
'   - A mixed value is a failure, not a state
'
' ERROR POLICY
'   - Does not raise: an error becomes False and its text in FailMsg
'
' DEPENDENCIES
'   - DEMO_CB_Find
'
' NOTES
'   None
'
' HISTORY
'   2026-12-23 - Forms check boxes only (#330).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_CB_TryGetState"

    Dim Shp     As Shape    'Resolved check box
    Dim Value   As Long     'Check-box value

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report an unexpected error as a failed read
        On Error GoTo ErrorHandler
        IsChecked = False
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' READ THE CHECK BOX
'------------------------------------------------------------------------------
    'Find the check box; FailMsg says why when it is missing
        Set Shp = DEMO_CB_Find(WS, ControlName, FailMsg)
        If Shp Is Nothing Then Exit Function
    'Accept only the checked and unchecked values
        Value = Shp.ControlFormat.Value
        Select Case Value
            Case xlOn
                IsChecked = True
                DEMO_CB_TryGetState = True
            Case xlOff
                DEMO_CB_TryGetState = True
            Case Else
                FailMsg = DEMO_CB_MIXED_STATE
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the error text as the failure
        FailMsg = CStr(Err.Number) & ": " & Err.Description
        IsChecked = False
        DEMO_CB_TryGetState = False

End Function

Public Function DEMO_CB_TrySetState( _
    ByVal WS As Worksheet, _
    ByVal ControlName As String, _
    ByVal IsChecked As Boolean, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                           WRITE A FORMS CHECK BOX
'------------------------------------------------------------------------------
' PURPOSE
'   Checks or unchecks a Forms check box
'
' WHY THIS EXISTS
'   SELECT ALL and CLEAR ALL write the selection without stopping on a
'   missing or damaged check box
'
' INPUTS
'   WS
'     Worksheet that holds the check box
'
'   ControlName
'     Check-box name
'
'   IsChecked
'     True to check it; False to uncheck it
'
'   FailMsg
'     Receives why the write failed; empty on success
'
' RETURNS
'   True when the value was written
'
' BEHAVIOR
'   - Finds the check box, then writes its value
'
' ERROR POLICY
'   - Does not raise: an error becomes False and its text in FailMsg
'
' DEPENDENCIES
'   - DEMO_CB_Find
'
' NOTES
'   None
'
' HISTORY
'   2026-12-23 - Forms check boxes only (#330).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_CB_TrySetState"

    Dim Shp As Shape    'Resolved check box

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report an unexpected error as a failed write
        On Error GoTo ErrorHandler
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' WRITE THE CHECK BOX
'------------------------------------------------------------------------------
    'Find the check box; FailMsg says why when it is missing
        Set Shp = DEMO_CB_Find(WS, ControlName, FailMsg)
        If Shp Is Nothing Then Exit Function
    'Write the requested value
        If IsChecked Then
            Shp.ControlFormat.Value = xlOn
        Else
            Shp.ControlFormat.Value = xlOff
        End If
        DEMO_CB_TrySetState = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the error text as the failure
        FailMsg = CStr(Err.Number) & ": " & Err.Description
        DEMO_CB_TrySetState = False

End Function

Private Function DEMO_CB_Find( _
    ByVal WS As Worksheet, _
    ByVal ControlName As String, _
    ByRef FailMsg As String) _
    As Shape
'
'------------------------------------------------------------------------------
'                            FIND A FORMS CHECK BOX
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Forms check box ControlName of WS, or Nothing with the reason
'   in FailMsg
'
' WHY THIS EXISTS
'   The read and the write refuse the same missing or wrong controls
'
' INPUTS
'   WS
'     Worksheet that holds the check box
'
'   ControlName
'     Check-box name
'
'   FailMsg
'     Receives why no check box was returned
'
' RETURNS
'   The check-box shape, or Nothing
'
' BEHAVIOR
'   - Looks the shape up by name, then requires a Forms check box
'
' ERROR POLICY
'   - A missing name is not raised; an Excel error on the found shape passes
'     through to the caller's handler
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' HISTORY
'   2026-12-23 - Added for #330.
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_CB_Find"

    Dim Shp As Shape    'Shape of that name

'------------------------------------------------------------------------------
' FIND THE SHAPE
'------------------------------------------------------------------------------
    'Look the shape up; a missing name is not an error here
        On Error Resume Next
        Set Shp = WS.Shapes(ControlName)
        On Error GoTo 0
        If Shp Is Nothing Then
            FailMsg = "check box not found"
            Exit Function
        End If
    'Accept only a Forms check box
        If Shp.Type <> msoFormControl Then
            FailMsg = "shape exists but is not a Forms check box"
            Exit Function
        End If
        If Shp.FormControlType <> xlCheckBox Then
            FailMsg = "Forms control exists but is not a CheckBox"
            Exit Function
        End If
        Set DEMO_CB_Find = Shp

End Function
