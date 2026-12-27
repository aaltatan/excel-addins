'==============================================================================
' frmReconciler - picks the two tables and their columns, and the settings, then
' makes the report (svcReconcileReport). The design is in frmReconciler.json.
'
' The choices are kept in the user's registry for next time, the ranges are not. A
' column comes back only when a header of the same name stands in the new range. When a
' range is picked again, the columns chosen on screen are kept in the same way instead.
' coreMemory holds numbers but no text, so the header names are saved from here.
'
' The form stays open during a run: it keeps the user out of the sheets while the
' engine lets Excel breathe (DoEvents). isRunning then keeps its buttons quiet, except that
' Cancel, Esc and the close box stop the run.
'==============================================================================
Option Explicit

Private Const TITLE As String = "Reconciler"
Private Const FIELD_NAMES As String = "Amount|Debit|Credit|Date|Reference|Description"
Private Const NO_COLUMN As String = "(none)"
Private Const BLANK_HEADER As String = "(blank, column "

' coreMemory's application name, and its section in this add-in
Private Const APP_NAME As String = "ExcelAddins"
Private Const SECTION_NAME As String = "Reconciler"

Private Const LARGEST_TOLERANCE As Long = 1000000000
Private Const MOST_DAYS As Long = 99999
Private Const MOST_GROUP_ROWS As Long = 1000
Private Const TRIES_PER_ROW As Long = 20000
Private Const TRIES_IN_ALL As Long = 20000000

Private rangeA As Range
Private rangeB As Range
Private isRunning As Boolean

'------------------------------------------------------------------------------
' Form
'------------------------------------------------------------------------------

Private Sub UserForm_Initialize()

    Dim fieldName As Variant

    For Each fieldName In Split(FIELD_NAMES, "|")
        ListOf(fieldName, "A").Style = fmStyleDropDownList
        ListOf(fieldName, "B").Style = fmStyleDropDownList
    Next fieldName

    ' a long name is cut (the tip has it whole), not wrapped over the workbook's name
    lblRangeA.WordWrap = False
    lblRangeB.WordWrap = False

    txtAmountTolerance.Value = CStr(coreMemory.SavedNumber("AmountTolerance", 0))
    txtDateTolerance.Value = CStr(coreMemory.SavedNumber("DateTolerance", 3))
    txtLargestGroup.Value = CStr(coreMemory.SavedNumber("LargestGroup", 5))
    optOpposite.Value = (coreMemory.SavedNumber("OppositeSigns", 0) = 1)

    ' Esc closes the form, or stops the run when it reaches the form and not VBA
    btnCancel.Cancel = True

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    If isRunning Then
        svcReconcile.stopRequested = True
        Cancel = True
    End If

End Sub

Private Sub cboAmountA_Change()

    AllowDebitCredit "A"

End Sub

Private Sub cboAmountB_Change()

    AllowDebitCredit "B"

End Sub

Public Sub btnPickA_Click()

    PickRange "A"

End Sub

Public Sub btnPickB_Click()

    PickRange "B"

End Sub

Private Sub btnCancel_Click()

    Unload Me

End Sub

Public Sub btnReconcile_Click()

    Dim message As String
    Dim report As Workbook

    If isRunning Then Exit Sub

    On Error GoTo Failed

    message = InputError()

    If message <> "" Then
        ShowMessage message

        Exit Sub
    End If

    RememberChoices

    isRunning = True

    ' an Esc still held down when the engine has stopped would open the VBA break dialog;
    ' Excel sets it back when the macro ends
    Application.EnableCancelKey = xlDisabled

    message = svcReconcileReport.ReconcileRanges(rangeA, ColumnsOf("A"), rangeB, ColumnsOf("B"), SettingsOf())

    If message = "" Then Set report = ActiveWorkbook

    ' hidden, not unloaded, while the message shows: after Unload it would not appear
    Me.Hide
    ShowMessage message

    isRunning = False
    Unload Me

    ' closing the form can bring back the window it was opened over
    If Not report Is Nothing Then report.Activate

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE
    isRunning = False
    CloseAfterFailure

End Sub

'------------------------------------------------------------------------------
' The two tables
'------------------------------------------------------------------------------

Private Sub PickRange(ByVal side As String)

    Dim picked As Range

    If isRunning Then Exit Sub

    On Error GoTo Failed

    Me.Hide

    Set picked = AskRange("Table " & side & ": select it with its header row")

    If Not picked Is Nothing Then ShowMessage TakeRange(side, picked)

    Me.Show

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE
    CloseAfterFailure

End Sub

' A range picked with the mouse; Nothing on Cancel.
Private Function AskRange(ByVal prompt As String) As Range

    Dim picked As Object

    ' Application.InputBox Type:=8 raises error 424 on Cancel (it gives False, not a Range).
    On Error Resume Next
    Set picked = Application.InputBox(prompt, TITLE, Type:=8)
    On Error GoTo 0

    If Not picked Is Nothing Then Set AskRange = picked

End Function

' Fills the lists of the side with the headers of the range; "" or why it was not taken.
Public Function TakeRange(ByVal side As String, ByVal picked As Range) As String

    Dim columnNames As Variant
    Dim fieldName As Variant
    Dim wanted As String
    Dim columnIndex As Long

    If picked.Areas.Count > 1 Then
        TakeRange = svcReconcileInput.SEVERAL_AREAS

        Exit Function
    End If

    columnNames = ColumnNamesOf(picked)

    For Each fieldName In Split(FIELD_NAMES, "|")

        With ListOf(fieldName, side)

            ' empty until the side has its first range
            If .ListCount = 0 Then
                wanted = GetSetting(APP_NAME, SECTION_NAME, side & "." & fieldName, "")

                ' a blank header has no name to be remembered by
                If wanted Like BLANK_HEADER & "*" Then wanted = ""

            ElseIf .ListIndex > 0 Then
                wanted = .Text
            Else
                wanted = ""
            End If

            .List = columnNames
            .ListIndex = 0

            For columnIndex = 1 To UBound(columnNames)

                If columnNames(columnIndex) = wanted Then .ListIndex = columnIndex
            Next columnIndex

        End With

    Next fieldName

    If side = "A" Then
        Set rangeA = picked
    Else
        Set rangeB = picked
    End If

    With Me.Controls("lblRange" & side)
        .Caption = picked.Address(False, False) & " on " & picked.Worksheet.Name & vbCrLf & _
                   picked.Worksheet.Parent.Name
        .ControlTipText = .Caption
    End With


End Function

' "(none)", then the header of each column of the range up to the last used one. A blank or a
' repeated header has its column letter too.
Private Function ColumnNamesOf(ByVal picked As Range) As Variant

    Dim headerCells As Range
    Dim headers As Variant
    Dim columnNames() As String
    Dim timesUsed As Object
    Dim columnCount As Long
    Dim columnIndex As Long
    Dim letter As String

    With picked.Worksheet.UsedRange
        columnCount = Application.Min(picked.Columns.Count, .Column + .Columns.Count - picked.Column)
    End With

    If columnCount < 1 Then columnCount = 1

    Set headerCells = svcReconcileInput.TableBlock(picked).Rows(1)
    headers = coreRange.ValuesOf(headerCells)

    Set timesUsed = CreateObject("Scripting.Dictionary")
    timesUsed.CompareMode = vbTextCompare

    ReDim columnNames(0 To columnCount)

    columnNames(0) = NO_COLUMN

    For columnIndex = 1 To columnCount
        columnNames(columnIndex) = Trim$(Replace(Replace(CStr(headers(1, columnIndex)), vbCr, " "), vbLf, " "))
        timesUsed(columnNames(columnIndex)) = timesUsed(columnNames(columnIndex)) + 1
    Next columnIndex

    For columnIndex = 1 To columnCount
        letter = Split(headerCells.Cells(1, columnIndex).Address, "$")(1)

        If columnNames(columnIndex) = "" Then
            columnNames(columnIndex) = BLANK_HEADER & letter & ")"

        ElseIf timesUsed(columnNames(columnIndex)) > 1 Then
            columnNames(columnIndex) = columnNames(columnIndex) & " (" & letter & ")"
        End If

    Next columnIndex

    ColumnNamesOf = columnNames

End Function

Private Function ListOf(ByVal fieldName As String, ByVal side As String) As MSForms.ComboBox

    Set ListOf = Me.Controls("cbo" & fieldName & side)

End Function

' Debit and Credit keep their choice while Amount takes their place.
Private Sub AllowDebitCredit(ByVal side As String)

    Dim isAllowed As Boolean

    isAllowed = ListOf("Amount", side).ListIndex <= 0

    ListOf("Debit", side).Enabled = isAllowed
    ListOf("Credit", side).Enabled = isAllowed

End Sub

'------------------------------------------------------------------------------
' What the run gets
'------------------------------------------------------------------------------

' The six columns as svcReconcileInput takes them; a disabled list counts as (none).
Private Function ColumnsOf(ByVal side As String) As Variant

    Dim columnNumbers(0 To 5) As Variant
    Dim fieldNames As Variant
    Dim place As Long

    fieldNames = Split(FIELD_NAMES, "|")

    For place = 0 To 5
        columnNumbers(place) = 0

        With ListOf(fieldNames(place), side)

            If .Enabled And .ListIndex > 0 Then columnNumbers(place) = .ListIndex
        End With

    Next place

    ColumnsOf = columnNumbers

End Function

' As svcReconcile takes them. The tolerance has the four decimals of the amounts, so that the
' report shows the one that was used.
Private Function SettingsOf() As Variant

    SettingsOf = Array(Round(CDbl(txtAmountTolerance.Value), 4), CLng(txtDateTolerance.Value), _
                       CLng(txtLargestGroup.Value), optOpposite.Value, TRIES_PER_ROW, TRIES_IN_ALL)

End Function

' "" or what to put right first.
Private Function InputError() As String

    InputError = SideError("A", rangeA)

    If InputError = "" Then InputError = SideError("B", rangeB)

    If InputError <> "" Then Exit Function

    If Not IsNumberUpTo(txtAmountTolerance.Value, LARGEST_TOLERANCE, True) Then
        InputError = "Amount tolerance must be a number from 0 to " & LARGEST_TOLERANCE & _
                     ", without thousands separators."

    ElseIf Not IsNumberUpTo(txtDateTolerance.Value, MOST_DAYS, False) Then
        InputError = "Date tolerance must be a whole number of days from 0 to " & MOST_DAYS & "."

    ElseIf Not IsNumberUpTo(txtLargestGroup.Value, MOST_GROUP_ROWS, False) Then
        InputError = "Largest group must be a whole number of rows from 0 to " & MOST_GROUP_ROWS & "."
    End If

End Function

Private Function SideError(ByVal side As String, ByVal source As Range) As String

    Dim columnNumbers As Variant

    If source Is Nothing Then
        SideError = "Table " & side & ": pick a range first."

        Exit Function
    End If

    columnNumbers = ColumnsOf(side)

    If columnNumbers(0) + columnNumbers(1) + columnNumbers(2) = 0 Then
        SideError = "Table " & side & ": choose an Amount column, or a Debit or Credit column."

    ElseIf columnNumbers(1) > 0 And columnNumbers(1) = columnNumbers(2) Then
        SideError = "Table " & side & ": Debit and Credit are the same column."
    End If

End Function

' Only digits and the decimal separator of Windows: IsNumeric also takes "0,5" where the comma
' separates thousands, and CDbl reads that as 5.
Private Function IsNumberUpTo(ByVal typed As String, ByVal largest As Long, ByVal withDecimals As Boolean) As Boolean

    Dim decimalSeparator As String

    If withDecimals Then decimalSeparator = Mid$(CStr(1.5), 2, 1)

    typed = Trim$(typed)

    If typed Like "*[!0-9" & decimalSeparator & "]*" Or Not IsNumeric(typed) Then Exit Function

    IsNumberUpTo = CDbl(typed) <= largest

End Function

Private Sub RememberChoices()

    Dim fieldName As Variant
    Dim side As Variant

    For Each side In Array("A", "B")

        For Each fieldName In Split(FIELD_NAMES, "|")

            With ListOf(fieldName, side)
                SaveSetting APP_NAME, SECTION_NAME, side & "." & fieldName, IIf(.ListIndex > 0, .Text, "")
            End With

        Next fieldName

    Next side

    coreMemory.RememberNumber "AmountTolerance", SettingsOf()(0)
    coreMemory.RememberNumber "DateTolerance", SettingsOf()(1)
    coreMemory.RememberNumber "LargestGroup", SettingsOf()(2)
    coreMemory.RememberNumber "OppositeSigns", IIf(optOpposite.Value, 1, 0)

End Sub

'------------------------------------------------------------------------------
' Messages
'------------------------------------------------------------------------------

Private Sub ShowMessage(ByVal message As String)

    If message <> "" Then MsgBox message, vbInformation, TITLE

End Sub

' After the error message, which would not show once the form has unloaded itself.
Private Sub CloseAfterFailure()

    On Error Resume Next
    Unload Me
    On Error GoTo 0

End Sub
