'==============================================================================
' frmTransfer - the window of Copy into a table: which table, which key, and what
' each table column takes from the source. svcTransfer does the copy.
'
' Opened by frmAdvancedCopy (btnTransfer): Prepare, then Show. The keys start empty. The
' map has a row (clsTransferRow) for each table column with the name of a source column, or
' one empty row when there is none; the user adds the others.
' A copy that was cancelled leaves the window open, so the rows are not lost.
'
' Row n is always the n-th from the top. Removing one moves the values below it up and
' hides the last row, and Add shows a hidden row before it makes a new one: a control is
' never deleted, as that is not safe inside its own event.
'==============================================================================
Option Explicit

Private Const TITLE As String = "Copy into a table"

Private sourceBlock As Range
Private sourceHeaders As Variant

' clsTransferRow, the hidden ones too; the first shownRows of them are on screen
Private rows As Collection
Private shownRows As Long
Private filling As Boolean

'------------------------------------------------------------------------------
' Opening
'------------------------------------------------------------------------------

Private Sub UserForm_Initialize()

    Dim picker As Variant

    For Each picker In Array(cboSheet, cboTable, cboTargetKey, cboSourceKey)
        picker.Style = fmStyleDropDownList
    Next picker

    Set rows = New Collection
    fraRows.ScrollBars = fmScrollBarsVertical
    btnClose.Cancel = True

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    Dim row As clsTransferRow

    For Each row In rows
        row.Detach
    Next row

    Set rows = New Collection

End Sub

' Fills the window for the source (svcTransfer.SourceRange). "" or why it can't open.
Public Function Prepare(ByVal source As Range) As String

    Dim listSheet As Worksheet
    Dim listTable As ListObject
    Dim first As ListObject
    Dim sourceName As String

    Prepare = svcTransfer.SourceProblem(source)

    If Prepare <> "" Then Exit Function

    If Not source.Cells(1, 1).ListObject Is Nothing Then sourceName = source.Cells(1, 1).ListObject.Name

    For Each listSheet In source.Worksheet.Parent.Worksheets

        If listSheet.ListObjects.Count > 0 Then cboSheet.AddItem listSheet.Name

        For Each listTable In listSheet.ListObjects

            ' the first table that is not the source itself
            If first Is Nothing And listTable.Name <> sourceName Then
                Set first = listTable
            End If

        Next listTable

    Next listSheet

    If cboSheet.ListCount = 0 Then
        Prepare = "This workbook has no table to copy into. Make one first (Ctrl+T)."

        Exit Function
    End If

    Set sourceBlock = source
    sourceHeaders = svcTransfer.HeadersOf(source)
    lblSourceAddress.Caption = source.Worksheet.Name & "!" & source.Address(False, False)
    cboSourceKey.List = sourceHeaders

    If first Is Nothing Then
        cboSheet.ListIndex = 0
    Else
        cboSheet.Value = first.Parent.Name
        cboTable.Value = first.Name
    End If

End Function

'------------------------------------------------------------------------------
' The table and the key
'------------------------------------------------------------------------------

Private Function TargetTable() As ListObject

    If cboTable.ListIndex < 0 Then Exit Function

    Set TargetTable = sourceBlock.Worksheet.Parent.Worksheets(cboSheet.Value).ListObjects(cboTable.Value)

End Function

Private Sub cboSheet_Change()

    Dim listTable As ListObject

    On Error GoTo Failed

    cboTable.Clear

    If cboSheet.ListIndex < 0 Then Exit Sub

    For Each listTable In sourceBlock.Worksheet.Parent.Worksheets(cboSheet.Value).ListObjects
        cboTable.AddItem listTable.Name
    Next listTable

    cboTable.ListIndex = 0

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub

' A new table: no key, and the rows of the same names.
Private Sub cboTable_Change()

    Dim target As ListObject
    Dim column As ListColumn
    Dim row As clsTransferRow

    On Error GoTo Failed

    cboTargetKey.Clear
    cboSourceKey.ListIndex = -1
    Set target = TargetTable()

    If Not target Is Nothing Then

        For Each column In target.ListColumns
            cboTargetKey.AddItem column.Name
        Next column

    End If

    For Each row In rows
        row.Display False
    Next row

    shownRows = 0

    If Not target Is Nothing Then AddSameNames target

    If shownRows = 0 Then ShowNextRow

    RefreshRows

    Exit Sub

Failed:
    filling = False
    coreErrors.HandleFailure TITLE

End Sub

Private Sub cboTargetKey_Exit(ByVal Cancel As MSForms.ReturnBoolean)

    ApplyKey

End Sub

' The key names the rows, so no row fills it. Not in its Change: arrow keys pass over
' other columns, and each would leave its row. A row the user has not touched goes whole.
Public Sub ApplyKey()

    Dim number As Long

    If cboTargetKey.ListIndex < 0 Then Exit Sub

    For number = 1 To shownRows

        If rows(number).TableColumn = cboTargetKey.ListIndex Then

            If rows(number).AddedByName Then
                TakeOut number
            Else
                rows(number).TableColumn = -1
            End If

            Exit For
        End If

    Next number

    RefreshRows

End Sub

'------------------------------------------------------------------------------
' The rows
'------------------------------------------------------------------------------

' A row for each table column with the name of a source column, capital or small letters alike.
Private Sub AddSameNames(ByVal target As ListObject)

    Dim column As ListColumn
    Dim index As Long

    For Each column In target.ListColumns
        index = IndexOf(Trim$(column.Name), sourceHeaders, vbTextCompare)

        If index >= 0 Then
            ShowNextRow
            filling = True

            With rows(shownRows)
                .TableColumn = column.Index - 1
                .SourceList.ListIndex = index
                .SourceGuessed = True
                .AddedByName = True
            End With

            filling = False
        End If

    Next column

End Sub

' One more empty row. RefreshRows then fills its list of columns.
Private Sub ShowNextRow()

    Dim row As clsTransferRow

    filling = True
    shownRows = shownRows + 1

    If shownRows > rows.Count Then
        Set row = New clsTransferRow
        row.Create Me, fraRows, shownRows
        row.SourceList.List = sourceHeaders

        ' the order of svcTransfer's WHEN_ constants
        row.RuleList.List = Array("Replace", "Sum", "Join", "Keep")
        rows.Add row
    End If

    rows(shownRows).Clear
    rows(shownRows).Display True
    filling = False

End Sub

' What each row can choose: all but the key and the columns of the other rows.
Private Sub RefreshRows()

    Dim rowOfColumn() As Long
    Dim number As Long
    Dim index As Long
    Dim most As Long
    Dim joins As Boolean

    filling = True
    ReDim rowOfColumn(0 To cboTargetKey.ListCount)

    For number = 1 To shownRows

        If rows(number).TableColumn >= 0 Then rowOfColumn(rows(number).TableColumn) = number

        If rows(number).RuleList.ListIndex = svcTransfer.WHEN_JOIN Then joins = True
    Next number

    For number = 1 To shownRows

        With rows(number).ColumnList
            .Clear

            For index = 0 To cboTargetKey.ListCount - 1

                If index <> cboTargetKey.ListIndex And (rowOfColumn(index) = 0 Or rowOfColumn(index) = number) Then
                    .AddItem cboTargetKey.List(index)

                    If rowOfColumn(index) = number Then .ListIndex = .ListCount - 1

                End If

            Next index

        End With

    Next number

    most = cboTargetKey.ListCount

    If cboTargetKey.ListIndex >= 0 Then most = most - 1

    btnAdd.Enabled = (shownRows < most)
    lblJoin.Enabled = joins
    txtJoin.Enabled = joins
    fraRows.ScrollHeight = rows(shownRows).ColumnList.Top + rows(shownRows).ColumnList.Height
    filling = False

End Sub

Public Sub btnAdd_Click()

    On Error GoTo Failed

    ShowNextRow
    RefreshRows
    GoToRow shownRows

    Exit Sub

Failed:
    filling = False
    coreErrors.HandleFailure TITLE

End Sub

Public Sub RemoveRow(ByVal number As Long)

    On Error GoTo Failed

    ' a list with the focus is drawn at its old place when the frame gets shorter
    If Me.Visible Then btnClose.SetFocus

    TakeOut number
    RefreshRows
    GoToRow IIf(number < shownRows, number, shownRows)

    Exit Sub

Failed:
    filling = False
    coreErrors.HandleFailure TITLE

End Sub

' The rows below move up. RefreshRows then fills their lists of columns.
Private Sub TakeOut(ByVal number As Long)

    Dim index As Long

    filling = True

    For index = number To shownRows - 1
        rows(index).TakeFrom rows(index + 1)
    Next index

    If shownRows = 1 Then
        rows(1).Clear
    Else
        rows(shownRows).Display False
        shownRows = shownRows - 1
    End If

    filling = False

End Sub

Private Sub GoToRow(ByVal number As Long)

    ScrollToRow number

    If Me.Visible Then rows(number).ColumnList.SetFocus

End Sub

Public Sub ScrollToRow(ByVal number As Long)

    Dim bottom As Single

    With rows(number).ColumnList
        bottom = .Top + .Height

        If .Top < fraRows.ScrollTop Then
            fraRows.ScrollTop = .Top

        ElseIf bottom > fraRows.ScrollTop + fraRows.InsideHeight Then
            fraRows.ScrollTop = bottom - fraRows.InsideHeight
        End If

    End With

End Sub

' A source with the same name is filled in, and follows the column until the user picks
' one: typed letters and arrow keys pass over other columns first.
Public Sub ColumnChosen(ByVal number As Long)

    Dim index As Long
    Dim row As clsTransferRow
    Dim chosen As String

    If filling Then Exit Sub

    On Error GoTo Failed

    Set row = rows(number)

    If row.ColumnList.ListIndex < 0 Then Exit Sub

    row.AddedByName = False

    ' not .Text, which gives a line break in a header as CR LF
    chosen = row.ColumnList.List(row.ColumnList.ListIndex)
    row.TableColumn = IndexOf(chosen, cboTargetKey.List, vbBinaryCompare)

    If row.SourceGuessed Or row.SourceList.ListIndex < 0 Then
        index = IndexOf(Trim$(chosen), sourceHeaders, vbTextCompare)
        filling = True
        row.SourceList.ListIndex = index
        row.SourceGuessed = (index >= 0)
    End If

    RefreshRows

    Exit Sub

Failed:
    filling = False
    coreErrors.HandleFailure TITLE

End Sub

Public Sub SourceChosen(ByVal number As Long)

    If filling Then Exit Sub

    rows(number).SourceGuessed = False
    rows(number).AddedByName = False

End Sub

Public Sub RuleChosen(ByVal number As Long)

    If filling Then Exit Sub

    rows(number).AddedByName = False
    RefreshRows

End Sub

' The place of a name in a list, 0-based; -1 when it is not there.
Private Function IndexOf(ByVal name As String, ByVal names As Variant, ByVal compare As VbCompareMethod) As Long

    Dim item As Variant
    Dim index As Long

    IndexOf = -1

    For Each item In names

        If StrComp(name, item & "", compare) = 0 Then
            IndexOf = index

            Exit Function
        End If

        index = index + 1
    Next item

End Function

'------------------------------------------------------------------------------
' Buttons
'------------------------------------------------------------------------------

Public Sub btnCopy_Click()

    Dim target As ListObject
    Dim takesFrom() As Variant
    Dim filledRules() As Variant
    Dim row As clsTransferRow
    Dim number As Long
    Dim linked As Long
    Dim result As Variant

    On Error GoTo Failed

    Set target = TargetTable()

    If target Is Nothing Or cboTargetKey.ListIndex < 0 Or cboSourceKey.ListIndex < 0 Then
        Tell "Choose the table, and the key column on both sides.", vbExclamation

        Exit Sub
    End If

    ApplyKey
    ReDim takesFrom(0 To target.ListColumns.Count - 1)
    ReDim filledRules(0 To target.ListColumns.Count - 1)

    For number = 1 To shownRows
        Set row = rows(number)

        If (row.TableColumn < 0) <> (row.SourceList.ListIndex < 0) Then
            GoToRow number
            Tell "Row " & number & " is not complete: choose both columns, or remove it.", vbExclamation

            Exit Sub
        End If

        If row.TableColumn >= 0 Then
            takesFrom(row.TableColumn) = row.SourceList.ListIndex + 1
            filledRules(row.TableColumn) = row.RuleList.ListIndex
            linked = linked + 1
        End If

    Next number

    If linked = 0 Then
        Tell "Add at least one column to copy.", vbExclamation

        Exit Sub
    End If

    If Not target.DataBodyRange Is Nothing Then

        If Not coreUndo.CanKeep(target.DataBodyRange) Then

            If MsgBox("The table is too large for Ctrl+Z (over 2 million cells). Continue?", _
                      vbOKCancel + vbExclamation, TITLE) <> vbOK Then Exit Sub

        End If

    End If

    result = svcTransfer.CopyIntoTable(sourceBlock, target, cboSourceKey.ListIndex + 1, cboTargetKey.ListIndex + 1, _
                                       takesFrom, filledRules, Replace(txtJoin.Text, "\n", vbLf), optSkip.Value)

    If result(0) Then
        Tell result(1), vbInformation
        Me.Hide
    Else
        Tell result(1), vbExclamation
    End If

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub

Private Sub btnClose_Click()

    Me.Hide

End Sub

Private Sub Tell(ByVal message As String, ByVal icon As VbMsgBoxStyle)

    MsgBox message, icon, TITLE

End Sub
