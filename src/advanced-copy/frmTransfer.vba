'==============================================================================
' frmTransfer - the window of Copy into a table: which table, which key, and what
' each table column takes from the source. svcTransfer does the copy.
'
' Opened by frmAdvancedCopy (btnTransfer): Prepare, then Show. Columns with the same
' header start linked, except table columns that hold formulas. A copy that was
' cancelled leaves the window open, so the map is not lost.
'==============================================================================
Option Explicit

Private Const TITLE As String = "Copy into a table"
Private Const NOT_COPIED As String = "(not copied)"

Private sourceBlock As Range
Private sourceHeaders As Variant

' one per table column, 0-based, as svcTransfer.CopyIntoTable takes them
Private takesFrom() As Variant
Private filledRules() As Variant

' the table column (0-based) of each line of lstMap: all but the key
Private lineColumns() As Long
Private filling As Boolean

'------------------------------------------------------------------------------
' Opening
'------------------------------------------------------------------------------

Private Sub UserForm_Initialize()

    Dim picker As Variant

    For Each picker In Array(cboSheet, cboTable, cboTargetKey, cboSourceKey, cboTakes, cboFilled)
        picker.Style = fmStyleDropDownList
    Next picker

    lstMap.ColumnCount = 3
    lstMap.ColumnWidths = "136 pt;136 pt;66 pt"
    btnClose.Cancel = True

    ' the order of svcTransfer's WHEN_ constants
    cboFilled.List = Array("Replace", "Sum", "Join", "Keep")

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
    cboTakes.List = sourceHeaders
    cboTakes.AddItem NOT_COPIED, 0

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

' A new table: links the columns with the same header and starts on the first pair as the key.
Private Sub cboTable_Change()

    Dim target As ListObject
    Dim index As Long
    Dim keyIndex As Long

    On Error GoTo Failed

    filling = True
    cboTargetKey.Clear
    cboSourceKey.ListIndex = -1
    lstMap.Clear
    Set target = TargetTable()

    If Not target Is Nothing Then
        ReDim takesFrom(0 To target.ListColumns.Count - 1)
        ReDim filledRules(0 To target.ListColumns.Count - 1)
        keyIndex = -1

        For index = 0 To UBound(takesFrom)
            cboTargetKey.AddItem target.ListColumns(index + 1).Name
            takesFrom(index) = SourceColumnNamed(target.ListColumns(index + 1).Name)
            filledRules(index) = svcTransfer.WHEN_REPLACE

            If keyIndex < 0 And takesFrom(index) > 0 Then
                keyIndex = index
                cboSourceKey.ListIndex = takesFrom(index) - 1
            End If

            If HoldsFormulas(target.ListColumns(index + 1)) Then takesFrom(index) = 0
        Next index

        cboTargetKey.ListIndex = keyIndex
    End If

    filling = False
    ShowMap

    Exit Sub

Failed:
    filling = False
    coreErrors.HandleFailure TITLE

End Sub

Private Sub cboTargetKey_Change()

    If Not filling Then ShowMap

End Sub

' The source column (1-based) with this header, else 0.
Private Function SourceColumnNamed(ByVal header As String) As Long

    Dim index As Long

    For index = 0 To UBound(sourceHeaders)

        If StrComp(sourceHeaders(index), Trim$(header), vbTextCompare) = 0 Then
            SourceColumnNamed = index + 1

            Exit Function
        End If

    Next index

End Function

Private Function HoldsFormulas(ByVal tableColumn As ListColumn) As Boolean

    Dim found As Variant

    If tableColumn.DataBodyRange Is Nothing Then Exit Function

    found = tableColumn.DataBodyRange.HasFormula

    ' Null: some cells hold one
    If IsNull(found) Then found = True

    HoldsFormulas = found

End Function

'------------------------------------------------------------------------------
' The map
'------------------------------------------------------------------------------

Private Sub ShowMap()

    Dim index As Long

    lstMap.Clear
    ReDim lineColumns(0 To cboTargetKey.ListCount)

    For index = 0 To cboTargetKey.ListCount - 1

        If index <> cboTargetKey.ListIndex Then
            lstMap.AddItem cboTargetKey.List(index)
            lineColumns(lstMap.ListCount - 1) = index
            ShowLine lstMap.ListCount - 1
        End If

    Next index

    If lstMap.ListCount > 0 Then lstMap.ListIndex = 0

    ShowChoices

End Sub

Private Sub ShowLine(ByVal line As Long)

    Dim takes As Long

    takes = takesFrom(lineColumns(line))
    lstMap.List(line, 1) = "-"
    lstMap.List(line, 2) = ""

    If takes > 0 Then
        lstMap.List(line, 1) = sourceHeaders(takes - 1)
        lstMap.List(line, 2) = cboFilled.List(filledRules(lineColumns(line)))
    End If

End Sub

' The two lists under the map, for the chosen line.
Private Sub ShowChoices()

    Dim index As Long
    Dim joins As Boolean

    filling = True
    cboTakes.Enabled = (lstMap.ListIndex >= 0)
    cboTakes.ListIndex = -1
    cboFilled.ListIndex = -1

    If lstMap.ListIndex >= 0 Then
        cboTakes.ListIndex = takesFrom(lineColumns(lstMap.ListIndex))
        cboFilled.ListIndex = filledRules(lineColumns(lstMap.ListIndex))
    End If

    cboFilled.Enabled = (cboTakes.ListIndex > 0)

    For index = 0 To lstMap.ListCount - 1

        If takesFrom(lineColumns(index)) > 0 And filledRules(lineColumns(index)) = svcTransfer.WHEN_JOIN Then joins = True
    Next index

    lblJoin.Enabled = joins
    txtJoin.Enabled = joins
    filling = False

End Sub

Private Sub lstMap_Change()

    If Not filling Then ShowChoices

End Sub

Private Sub cboTakes_Change()

    If filling Or lstMap.ListIndex < 0 Then Exit Sub

    takesFrom(lineColumns(lstMap.ListIndex)) = cboTakes.ListIndex
    ShowLine lstMap.ListIndex
    ShowChoices

End Sub

Private Sub cboFilled_Change()

    If filling Or lstMap.ListIndex < 0 Then Exit Sub

    filledRules(lineColumns(lstMap.ListIndex)) = cboFilled.ListIndex
    ShowLine lstMap.ListIndex
    ShowChoices

End Sub

'------------------------------------------------------------------------------
' Buttons
'------------------------------------------------------------------------------

Public Sub btnCopy_Click()

    Dim target As ListObject
    Dim copied As Variant
    Dim index As Long
    Dim result As Variant

    On Error GoTo Failed

    Set target = TargetTable()

    If target Is Nothing Or cboTargetKey.ListIndex < 0 Or cboSourceKey.ListIndex < 0 Then
        Tell "Choose the table, and the key column on both sides.", vbExclamation

        Exit Sub
    End If

    ' the key names the rows: it is never written
    copied = takesFrom
    copied(cboTargetKey.ListIndex) = 0

    For index = 0 To UBound(copied)

        If copied(index) > 0 Then Exit For
    Next index

    If index > UBound(copied) Then
        Tell "Choose what at least one table column takes.", vbExclamation

        Exit Sub
    End If

    If Not target.DataBodyRange Is Nothing Then

        If Not coreUndo.CanKeep(target.DataBodyRange) Then

            If MsgBox("The table is too large for Ctrl+Z (over 2 million cells). Continue?", _
                      vbOKCancel + vbExclamation, TITLE) <> vbOK Then Exit Sub

        End If

    End If

    result = svcTransfer.CopyIntoTable(sourceBlock, target, cboSourceKey.ListIndex + 1, cboTargetKey.ListIndex + 1, _
                                       copied, filledRules, Replace(txtJoin.Text, "\n", vbLf), optSkip.Value)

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
