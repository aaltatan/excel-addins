Attribute VB_Name = "svcTransfer"
'==============================================================================
' svcTransfer - copies columns of a range with a header row into the columns of an
' Excel table, on the rows with the same key (Copy into a table, frmTransfer).
'
' All or nothing: every record is checked and every new value worked out in memory
' first, then the changed cells are written once through coreRange.WriteChanged. If
' that write fails, coreUndo puts the table back.
'
' Keys are compared literally, as in svcLookup (12 is not "12"). A key found several
' times in the table: each such row is written. Several times in the source: the rows
' apply in order. An empty key or value changes nothing. From reshape transfer-values.ts.
'==============================================================================
Option Explicit
Option Private Module

' What a filled cell does with a copied value: the order of frmTransfer's list.
Public Const WHEN_REPLACE As Long = 0
Public Const WHEN_SUM As Long = 1
Public Const WHEN_JOIN As Long = 2
Public Const WHEN_KEEP As Long = 3

Private Const TOOL_NAME As String = "Copy into a table"
Private Const NOTHING_COPIED As String = "Nothing was copied. "

' Range.Formula can't read a block holding a longer text, so coreUndo could not put it back.
Private Const LONGEST_TEXT As Long = 8192

' A MsgBox shows about 1000 characters.
Private Const MOST_LISTED As Long = 10
Private Const MOST_LETTERS As Long = 25

'------------------------------------------------------------------------------
' The source
'------------------------------------------------------------------------------

' The records with their header row. One cell stands for its whole table or block, and
' all the cells of a table (Ctrl+A leaves the headers out) for that table.
Public Function SourceRange(ByVal selected As Range) As Range

    Dim listTable As ListObject
    Dim used As Range
    Dim wholeTable As Boolean

    Set listTable = selected.Cells(1, 1).ListObject

    If Not listTable Is Nothing Then
        wholeTable = (selected.Cells.CountLarge = 1)

        If Not listTable.DataBodyRange Is Nothing Then
            wholeTable = wholeTable Or (selected.Address = listTable.DataBodyRange.Address)
        End If

        If wholeTable And listTable.ShowHeaders Then
            Set SourceRange = listTable.Range

            If listTable.ShowTotals Then Set SourceRange = SourceRange.Resize(SourceRange.Rows.Count - 1)

            Exit Function
        End If

    ElseIf selected.Cells.CountLarge = 1 Then
        Set SourceRange = selected.CurrentRegion

        Exit Function
    End If

    Set used = coreRange.UsedCells(selected)

    If used Is Nothing Then Set used = selected.Cells(1, 1)

    Set SourceRange = used.Areas(1)

End Function

' "" or why the range can't be a source.
Public Function SourceProblem(ByVal source As Range) As String

    Dim listTable As ListObject
    Dim headers As Variant
    Dim seen As Object
    Dim index As Long

    Set listTable = source.Cells(1, 1).ListObject

    If Not listTable Is Nothing Then

        If Not listTable.ShowHeaders Then
            SourceProblem = "The table " & listTable.Name & " hides its header row. Show it first."

            Exit Function
        End If

        If source.Row > listTable.HeaderRowRange.Row Then
            SourceProblem = "The selection leaves out the header row of the table " & listTable.Name & _
                            ". Select it too, or one cell to copy the whole table."

            Exit Function
        End If

    End If

    If source.Rows.Count < 2 Then
        SourceProblem = "The source has no rows under its header row."

        Exit Function
    End If

    headers = HeadersOf(source)
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare

    For index = 0 To UBound(headers)

        If seen.Exists(headers(index)) Then
            SourceProblem = "The source has two columns named """ & Shortened(headers(index)) & """. Rename one."

            Exit Function
        End If

        seen.Add headers(index), True
    Next index

End Function

' The texts of the first row, 0-based. A column without one is named by its letter.
Public Function HeadersOf(ByVal source As Range) As Variant

    Dim headers() As Variant
    Dim headerCell As Range
    Dim index As Long

    ReDim headers(0 To source.Columns.Count - 1)

    For index = 0 To UBound(headers)
        Set headerCell = source.Cells(1, index + 1)

        If Not IsError(headerCell.Value) Then headers(index) = Trim$(CStr(headerCell.Value))

        If headers(index) = "" Then headers(index) = "(column " & Split(headerCell.Address, "$")(1) & ")"
    Next index

    HeadersOf = headers

End Function

'------------------------------------------------------------------------------
' The copy
'------------------------------------------------------------------------------

' sourceKey / targetKey: 1-based columns. sourceColumns, whenFilled: 0-based arrays with
' one item per table column; a source column of 0 is not copied.
' Gives Array(copied, message).
Public Function CopyIntoTable(ByVal source As Range, ByVal target As ListObject, ByVal sourceKey As Long, _
                              ByVal targetKey As Long, ByVal sourceColumns As Variant, ByVal whenFilled As Variant, _
                              ByVal joinSeparator As String, ByVal skipMissing As Boolean) As Variant

    Dim sourceValues As Variant
    Dim sourceKeys As Variant
    Dim targetValues As Variant
    Dim rowsByKey As Object
    Dim changed() As Boolean
    Dim problems As Collection
    Dim missing As Collection
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim targetRow As Variant
    Dim copiedValue As Variant
    Dim problem As String
    Dim writtenCount As Long
    Dim message As String

    If target.DataBodyRange Is Nothing Then
        CopyIntoTable = Array(False, NOTHING_COPIED & "The table " & target.Name & " has no rows.")

        Exit Function
    End If

    If IsLocked(target, sourceColumns) Then
        CopyIntoTable = Array(False, NOTHING_COPIED & "The sheet " & target.Parent.Name & " is protected.")

        Exit Function
    End If

    sourceValues = ExactValues(source)
    sourceKeys = coreRange.RawValuesOf(source.Columns(sourceKey))
    targetValues = ExactValues(target.DataBodyRange)
    Set rowsByKey = RowsOfKeys(target.DataBodyRange.Columns(targetKey))
    ReDim changed(1 To UBound(targetValues, 1), 1 To UBound(targetValues, 2))
    Set problems = New Collection
    Set missing = New Collection

    For rowIndex = 2 To UBound(sourceKeys, 1)

        If IsError(sourceKeys(rowIndex, 1)) Then
            problems.Add PlaceOf(source, rowIndex, sourceKey) & ": the key is an error"

        ElseIf Not IsBlank(sourceKeys(rowIndex, 1)) Then

            If rowsByKey.Exists(svcLookup.LiteralKey(sourceKeys(rowIndex, 1))) Then

                For columnIndex = 1 To UBound(targetValues, 2)

                    If sourceColumns(columnIndex - 1) > 0 Then
                        copiedValue = sourceValues(rowIndex, sourceColumns(columnIndex - 1))

                        If Not IsBlank(copiedValue) Then

                            For Each targetRow In rowsByKey(svcLookup.LiteralKey(sourceKeys(rowIndex, 1)))
                                problem = Merged(targetValues(targetRow, columnIndex), copiedValue, _
                                                 whenFilled(columnIndex - 1), joinSeparator, _
                                                 changed(targetRow, columnIndex))

                                If problem <> "" Then
                                    problems.Add PlaceOf(source, rowIndex, sourceColumns(columnIndex - 1)) & ": " & _
                                                 Replace(problem, "%1", Shortened(target.ListColumns(columnIndex).Name))

                                    Exit For
                                End If

                            Next targetRow

                        End If

                    End If

                Next columnIndex

            Else
                missing.Add PlaceOf(source, rowIndex, sourceKey) & ": """ & _
                            Shortened(sourceValues(rowIndex, sourceKey)) & """"
            End If

        End If

    Next rowIndex

    If missing.Count > 0 And Not skipMissing Then
        CopyIntoTable = Array(False, NOTHING_COPIED & Counted(missing.Count, "record") & " not found in " & _
                                     Shortened(target.Name) & ":" & LinesOf(missing))

        Exit Function
    End If

    If problems.Count > 0 Then
        CopyIntoTable = Array(False, NOTHING_COPIED & Counted(problems.Count, "value") & " can't be copied:" & _
                                     LinesOf(problems))

        Exit Function
    End If

    For rowIndex = 1 To UBound(changed, 1)

        For columnIndex = 1 To UBound(changed, 2)

            If changed(rowIndex, columnIndex) Then writtenCount = writtenCount + 1
        Next columnIndex

    Next rowIndex

    message = WriteAll(target.DataBodyRange, targetValues, changed)

    If message <> "" Then
        CopyIntoTable = Array(False, NOTHING_COPIED & message)

        Exit Function
    End If

    message = Counted(writtenCount, "cell") & " written."

    If missing.Count > 0 Then
        message = message & vbLf & vbLf & Counted(missing.Count, "record") & " not found in " & _
                  Shortened(target.Name) & ", left out:" & LinesOf(missing)
    End If

    CopyIntoTable = Array(True, message)

End Function

' Puts the copied value into the cell's value. "" or why it can't (%1: the table column).
Private Function Merged(ByRef cellValue As Variant, ByVal copiedValue As Variant, ByVal whenFilled As Long, _
                        ByVal joinSeparator As String, ByRef changed As Boolean) As String

    Dim newValue As Variant

    If IsError(copiedValue) Then
        Merged = "an error cell, for %1"

        Exit Function
    End If

    If IsEmpty(cellValue) Or whenFilled = WHEN_REPLACE Then
        newValue = copiedValue

    ElseIf whenFilled = WHEN_KEEP Then
        Exit Function

    ElseIf whenFilled = WHEN_SUM Then

        If VarType(cellValue) <> vbDouble Or VarType(copiedValue) <> vbDouble Then
            Merged = "no sum in %1, not two numbers"

            Exit Function
        End If

        newValue = cellValue + copiedValue

    ElseIf IsError(cellValue) Then
        Merged = "can't join to the error in %1"

        Exit Function

    ElseIf Len(cellValue) = 0 Then
        newValue = copiedValue

    Else
        newValue = cellValue & joinSeparator & copiedValue
    End If

    If Len(newValue) > LONGEST_TEXT Then
        Merged = "over " & LONGEST_TEXT & " letters in %1"

        Exit Function
    End If

    cellValue = newValue
    changed = True

End Function

' "" or why the write failed; the table is then as it was before.
Private Function WriteAll(ByVal body As Range, ByRef newValues As Variant, ByRef changed() As Boolean) As String

    On Error GoTo Failed

    coreAppState.PauseScreen
    coreRange.WriteChanged body, newValues, changed, TOOL_NAME, onlyChanged:=True
    coreAppState.ResumeScreen

    Exit Function

Failed:
    WriteAll = "Excel refused a value: " & Err.Description
    coreAppState.RestoreAfterFailure

    ' coreUndo reads the old cells before anything is written: it failed there
    If Not coreUndo.HasSnapshot And coreUndo.CanKeep(body) Then
        WriteAll = "The table could not be read. Does it hold a text over " & LONGEST_TEXT & " letters?"

        Exit Function
    End If

    If Not coreUndo.HasSnapshot Then
        WriteAll = WriteAll & vbLf & "The table is too large to be put back: check it, or close without saving."

        Exit Function
    End If

    Resume PutBack

PutBack:
    On Error GoTo NotPutBack

    coreUndo.UndoLast

    Exit Function

NotPutBack:
    WriteAll = WriteAll & vbLf & "The table could not be put back: check it, or close without saving."
    coreUndo.Forget
    coreAppState.RestoreAfterFailure

End Function

'------------------------------------------------------------------------------
' Helpers
'------------------------------------------------------------------------------

' .Value keeps dates as dates, but rounds currency to 4 decimals: those from .Value2.
Private Function ExactValues(ByVal source As Range) As Variant

    Dim shownValues As Variant
    Dim rawValues As Variant
    Dim rowIndex As Long
    Dim columnIndex As Long

    shownValues = coreRange.ValuesOf(source)
    rawValues = coreRange.RawValuesOf(source)

    For rowIndex = 1 To UBound(shownValues, 1)

        For columnIndex = 1 To UBound(shownValues, 2)

            If VarType(shownValues(rowIndex, columnIndex)) = vbCurrency Then
                shownValues(rowIndex, columnIndex) = rawValues(rowIndex, columnIndex)
            End If

        Next columnIndex

    Next rowIndex

    ExactValues = shownValues

End Function

' Key -> a Collection of its rows.
Private Function RowsOfKeys(ByVal keyColumn As Range) As Object

    Dim keys As Variant
    Dim rowIndex As Long
    Dim literal As String

    Set RowsOfKeys = CreateObject("Scripting.Dictionary")
    RowsOfKeys.CompareMode = vbBinaryCompare
    keys = coreRange.RawValuesOf(keyColumn)

    For rowIndex = 1 To UBound(keys, 1)

        If Not IsError(keys(rowIndex, 1)) Then
            literal = svcLookup.LiteralKey(keys(rowIndex, 1))

            If Not RowsOfKeys.Exists(literal) Then RowsOfKeys.Add literal, New Collection

            RowsOfKeys.Item(literal).Add rowIndex
        End If

    Next rowIndex

End Function

' True when the sheet's protection stops a write to one of the copied columns.
Private Function IsLocked(ByVal target As ListObject, ByVal sourceColumns As Variant) As Boolean

    Dim columnIndex As Long
    Dim locked As Variant

    If Not target.Parent.ProtectContents Or target.Parent.ProtectionMode Then Exit Function

    For columnIndex = 1 To target.ListColumns.Count

        If sourceColumns(columnIndex - 1) > 0 Then
            locked = target.ListColumns(columnIndex).DataBodyRange.locked

            ' Null: some cells are locked
            If IsNull(locked) Then locked = True

            If locked Then IsLocked = True
        End If

    Next columnIndex

End Function

Private Function IsBlank(ByVal cellValue As Variant) As Boolean

    If IsError(cellValue) Then Exit Function

    IsBlank = (Len(cellValue) = 0)

End Function

Private Function PlaceOf(ByVal source As Range, ByVal rowIndex As Long, ByVal columnIndex As Long) As String

    PlaceOf = source.Cells(rowIndex, columnIndex).Address(False, False)

End Function

Private Function Shortened(ByVal anyText As String) As String

    Shortened = anyText

    If Len(anyText) > MOST_LETTERS Then Shortened = Left$(anyText, MOST_LETTERS - 3) & "..."

End Function

Private Function Counted(ByVal total As Long, ByVal noun As String) As String

    Counted = total & " " & noun & IIf(total = 1, "", "s")

End Function

Private Function LinesOf(ByVal lines As Collection) As String

    Dim index As Long

    For index = 1 To lines.Count

        If index > MOST_LISTED Then
            LinesOf = LinesOf & vbLf & "and " & lines.Count - MOST_LISTED & " more"

            Exit Function
        End If

        LinesOf = LinesOf & vbLf & lines(index)
    Next index

End Function
