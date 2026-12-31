Attribute VB_Name = "svcPivot"
'==============================================================================
' svcPivot - builds a table of rows and columns from a long list (Long list to table,
' frmAdvancedCopy): the reverse of svcTextExport.UnpivotText.
'
' The last column of the list is the value, the one before it gives the titles across the
' top, and the columns before that label the rows. The list is read once and the table is
' made in memory; the form then writes it (WriteTable) or copies it (TextOf).
'
' Labels are compared literally, as in svcLookup (12 is not "12").
'==============================================================================
Option Explicit
Option Private Module

Private Const TOOL_NAME As String = "Long list to table"
Private Const NO_TITLE As String = "(blank)"

'------------------------------------------------------------------------------
' The table
'------------------------------------------------------------------------------

' Gives Array(problem, table): problem is "" or why there is no table. The values of one
' cell are added when sumNumbers and all of them are numbers, else joined in list order.
Public Function TableOf(ByVal source As Range, ByVal hasTitles As Boolean, ByVal sumNumbers As Boolean, _
                        ByVal separator As String) As Variant

    Dim listValues As Variant
    Dim table() As Variant
    Dim rowNumbers As Object
    Dim columnNumbers As Object
    Dim cellPieces As Object
    Dim firstLine As Long
    Dim labelCount As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim rowKey As String
    Dim columnKey As String
    Dim cellKey As Variant
    Dim place As Variant

    labelCount = source.Columns.Count - 2

    If labelCount < 1 Then
        TableOf = Array("Select at least three columns: row labels, column title, value.", Empty)

        Exit Function
    End If

    listValues = svcTransfer.ExactValues(source)
    Set rowNumbers = CreateObject("Scripting.Dictionary")
    Set columnNumbers = CreateObject("Scripting.Dictionary")
    Set cellPieces = CreateObject("Scripting.Dictionary")
    firstLine = IIf(hasTitles, 2, 1)

    For rowIndex = 1 To UBound(listValues, 1)

        For columnIndex = 1 To UBound(listValues, 2)

            If IsError(listValues(rowIndex, columnIndex)) Then
                TableOf = Array("The cell " & source.Cells(rowIndex, columnIndex).Address(False, False) & _
                                " holds an error. Correct it first.", Empty)

                Exit Function
            End If

        Next columnIndex

    Next rowIndex

    ' first the places, so that the table is made once at its full size
    For rowIndex = firstLine To UBound(listValues, 1)

        If Not IsBlankLine(listValues, rowIndex) Then
            rowKey = RowKeyOf(listValues, rowIndex, labelCount)
            columnKey = KeyOf(listValues(rowIndex, labelCount + 1))

            If Not rowNumbers.Exists(rowKey) Then rowNumbers.Add rowKey, Array(rowNumbers.Count + 2, rowIndex)

            If Not columnNumbers.Exists(columnKey) Then
                columnNumbers.Add columnKey, Array(labelCount + columnNumbers.Count + 1, rowIndex)
            End If

            If Len(listValues(rowIndex, labelCount + 2)) > 0 Then
                cellKey = rowNumbers(rowKey)(0) & "|" & columnNumbers(columnKey)(0)

                If Not cellPieces.Exists(cellKey) Then cellPieces.Add cellKey, New Collection

                cellPieces.Item(cellKey).Add listValues(rowIndex, labelCount + 2)
            End If

        End If

    Next rowIndex

    If rowNumbers.Count = 0 Then
        TableOf = Array("The list has no lines.", Empty)

        Exit Function
    End If

    If labelCount + columnNumbers.Count > source.Worksheet.Columns.Count Then
        TableOf = Array("The table would have " & labelCount + columnNumbers.Count & " columns, more than a sheet holds. " & _
                        "The column before the last one gives the titles.", Empty)

        Exit Function
    End If

    If CDbl(rowNumbers.Count + 1) * (labelCount + columnNumbers.Count) > coreUndo.MOST_CELLS Then
        TableOf = Array("The table would have over 2 million cells.", Empty)

        Exit Function
    End If

    ReDim table(1 To rowNumbers.Count + 1, 1 To labelCount + columnNumbers.Count)

    If hasTitles Then

        For columnIndex = 1 To labelCount
            table(1, columnIndex) = listValues(1, columnIndex)
        Next columnIndex

    End If

    For Each place In rowNumbers.Items

        For columnIndex = 1 To labelCount
            table(place(0), columnIndex) = listValues(place(1), columnIndex)
        Next columnIndex

    Next place

    For Each place In columnNumbers.Items
        table(1, place(0)) = listValues(place(1), labelCount + 1)

        If Len(table(1, place(0))) = 0 Then table(1, place(0)) = NO_TITLE
    Next place

    For Each cellKey In cellPieces.Keys
        place = Split(cellKey, "|")
        rowIndex = CLng(place(0))
        columnIndex = CLng(place(1))
        table(rowIndex, columnIndex) = Combined(cellPieces.Item(cellKey), sumNumbers, separator)

        If Len(table(rowIndex, columnIndex)) > svcTransfer.LONGEST_TEXT Then
            TableOf = Array("A text would be over " & svcTransfer.LONGEST_TEXT & " letters, under """ & _
                            Left$(table(1, columnIndex), 25) & """.", Empty)

            Exit Function
        End If

    Next cellKey

    TableOf = Array("", table)

End Function

' One value stays as it is, so that a code keeps its zeros and a date stays a date.
Private Function Combined(ByVal pieces As Collection, ByVal sumNumbers As Boolean, ByVal separator As String) As Variant

    Dim piece As Variant
    Dim texts() As String
    Dim total As Double
    Dim allNumbers As Boolean
    Dim index As Long

    If pieces.Count = 1 Then
        Combined = pieces(1)

        Exit Function
    End If

    ReDim texts(1 To pieces.Count)
    allNumbers = True

    ' For Each: an index into a long Collection counts from its start each time
    For Each piece In pieces
        index = index + 1
        texts(index) = PlainText(piece)

        If VarType(piece) = vbDouble Then
            total = total + piece
        Else
            allNumbers = False
        End If

    Next piece

    If sumNumbers And allNumbers Then
        Combined = total
    Else
        Combined = Join(texts, separator)
    End If

End Function

Private Function IsBlankLine(ByRef listValues As Variant, ByVal rowIndex As Long) As Boolean

    Dim columnIndex As Long

    For columnIndex = 1 To UBound(listValues, 2)

        If Len(listValues(rowIndex, columnIndex)) > 0 Then Exit Function
    Next columnIndex

    IsBlankLine = True

End Function

Private Function RowKeyOf(ByRef listValues As Variant, ByVal rowIndex As Long, ByVal labelCount As Long) As String

    Dim keys() As String
    Dim columnIndex As Long

    ReDim keys(1 To labelCount)

    For columnIndex = 1 To labelCount
        keys(columnIndex) = KeyOf(listValues(rowIndex, columnIndex))
    Next columnIndex

    RowKeyOf = Join(keys, vbNullChar)

End Function

' An empty cell and a formula that gives "" are the same label.
Private Function KeyOf(ByVal cellValue As Variant) As String

    If Len(cellValue) > 0 Then KeyOf = svcLookup.LiteralKey(cellValue)

End Function

'------------------------------------------------------------------------------
' Its two ways out
'------------------------------------------------------------------------------

' Writes the table from the first cell of corner, over empty cells only. "" or why not.
Public Function WriteTable(ByVal corner As Range, ByVal table As Variant) As String

    Dim block As Range
    Dim changed() As Boolean
    Dim locked As Variant
    Dim rowIndex As Long
    Dim columnIndex As Long

    With corner.Cells(1, 1)

        If .Row + UBound(table, 1) - 1 > .Worksheet.Rows.Count Or _
           .Column + UBound(table, 2) - 1 > .Worksheet.Columns.Count Then
            WriteTable = "Nothing was written. The table does not fit on the sheet from " & .Address(False, False) & "."

            Exit Function
        End If

        Set block = .Resize(UBound(table, 1), UBound(table, 2))
    End With

    If block.Worksheet.ProtectContents And Not block.Worksheet.ProtectionMode Then
        locked = block.Locked

        ' Null: some cells are locked
        If IsNull(locked) Then locked = True

        If locked Then
            WriteTable = "Nothing was written. The sheet " & block.Worksheet.Name & " is protected."

            Exit Function
        End If

    End If

    If Application.WorksheetFunction.CountA(block) > 0 Then
        WriteTable = "Nothing was written. The table needs " & block.Address(False, False) & ", and it is not empty."

        Exit Function
    End If

    ' Null: some cells are merged
    If IsNull(block.MergeCells) Or block.MergeCells Then
        WriteTable = "Nothing was written. The table needs " & block.Address(False, False) & ", and it holds merged cells."

        Exit Function
    End If

    ReDim changed(1 To UBound(table, 1), 1 To UBound(table, 2))

    For rowIndex = 1 To UBound(table, 1)

        For columnIndex = 1 To UBound(table, 2)
            changed(rowIndex, columnIndex) = Not IsEmpty(table(rowIndex, columnIndex))
        Next columnIndex

    Next rowIndex

    coreAppState.PauseScreen
    coreRange.WriteChanged block, table, changed, TOOL_NAME
    coreAppState.ResumeScreen

End Function

' The table for the clipboard, as Excel reads it when pasting.
Public Function TextOf(ByVal table As Variant) As String

    Dim lines() As String
    Dim parts() As String
    Dim rowIndex As Long
    Dim columnIndex As Long

    ReDim lines(1 To UBound(table, 1))
    ReDim parts(1 To UBound(table, 2))

    For rowIndex = 1 To UBound(table, 1)

        For columnIndex = 1 To UBound(table, 2)
            parts(columnIndex) = PlainText(table(rowIndex, columnIndex))

            If parts(columnIndex) Like "*[" & vbTab & vbCr & vbLf & """]*" Then
                parts(columnIndex) = """" & Replace(parts(columnIndex), """", """""") & """"
            End If

        Next columnIndex

        lines(rowIndex) = Join(parts, vbTab)
    Next rowIndex

    TextOf = Join(lines, vbCrLf)

End Function

' Dates year first, so that day and month can't change places. Times alone come from
' Excel as plain numbers.
Private Function PlainText(ByVal cellValue As Variant) As String

    If VarType(cellValue) <> vbDate Then
        PlainText = CStr(cellValue)

    ElseIf cellValue = Int(cellValue) Then
        PlainText = Format$(cellValue, "yyyy\-mm\-dd")

    Else
        PlainText = Format$(cellValue, "yyyy\-mm\-dd hh\:nn\:ss")
    End If

End Function
