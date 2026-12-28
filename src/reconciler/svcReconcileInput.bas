Attribute VB_Name = "svcReconcileInput"
'==============================================================================
' svcReconcileInput - reads one of the two tables from its sheet into the rows
' svcReconcile takes, and the rows that cannot be matched with the reason why.
' It never writes to the sheet.
'==============================================================================
Option Explicit
Option Private Module

' Half of what Currency holds, so that a debit less a credit fits too.
Private Const LARGEST_AMOUNT As Double = 400000000000000#
Private Const DAY_AFTER_LAST As Double = 2958466
Private Const DAYS_TO_1904 As Long = 1462

Public Const SEVERAL_AREAS As String = "Choose one block of cells, not several."
Public Const READ_AS_HEADER As String = "Read as the header"

' The rows of the source that are read: its first row holds the headers, blank or not (in whole
' columns, the first used row), and the last used row is the last.
Public Function TableBlock(ByVal source As Range) As Range

    Dim sheet As Worksheet
    Dim firstRow As Long
    Dim lastRow As Long

    Set sheet = source.Worksheet

    If source.Rows.Count = sheet.Rows.Count Then
        firstRow = sheet.UsedRange.Row
    Else
        firstRow = source.Row
    End If

    lastRow = sheet.UsedRange.Row + sheet.UsedRange.Rows.Count - 1

    ' a range under the used one keeps its header row alone
    If lastRow < firstRow Then lastRow = firstRow

    Set TableBlock = Application.Intersect(source, sheet.Rows(firstRow & ":" & lastRow))

End Function

' source:  one block of cells (see TableBlock)
' columns: 0-based (0..5) = amount, debit, credit, date, reference, description, counted
'          in source; 0 = not given. Debit and credit are read when amount is 0
' result:  Array(message, rows (n, 5), skipped (k, 3), rows whose date could not be read)
'          rows:    source row, amount, date serial or Empty, reference, description
'          skipped: source row, value, reason
'          Both are Empty when they have no rows. A blank row is in neither. The header row
'          is in skipped when it holds an amount: the range was picked without its header
Public Function ReadTable(ByVal source As Range, ByVal columns As Variant) As Variant

    Dim block As Range
    Dim given As Variant
    Dim columnValues(0 To 4) As Variant
    Dim rowValues(0 To 4) As Variant
    Dim tableRows As Collection
    Dim skippedRows As Collection
    Dim headerCount As Long         ' 1 when the header row is in skippedRows
    Dim rowCount As Long
    Dim rowIndex As Long
    Dim place As Long
    Dim hasContent As Boolean
    Dim amount As Currency
    Dim skippedValue As Variant
    Dim reason As String
    Dim serial As Variant
    Dim firstDay As Long
    Dim unreadDates As Long

    On Error GoTo Failed

    If source.Areas.Count > 1 Then
        ReadTable = Array(SEVERAL_AREAS, Empty, Empty, 0)

        Exit Function
    End If

    Set tableRows = New Collection
    Set skippedRows = New Collection

    If columns(0) > 0 Then
        given = Array(columns(0), 0, columns(3), columns(4), columns(5))
    Else
        given = Array(columns(1), columns(2), columns(3), columns(4), columns(5))
    End If

    If source.Worksheet.Parent.Date1904 Then firstDay = DAYS_TO_1904

    Set block = TableBlock(source)
    rowCount = block.Rows.Count

    For place = 0 To 4

        If given(place) > 0 Then columnValues(place) = coreRange.RawValuesOf(block.Columns(given(place)))

    Next place

    For place = 0 To 1

        If given(place) > 0 And headerCount = 0 Then

            If SkipReason(columnValues(place)(1, 1), Empty, amount, skippedValue) = "" Then
                skippedRows.Add Array(block.Row, columnValues(place)(1, 1), READ_AS_HEADER)
                headerCount = 1
            End If

        End If

    Next place

    For rowIndex = 2 To rowCount
        hasContent = False

        For place = 0 To 4

            If given(place) > 0 Then
                rowValues(place) = columnValues(place)(rowIndex, 1)

                If Not IsBlank(rowValues(place)) Then hasContent = True
            End If

        Next place

        If hasContent Then
            reason = SkipReason(rowValues(0), rowValues(1), amount, skippedValue)

            If reason <> "" Then
                skippedRows.Add Array(block.Row + rowIndex - 1, skippedValue, reason)

            Else
                serial = Empty

                If IsSerial(rowValues(2)) Then
                    serial = rowValues(2) + firstDay

                ElseIf Not IsBlank(rowValues(2)) Then
                    unreadDates = unreadDates + 1
                End If

                tableRows.Add Array(block.Row + rowIndex - 1, amount, serial, rowValues(3), rowValues(4))
            End If

        End If

    Next rowIndex

    If tableRows.Count + skippedRows.Count = headerCount Then
        ReadTable = Array("The table holds no rows under its header.", Empty, Empty, 0)

    Else
        ReadTable = Array("", ArrayOf(tableRows, 5), ArrayOf(skippedRows, 3), unreadDates)
    End If

    Exit Function

Failed:
    ReadTable = Array("The table could not be read: " & Err.Description, Empty, Empty, 0)

End Function

' "" with the amount, debit less credit; otherwise why there is none, and the value at fault.
Private Function SkipReason(ByVal debit As Variant, ByVal credit As Variant, ByRef amount As Currency, _
                            ByRef skippedValue As Variant) As String

    Dim cellValue As Variant

    amount = 0

    For Each cellValue In Array(debit, credit)
        skippedValue = cellValue

        If IsError(cellValue) Then
            SkipReason = "Error"

        ElseIf IsBlank(cellValue) Then
            ' counts as 0

        ElseIf VarType(cellValue) <> vbDouble Then
            SkipReason = "Not a number"

        ElseIf Abs(cellValue) > LARGEST_AMOUNT Then
            SkipReason = "Too large"
        End If

        If SkipReason <> "" Then Exit Function

    Next cellValue

    If IsBlank(debit) And IsBlank(credit) Then
        skippedValue = Empty
        SkipReason = "Empty"

        Exit Function
    End If

    If Not IsBlank(debit) Then amount = CCur(debit)

    If Not IsBlank(credit) Then amount = amount - CCur(credit)

    If amount = 0 Then
        skippedValue = 0
        SkipReason = "Zero"
    End If

End Function

' Empty, or the "" that a formula gives.
Private Function IsBlank(ByVal cellValue As Variant) As Boolean

    If Not IsError(cellValue) Then IsBlank = Len(cellValue) = 0

End Function

Private Function IsSerial(ByVal cellValue As Variant) As Boolean

    If VarType(cellValue) = vbDouble Then IsSerial = cellValue >= 0 And cellValue < DAY_AFTER_LAST

End Function

Private Function ArrayOf(ByVal tableRows As Collection, ByVal columnCount As Long) As Variant

    Dim cellValues() As Variant
    Dim tableRow As Variant
    Dim rowIndex As Long
    Dim columnIndex As Long

    If tableRows.Count = 0 Then Exit Function

    ReDim cellValues(1 To tableRows.Count, 1 To columnCount)

    For Each tableRow In tableRows
        rowIndex = rowIndex + 1

        For columnIndex = 1 To columnCount
            cellValues(rowIndex, columnIndex) = tableRow(columnIndex - 1)
        Next columnIndex

    Next tableRow

    ArrayOf = cellValues

End Function
