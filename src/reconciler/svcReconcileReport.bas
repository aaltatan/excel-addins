Attribute VB_Name = "svcReconcileReport"
'==============================================================================
' svcReconcileReport - reconciles two ranges and writes the report, a new
' workbook; the two tables are only read. Nothing is written unless every row is
' in the results and the amounts add up to those of the source cells.
'
' KNOWN ISSUE: Excel drops the first apostrophe of a text, also in a column
' formatted as Text, so such a text is written with one more.
'==============================================================================
Option Explicit
Option Private Module

Public Const MATCHED As String = "Matched"
Public Const SUGGESTED As String = "Suggested"
Public Const UNMATCHED As String = "Unmatched"

Private Const SOURCE_HEADERS As String = "Side|Row|Date|Amount|Reference|Description"
Private Const DIFFERENCE_HEADERS As String = "|Amount difference|Days difference"

Public Const SUMMARY_HEADERS As String = "Category|Rows in A|Rows in B|Total of A|Total of B"
Public Const MATCHED_HEADERS As String = "Match|Rule|" & SOURCE_HEADERS & DIFFERENCE_HEADERS
Public Const SUGGESTED_HEADERS As String = "Accept|Suggestion|Reason|" & SOURCE_HEADERS & DIFFERENCE_HEADERS
Public Const UNMATCHED_HEADERS As String = SOURCE_HEADERS & "|Note"

' tells a report from any other workbook
Public Const REPORT_PROPERTY As String = "ReconcilerReport"

' Rows of Summary.
Public Const TOTAL_ROW As Long = 5
Public Const SIGNS_ROW As Long = 12
Private Const SKIPPED_ROW As Long = 6
Private Const DATES_ROW As Long = 17
Private Const CUT_ROW As Long = 18
Private Const NEVER_ROW As Long = 19

' "" when done (the report is the new active workbook), otherwise why there is none.
' columnsA / columnsB: see svcReconcileInput; settings: see svcReconcile
Public Function ReconcileRanges(ByVal rangeA As Range, ByVal columnsA As Variant, ByVal rangeB As Range, _
                                ByVal columnsB As Variant, ByVal settings As Variant) As String

    Dim report As Workbook
    Dim message As String
    Dim cancelKey As Long
    Dim screenUpdating As Boolean
    Dim eventsEnabled As Boolean
    Dim statusText As Variant

    On Error GoTo Failed

    cancelKey = Application.EnableCancelKey
    screenUpdating = Application.ScreenUpdating
    eventsEnabled = Application.EnableEvents
    statusText = Application.StatusBar

    ' Esc reaches the form, which stops Reconcile, the long part: here it could leave events off
    Application.EnableCancelKey = xlDisabled

    ' not coreAppState.PauseScreen: setting Calculation marks the source workbook as changed
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    message = MakeReport(rangeA, columnsA, rangeB, columnsB, settings, report)

CleanUp:

    ' each step is tried, whatever became of the one before
    On Error Resume Next

    If message <> "" And Not report Is Nothing Then report.Close False

    Application.EnableEvents = eventsEnabled
    Application.ScreenUpdating = screenUpdating
    Application.StatusBar = False

    ' once it has been set, Excel's own status bar reads as the text "FALSE", which is not to be written
    If VarType(statusText) = vbString And CStr(statusText) <> CStr(Application.StatusBar) Then
        Application.StatusBar = statusText
    End If

    Application.EnableCancelKey = cancelKey

    ReconcileRanges = message

    Exit Function

Failed:
    message = "The report could not be made: " & Err.Description

    Resume CleanUp

End Function

' "" or why there is no report; report is set as soon as the workbook exists.
Private Function MakeReport(ByVal rangeA As Range, ByVal columnsA As Variant, ByVal rangeB As Range, _
                            ByVal columnsB As Variant, ByVal settings As Variant, ByRef report As Workbook) As String

    Dim tableA As Variant
    Dim tableB As Variant
    Dim results As Variant
    Dim summary As Variant
    Dim message As String

    tableA = svcReconcileInput.ReadTable(rangeA, columnsA)
    tableB = svcReconcileInput.ReadTable(rangeB, columnsB)

    If tableA(0) <> "" Then
        message = "Table A: " & tableA(0)

    ElseIf tableB(0) <> "" Then
        message = "Table B: " & tableB(0)

    Else
        results = svcReconcile.Reconcile(tableA(1), tableB(1), settings)
        message = svcReconcile.ConservationError(tableA(1), tableB(1), results)
    End If

    If message = "" Then
        summary = SummaryCells(tableA, tableB, results, settings)
        message = TotalError("A", summary(TOTAL_ROW, 4), rangeA, columnsA, tableA(2))
    End If

    If message = "" Then message = TotalError("B", summary(TOTAL_ROW, 5), rangeB, columnsB, tableB(2))

    If message <> "" Then
        MakeReport = message

        Exit Function
    End If

    Set report = Workbooks.Add(xlWBATWorksheet)

    WriteSheet report, "Summary", summary
    WriteSheet report, MATCHED, CategoryCells(MATCHED, MATCHED_HEADERS, 3, tableA(1), tableB(1), results, settings(3))
    WriteSheet report, SUGGESTED, CategoryCells(SUGGESTED, SUGGESTED_HEADERS, 4, tableA(1), tableB(1), results, _
                                                settings(3))
    WriteSheet report, UNMATCHED, CategoryCells(UNMATCHED, UNMATCHED_HEADERS, 1, tableA(1), tableB(1), results, _
                                                settings(3))
    WriteSheet report, "Skipped", SkippedCells(tableA(2), tableB(2))

    AddAcceptList report.Worksheets(SUGGESTED)

    report.CustomDocumentProperties.Add Name:=REPORT_PROPERTY, LinkToContent:=False, _
                                        Type:=msoPropertyTypeNumber, Value:=1

    report.Worksheets("Summary").Activate

End Function

' The total of the results against every number in the source columns, except in the skipped
' rows and the header cell. It finds the rows by itself, so that a wrong first or last row in
' ReadTable makes the totals differ. In Currency, since a Double would lose the last digits
' of a large total.
Private Function TotalError(ByVal side As String, ByVal reportTotal As Currency, ByVal source As Range, _
                            ByVal columns As Variant, ByVal skipped As Variant) As String

    Dim skippedRows As Object
    Dim amountCells As Range
    Dim cellValues As Variant
    Dim headerRow As Long
    Dim place As Long
    Dim rowIndex As Long
    Dim sourceTotal As Currency

    Set skippedRows = CreateObject("Scripting.Dictionary")

    For rowIndex = 1 To RowCountOf(skipped)

        ' which row is the header is worked out here, not taken from ReadTable
        If skipped(rowIndex, 3) <> svcReconcileInput.READ_AS_HEADER Then
            skippedRows(CLng(skipped(rowIndex, 1))) = True
        End If

    Next rowIndex

    headerRow = source.Row

    If source.Rows.Count = source.Worksheet.Rows.Count Then headerRow = source.Worksheet.UsedRange.Row

    ' left out like a skipped row
    skippedRows(headerRow) = True

    For place = IIf(columns(0) > 0, 0, 1) To IIf(columns(0) > 0, 0, 2)

        Set amountCells = Nothing

        If columns(place) > 0 Then Set amountCells = coreRange.UsedCells(source.Columns(columns(place)))

        If Not amountCells Is Nothing Then
            cellValues = coreRange.RawValuesOf(amountCells)

            For rowIndex = 1 To UBound(cellValues, 1)

                If VarType(cellValues(rowIndex, 1)) = vbDouble Then

                    If Not skippedRows.Exists(amountCells.Row + rowIndex - 1) Then
                        sourceTotal = sourceTotal + IIf(place = 2, -1, 1) * CCur(cellValues(rowIndex, 1))
                    End If

                End If

            Next rowIndex

        End If

    Next place

    If reportTotal <> sourceTotal Then
        TotalError = "Side " & side & ": the report adds up to " & reportTotal & ", the source cells to " & _
                     sourceTotal & ". No report was made."
    End If

End Function

Private Function SummaryCells(ByRef tableA As Variant, ByRef tableB As Variant, ByRef results As Variant, _
                              ByRef settings As Variant) As Variant

    Dim cellValues() As Variant
    Dim totals(1 To TOTAL_ROW, 1 To 2) As Currency
    Dim countedRows As Object
    Dim rowKey As String
    Dim amount As Currency
    Dim resultIndex As Long
    Dim summaryRow As Long
    Dim sideIndex As Long

    ReDim cellValues(1 To NEVER_ROW, 1 To 5)

    PutRow cellValues, 1, Split(SUMMARY_HEADERS, "|")
    PutRow cellValues, 2, Array(MATCHED, 0, 0)
    PutRow cellValues, 3, Array(SUGGESTED, 0, 0)
    PutRow cellValues, 4, Array(UNMATCHED, 0, 0)
    PutRow cellValues, TOTAL_ROW, Array("Total", 0, 0)
    PutRow cellValues, SKIPPED_ROW, Array("Skipped", RowCountOf(tableA(2)), RowCountOf(tableB(2)))

    PutRow cellValues, 8, Array("Setting", "Value")
    PutRow cellValues, 9, Array("Amount tolerance", settings(0))
    PutRow cellValues, 10, Array("Date tolerance (days)", settings(1))
    PutRow cellValues, 11, Array("Largest group (rows)", settings(2))
    PutRow cellValues, SIGNS_ROW, Array("Signs", IIf(settings(3), "Opposite: B is compared with its signs turned", _
                                                     "Same"))
    PutRow cellValues, 13, Array("Group tries per row", settings(4))
    PutRow cellValues, 14, Array("Group tries in all", settings(5))

    PutRow cellValues, 16, Array("Warning", "Rows in A", "Rows in B")
    PutRow cellValues, DATES_ROW, Array("Dates that could not be read", tableA(3), tableB(3))
    PutRow cellValues, CUT_ROW, Array("Search for groups not finished", 0, 0)
    PutRow cellValues, NEVER_ROW, Array("Not searched for groups", 0, 0)

    Set countedRows = CreateObject("Scripting.Dictionary")

    For resultIndex = 1 To RowCountOf(results)
        sideIndex = IIf(results(resultIndex, 3) = "A", 1, 2)

        Select Case results(resultIndex, 1)
            Case MATCHED
                summaryRow = 2

            Case SUGGESTED
                summaryRow = 3

            Case UNMATCHED
                summaryRow = 4

            Case Else
                summaryRow = IIf(results(resultIndex, 6) Like "Not searched*", NEVER_ROW, CUT_ROW)
        End Select

        ' a row in several suggestions counts once
        rowKey = summaryRow & "|" & sideIndex & "|" & results(resultIndex, 4)

        If Not countedRows.Exists(rowKey) Then
            countedRows.Add rowKey, True

            cellValues(summaryRow, sideIndex + 1) = cellValues(summaryRow, sideIndex + 1) + 1

            If summaryRow < TOTAL_ROW Then
                cellValues(TOTAL_ROW, sideIndex + 1) = cellValues(TOTAL_ROW, sideIndex + 1) + 1

                If sideIndex = 1 Then
                    amount = tableA(1)(results(resultIndex, 4), 2)
                Else
                    amount = tableB(1)(results(resultIndex, 4), 2)
                End If

                totals(summaryRow, sideIndex) = totals(summaryRow, sideIndex) + amount
                totals(TOTAL_ROW, sideIndex) = totals(TOTAL_ROW, sideIndex) + amount
            End If

        End If

    Next resultIndex

    For summaryRow = 2 To TOTAL_ROW

        For sideIndex = 1 To 2
            cellValues(summaryRow, sideIndex + 3) = totals(summaryRow, sideIndex)
        Next sideIndex

    Next summaryRow

    SummaryCells = cellValues

End Function

' The header row and the rows of one category. sideColumn: where Side is; the id and the rule
' come before it in Matched and Suggested.
Private Function CategoryCells(ByVal category As String, ByVal headers As String, ByVal sideColumn As Long, _
                               ByRef rowsA As Variant, ByRef rowsB As Variant, ByRef results As Variant, _
                               ByVal oppositeSigns As Boolean) As Variant

    Dim cellValues() As Variant
    Dim differences As Variant
    Dim warnings As Object
    Dim resultIndex As Long
    Dim rowCount As Long
    Dim rowIndex As Long
    Dim rowKey As String

    Set warnings = CreateObject("Scripting.Dictionary")

    For resultIndex = 1 To RowCountOf(results)

        If results(resultIndex, 1) = category Then
            rowCount = rowCount + 1

        ElseIf results(resultIndex, 1) = "Warning" Then
            warnings(results(resultIndex, 3) & results(resultIndex, 4)) = results(resultIndex, 6)
        End If

    Next resultIndex

    ReDim cellValues(1 To rowCount + 1, 1 To UBound(Split(headers, "|")) + 1)

    PutRow cellValues, 1, Split(headers, "|")

    If category <> UNMATCHED And rowCount > 0 Then differences = DifferencesOf(rowsA, rowsB, results, oppositeSigns)

    rowIndex = 1

    For resultIndex = 1 To RowCountOf(results)

        If results(resultIndex, 1) = category Then
            rowIndex = rowIndex + 1

            If results(resultIndex, 3) = "A" Then
                PutSource cellValues, rowIndex, sideColumn, "A", rowsA, results(resultIndex, 4)
            Else
                PutSource cellValues, rowIndex, sideColumn, "B", rowsB, results(resultIndex, 4)
            End If

            rowKey = results(resultIndex, 3) & results(resultIndex, 4)

            If category = UNMATCHED Then
                cellValues(rowIndex, 7) = results(resultIndex, 6)

                If warnings.Exists(rowKey) Then
                    cellValues(rowIndex, 7) = cellValues(rowIndex, 7) & _
                                              IIf(cellValues(rowIndex, 7) = "", "", ". ") & warnings(rowKey)
                End If

            Else
                cellValues(rowIndex, sideColumn - 2) = results(resultIndex, 2)
                cellValues(rowIndex, sideColumn - 1) = results(resultIndex, 5)
                cellValues(rowIndex, sideColumn + 6) = differences(results(resultIndex, 2), 1)
                cellValues(rowIndex, sideColumn + 7) = differences(results(resultIndex, 2), 2)

                ' ApplyDecisions needs it if the row goes to Unmatched
                If warnings.Exists(rowKey) Then
                    cellValues(rowIndex, sideColumn - 1) = results(resultIndex, 5) & ". " & warnings(rowKey)
                End If
            End If

        End If

    Next resultIndex

    CategoryCells = cellValues

End Function

' For each id: the amounts of A less those of B (plus them for opposite signs), and the most
' whole days between its single row, which the engine puts first, and any other; Null
' without all the dates.
Private Function DifferencesOf(ByRef rowsA As Variant, ByRef rowsB As Variant, ByRef results As Variant, _
                               ByVal oppositeSigns As Boolean) As Variant

    Dim differences() As Variant
    Dim resultIndex As Long
    Dim id As Long
    Dim lastId As Long
    Dim amount As Currency
    Dim total As Currency
    Dim serial As Variant
    Dim firstSerial As Variant

    ReDim differences(1 To UBound(results, 1), 1 To 2)

    For resultIndex = 1 To UBound(results, 1)

        If Not IsEmpty(results(resultIndex, 2)) Then
            id = results(resultIndex, 2)

            If results(resultIndex, 3) = "A" Then
                amount = rowsA(results(resultIndex, 4), 2)
                serial = rowsA(results(resultIndex, 4), 3)

            Else
                amount = IIf(oppositeSigns, 1, -1) * rowsB(results(resultIndex, 4), 2)
                serial = rowsB(results(resultIndex, 4), 3)
            End If

            If id <> lastId Then
                lastId = id
                total = 0
                firstSerial = serial
                differences(id, 2) = 0
            End If

            total = total + amount
            differences(id, 1) = CDbl(total)

            If IsEmpty(serial) Or IsEmpty(firstSerial) Then
                differences(id, 2) = Null

            ElseIf Abs(Int(serial) - Int(firstSerial)) > differences(id, 2) Then
                differences(id, 2) = Abs(Int(serial) - Int(firstSerial))
            End If

        End If

    Next resultIndex

    DifferencesOf = differences

End Function

Private Function SkippedCells(ByRef skippedA As Variant, ByRef skippedB As Variant) As Variant

    Dim cellValues() As Variant
    Dim rowIndex As Long
    Dim countA As Long

    countA = RowCountOf(skippedA)

    ReDim cellValues(1 To countA + RowCountOf(skippedB) + 1, 1 To 4)

    PutRow cellValues, 1, Array("Side", "Row", "Value", "Reason")

    For rowIndex = 1 To countA
        PutRow cellValues, rowIndex + 1, Array("A", skippedA(rowIndex, 1), KeptText(skippedA(rowIndex, 2)), _
                                               skippedA(rowIndex, 3))
    Next rowIndex

    For rowIndex = 1 To RowCountOf(skippedB)
        PutRow cellValues, countA + rowIndex + 1, Array("B", skippedB(rowIndex, 1), KeptText(skippedB(rowIndex, 2)), _
                                                        skippedB(rowIndex, 3))
    Next rowIndex

    SkippedCells = cellValues

End Function

' Side, Row, Date, Amount, Reference and Description, from sideColumn on. A Currency value
' would bring its own cell format.
Private Sub PutSource(ByRef cellValues() As Variant, ByVal rowIndex As Long, ByVal sideColumn As Long, _
                      ByVal side As String, ByRef tableRows As Variant, ByVal tableIndex As Long)

    cellValues(rowIndex, sideColumn) = side
    cellValues(rowIndex, sideColumn + 1) = tableRows(tableIndex, 1)
    cellValues(rowIndex, sideColumn + 2) = tableRows(tableIndex, 3)
    cellValues(rowIndex, sideColumn + 3) = CDbl(tableRows(tableIndex, 2))
    cellValues(rowIndex, sideColumn + 4) = TextOf(tableRows(tableIndex, 4))
    cellValues(rowIndex, sideColumn + 5) = TextOf(tableRows(tableIndex, 5))

End Sub

' As text, since a cell formatted as Text shows a number of 12 digits as 1.23457E+11.
Public Function TextOf(ByVal cellValue As Variant) As Variant

    If IsError(cellValue) Or IsEmpty(cellValue) Then
        TextOf = cellValue
    Else
        TextOf = KeptText(CStr(cellValue))
    End If

End Function

' The value as it must be written to a column formatted as Text to stay as it is.
Private Function KeptText(ByVal cellValue As Variant) As Variant

    KeptText = cellValue

    If VarType(cellValue) = vbString Then

        If Left$(cellValue, 1) = "'" Then KeptText = "'" & cellValue
    End If

End Function

Private Sub PutRow(ByRef cellValues() As Variant, ByVal rowIndex As Long, ByVal rowValues As Variant)

    Dim columnIndex As Long

    For columnIndex = 0 To UBound(rowValues)
        cellValues(rowIndex, columnIndex + 1) = rowValues(columnIndex)
    Next columnIndex

End Sub

Private Function RowCountOf(ByRef tableRows As Variant) As Long

    If IsArray(tableRows) Then RowCountOf = UBound(tableRows, 1)

End Function

' The columns get their formats first, from the headers: Text keeps "=1+1" and "007" as they are.
Private Sub WriteSheet(ByVal report As Workbook, ByVal sheetName As String, ByRef cellValues As Variant)

    Dim reportSheet As Worksheet
    Dim columnIndex As Long

    If sheetName = "Summary" Then
        Set reportSheet = report.Worksheets(1)
    Else
        Set reportSheet = report.Worksheets.Add(After:=report.Worksheets(report.Worksheets.Count))
    End If

    reportSheet.Name = sheetName

    For columnIndex = 1 To UBound(cellValues, 2)
        FormatColumn reportSheet.Columns(columnIndex), cellValues(1, columnIndex)
    Next columnIndex

    With reportSheet.Range("A1").Resize(UBound(cellValues, 1), UBound(cellValues, 2))
        .Value2 = cellValues
        .Rows(1).Font.Bold = True
        .Columns.AutoFit
    End With

End Sub

Public Sub FormatColumn(ByVal target As Range, ByVal header As String)

    Select Case header
        Case "Reference", "Description", "Value"
            target.NumberFormat = "@"

        Case "Date"
            target.NumberFormat = "yyyy-mm-dd"

        Case "Amount", "Amount difference", "Total of A", "Total of B"
            target.NumberFormat = "#,##0.00##"
    End Select

End Sub

Private Sub AddAcceptList(ByVal suggestedSheet As Worksheet)

    Dim lastRow As Long

    lastRow = suggestedSheet.UsedRange.Rows.Count

    If lastRow > 1 Then suggestedSheet.Range("A2:A" & lastRow).Validation.Add Type:=xlValidateList, Formula1:="Yes"

End Sub
