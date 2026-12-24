Attribute VB_Name = "svcReconcileDecisions"
'==============================================================================
' svcReconcileDecisions - applies what the user typed in the Accept column of a
' report. The report can be edited by hand, so it is checked first; the new state
' is worked out and checked in memory, and what was written is read and checked
' again. If anything fails, the old contents are put back.
'
' Rows are only added under Matched and Unmatched and deleted from Suggested, so
' that the user's own fills and notes stay beside their rows.
'==============================================================================
Option Explicit
Option Private Module

' The category of a row is its row in Summary.
Private Const GONE As Long = 0
Private Const IN_MATCHED As Long = 2
Private Const IN_SUGGESTED As Long = 3
Private Const IN_UNMATCHED As Long = 4

Private Const FIGURE_CELLS As String = "B2:E5"
Private Const RULE_BY_USER As String = "Accepted by user"
Private Const UNCHANGED As String = " Nothing was changed."
Private Const MOST_NAMED As Long = 10

Private Type CategorySheet
    sheet As Worksheet
    headers As Variant              ' 0-based
    sideColumn As Long              ' in Matched and Suggested the id is two columns before it
    cellValues As Variant           ' the used cells from A1 on, the user's own columns too
    lastRow As Long                 ' the last one that holds anything
End Type

Private Type ReportRow
    category As Long
    origin As Long                  ' the category of the sheet it was read from
    sheetRow As Long
    id As Long                      ' 0 in Unmatched
    side As Long                    ' 1 = A, 2 = B
    sourceRow As Long
    rowKey As String                ' side and source row
    amount As Currency
    difference As Double
End Type

Private Type ReportState
    summarySheet As Worksheet
    oldFigures As Variant
    oppositeSigns As Boolean
    sheets(IN_MATCHED To IN_UNMATCHED) As CategorySheet
    rows() As ReportRow
    rowCount As Long

    ' what PutBack needs
    writing As Boolean
    addedMatched As Range
    addedUnmatched As Range
    oldFormulas As Variant          ' of Suggested
    deletedRuns As Collection       ' Array(first row, last row), from the bottom up
End Type

Public Function IsReport(ByVal book As Workbook) As Boolean

    On Error GoTo Failed

    IsReport = (book.CustomDocumentProperties(svcReconcileReport.REPORT_PROPERTY).Value = 1)

Failed:

End Function

' "" when done, otherwise why nothing changed.
Public Function ApplyDecisions(ByVal report As Workbook) As String

    Dim state As ReportState
    Dim message As String
    Dim cancelKey As Long
    Dim screenUpdating As Boolean
    Dim eventsEnabled As Boolean

    On Error GoTo Failed

    cancelKey = Application.EnableCancelKey
    screenUpdating = Application.ScreenUpdating
    eventsEnabled = Application.EnableEvents

    ' not coreAppState.PauseScreen: setting Calculation marks the user's workbooks as changed
    Application.EnableCancelKey = xlDisabled
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    If IsReport(report) Then
        message = Decide(report, state)
    Else
        message = "This workbook is not a report of Reconciler."
    End If

CleanUp:

    ' each step is tried, whatever became of the one before
    On Error Resume Next

    Application.EnableEvents = eventsEnabled
    Application.ScreenUpdating = screenUpdating
    Application.EnableCancelKey = cancelKey

    ApplyDecisions = message

    Exit Function

Failed:
    message = "The decisions could not be applied: " & Err.Description & IIf(Right$(Err.Description, 1) = ".", "", ".")

    Resume Restore

Restore:
    On Error GoTo NotRestored

    If state.writing Then
        PutBack state
        message = message & " The report is as it was."

    Else
        message = message & UNCHANGED
    End If

    GoTo CleanUp

NotRestored:
    message = message & " Its old contents could not be put back either (" & Err.Description & _
              "). Do not use or save this report."

    Resume CleanUp

End Function

' "" or why nothing changed; raises an error when writing fails.
Private Function Decide(ByVal report As Workbook, ByRef state As ReportState) As String

    Dim accepted As Object
    Dim acceptedRows As Object
    Dim message As String
    Dim figures As Variant

    message = ReadReport(report, state)

    If message = "" Then message = StateError(state, figures)

    If message <> "" Then
        Decide = message & UNCHANGED

        Exit Function
    End If

    Set accepted = AcceptedIds(state)

    If accepted.Count = 0 Then
        Decide = "Type Yes in the Accept column first."

        Exit Function
    End If

    Set acceptedRows = CreateObject("Scripting.Dictionary")

    message = ConflictError(state, accepted, acceptedRows)

    If message = "" Then
        MoveRows state, accepted, acceptedRows
        message = StateError(state, figures)
    End If

    If message = "" Then
        WriteState report, state, figures
    Else
        Decide = message & UNCHANGED
    End If

End Function

' ---------------------------------------------------------------- reading and checking

' "" or what is wrong with the report.
Private Function ReadReport(ByVal report As Workbook, ByRef state As ReportState) As String

    Dim message As String
    Dim category As Long

    message = ReadSummary(report, state)

    ReDim state.rows(1 To 1)

    For category = IN_MATCHED To IN_UNMATCHED

        If message = "" Then message = ReadCategory(report, state, category)
    Next category

    ReadReport = message

End Function

Private Function ReadSummary(ByVal report As Workbook, ByRef state As ReportState) As String

    Dim labels As Variant
    Dim cellValues As Variant
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim message As String

    message = FindSheet(report, "Summary", state.summarySheet)

    If message = "" Then
        message = HeaderError(state.summarySheet, Split(svcReconcileReport.SUMMARY_HEADERS, "|"))
    End If

    If message <> "" Then
        ReadSummary = message

        Exit Function
    End If

    cellValues = state.summarySheet.Range("A1:E" & svcReconcileReport.SIGNS_ROW).Value2
    labels = Array(svcReconcileReport.MATCHED, svcReconcileReport.SUGGESTED, svcReconcileReport.UNMATCHED, "Total")

    For rowIndex = IN_MATCHED To svcReconcileReport.TOTAL_ROW

        If Not IsText(cellValues(rowIndex, 1), labels(rowIndex - IN_MATCHED)) Then
            message = labels(rowIndex - IN_MATCHED)
        End If

    Next rowIndex

    For columnIndex = 2 To 5

        If VarType(cellValues(svcReconcileReport.TOTAL_ROW, columnIndex)) <> vbDouble Then message = "Total"
    Next columnIndex

    If Not IsText(cellValues(svcReconcileReport.SIGNS_ROW, 1), "Signs") Then
        message = "Signs"

    ElseIf VarType(cellValues(svcReconcileReport.SIGNS_ROW, 2)) <> vbString Then
        message = "Signs"

    ElseIf cellValues(svcReconcileReport.SIGNS_ROW, 2) Like "Opposite*" Then
        state.oppositeSigns = True

    ElseIf cellValues(svcReconcileReport.SIGNS_ROW, 2) <> "Same" Then
        message = "Signs"
    End If

    If message <> "" Then
        ReadSummary = "Summary: the row " & message & " is not as Reconciler wrote it."
    End If

    state.oldFigures = state.summarySheet.Range(FIGURE_CELLS).Value2

End Function

Private Function ReadCategory(ByVal report As Workbook, ByRef state As ReportState, ByVal category As Long) As String

    Dim sheetName As String
    Dim headers As String
    Dim message As String
    Dim used As Range
    Dim columnCount As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim ownCells As Boolean

    Select Case category
        Case IN_MATCHED
            sheetName = svcReconcileReport.MATCHED
            headers = svcReconcileReport.MATCHED_HEADERS

        Case IN_SUGGESTED
            sheetName = svcReconcileReport.SUGGESTED
            headers = svcReconcileReport.SUGGESTED_HEADERS

        Case Else
            sheetName = svcReconcileReport.UNMATCHED
            headers = svcReconcileReport.UNMATCHED_HEADERS
    End Select

    With state.sheets(category)
        message = FindSheet(report, sheetName, .sheet)

        .headers = Split(headers, "|")
        .sideColumn = Application.Match("Side", .headers, 0)

        If message = "" Then message = HeaderError(.sheet, .headers)

        If message <> "" Then
            ReadCategory = message

            Exit Function
        End If

        ' hidden rows are read like the others
        Set used = .sheet.UsedRange
        .cellValues = .sheet.Range("A1", used.Cells(used.Rows.Count, used.Columns.Count)).Value2
        .lastRow = 1

        columnCount = UBound(.headers) + 1

        ReDim Preserve state.rows(1 To state.rowCount + UBound(.cellValues, 1))

        For rowIndex = 2 To UBound(.cellValues, 1)
            ownCells = False

            For columnIndex = 1 To UBound(.cellValues, 2)

                If Not IsEmpty(.cellValues(rowIndex, columnIndex)) Then
                    .lastRow = rowIndex

                    If columnIndex <= columnCount Then ownCells = True
                End If

            Next columnIndex

            If ownCells Then
                state.rowCount = state.rowCount + 1
                state.rows(state.rowCount).category = category
                state.rows(state.rowCount).origin = category
                state.rows(state.rowCount).sheetRow = rowIndex

                message = ReadRow(state.sheets(category), state.rows(state.rowCount))

                If message <> "" Then
                    ReadCategory = sheetName & ", row " & rowIndex & ": " & message

                    Exit Function
                End If

            End If

        Next rowIndex

    End With

End Function

Private Function ReadRow(ByRef source As CategorySheet, ByRef row As ReportRow) As String

    Dim sideColumn As Long
    Dim sheetRow As Long

    sideColumn = source.sideColumn
    sheetRow = row.sheetRow

    If row.category <> IN_UNMATCHED Then

        If Not IsWholeNumber(source.cellValues(sheetRow, sideColumn - 2)) Then
            ReadRow = "there is no number in " & source.headers(sideColumn - 3) & "."

            Exit Function
        End If

        If VarType(source.cellValues(sheetRow, sideColumn + 6)) <> vbDouble Then
            ReadRow = "Amount difference is not a number."

            Exit Function
        End If

        row.id = source.cellValues(sheetRow, sideColumn - 2)
        row.difference = source.cellValues(sheetRow, sideColumn + 6)
    End If

    If IsText(source.cellValues(sheetRow, sideColumn), "A") Then
        row.side = 1

    ElseIf IsText(source.cellValues(sheetRow, sideColumn), "B") Then
        row.side = 2

    Else
        ReadRow = "Side is not A or B."

        Exit Function
    End If

    If Not IsWholeNumber(source.cellValues(sheetRow, sideColumn + 1)) Then
        ReadRow = "Row is not a row number."

        Exit Function
    End If

    If VarType(source.cellValues(sheetRow, sideColumn + 3)) <> vbDouble Then
        ReadRow = "Amount is not a number."

        Exit Function
    End If

    row.sourceRow = source.cellValues(sheetRow, sideColumn + 1)
    row.rowKey = row.side & "|" & row.sourceRow
    row.amount = CCur(source.cellValues(sheetRow, sideColumn + 3))

End Function

' sheet is set when the message is "".
Private Function FindSheet(ByVal report As Workbook, ByVal sheetName As String, ByRef sheet As Worksheet) As String

    Dim candidate As Worksheet

    FindSheet = "The sheet " & sheetName & " is missing."

    For Each candidate In report.Worksheets

        If StrComp(candidate.Name, sheetName, vbTextCompare) = 0 Then
            Set sheet = candidate

            FindSheet = IIf(candidate.ProtectContents, "Unprotect the sheet " & sheetName & " first.", "")
        End If

    Next candidate

End Function

Private Function HeaderError(ByVal sheet As Worksheet, ByVal headers As Variant) As String

    Dim columnIndex As Long

    For columnIndex = 1 To UBound(headers) + 1

        If Not IsText(sheet.Cells(1, columnIndex).Value2, headers(columnIndex - 1)) Then
            HeaderError = sheet.Name & ": """ & headers(columnIndex - 1) & """ is not at the top of column " & _
                          Split(sheet.Cells(1, columnIndex).Address, "$")(1) & "."

            Exit Function
        End If

    Next columnIndex

End Function

' A cell can hold an error value, which cannot be compared.
Private Function IsText(ByVal cellValue As Variant, ByVal wanted As String) As Boolean

    If VarType(cellValue) = vbString Then IsText = (cellValue = wanted)

End Function

Private Function IsWholeNumber(ByVal cellValue As Variant) As Boolean

    If VarType(cellValue) = vbDouble Then

        If cellValue >= 1 And cellValue <= 2147483647 Then IsWholeNumber = (cellValue = Int(cellValue))
    End If

End Function

' "" when every row is in one category, every number has both sides and its Amount difference,
' and each side has the rows and the total that Summary gives. figures: Summary's FIGURE_CELLS.
Private Function StateError(ByRef state As ReportState, ByRef figures As Variant) As String

    Dim firstRows As Object
    Dim numbers As Object
    Dim numberedRows As Object
    Dim sums() As Currency
    Dim sidesSeen() As Long
    Dim categories() As Long
    Dim totals(IN_MATCHED To 5, 1 To 2) As Currency
    Dim cellValues(1 To 4, 1 To 4) As Variant
    Dim rowIndex As Long
    Dim firstRow As Long
    Dim place As Long
    Dim category As Long
    Dim side As Long

    Set firstRows = CreateObject("Scripting.Dictionary")
    Set numbers = CreateObject("Scripting.Dictionary")
    Set numberedRows = CreateObject("Scripting.Dictionary")

    ReDim sums(0 To state.rowCount)
    ReDim sidesSeen(0 To state.rowCount)
    ReDim categories(0 To state.rowCount)

    For rowIndex = 1 To state.rowCount

        With state.rows(rowIndex)

            If .category = IN_MATCHED Or .category = IN_SUGGESTED Then

                If numberedRows.Exists(.id & "|" & .rowKey) Then
                    StateError = CategoryName(.category) & ": number " & .id & " holds a row twice."

                    Exit Function
                End If

                numberedRows.Add .id & "|" & .rowKey, True

                If Not numbers.Exists(.id) Then
                    numbers.Add .id, numbers.Count + 1
                    categories(numbers.Count) = .category
                End If

                place = numbers(.id)

                If categories(place) <> .category Then
                    StateError = "Number " & .id & " is in both Matched and Suggested."

                    Exit Function
                End If

                sums(place) = sums(place) + IIf(.side = 2 And Not state.oppositeSigns, -1, 1) * .amount
                sidesSeen(place) = sidesSeen(place) Or .side
            End If

            If .category <> GONE Then

                If firstRows.Exists(.rowKey) Then
                    firstRow = firstRows(.rowKey)

                    If .category <> IN_SUGGESTED Or state.rows(firstRow).category <> IN_SUGGESTED Then
                        StateError = SideAndRow(state.rows(rowIndex)) & " is in the report twice."

                        Exit Function
                    End If

                    If .amount <> state.rows(firstRow).amount Then
                        StateError = SideAndRow(state.rows(rowIndex)) & " has two amounts in Suggested."

                        Exit Function
                    End If

                Else
                    firstRows.Add .rowKey, rowIndex

                    cellValues(.category - 1, .side) = cellValues(.category - 1, .side) + 1
                    cellValues(4, .side) = cellValues(4, .side) + 1
                    totals(.category, .side) = totals(.category, .side) + .amount
                    totals(5, .side) = totals(5, .side) + .amount
                End If

            End If

        End With

    Next rowIndex

    For rowIndex = 1 To state.rowCount

        With state.rows(rowIndex)

            If .category = IN_MATCHED Or .category = IN_SUGGESTED Then
                place = numbers(.id)

                If sidesSeen(place) <> 3 Then
                    StateError = CategoryName(.category) & ": number " & .id & " has rows of one side only."

                    Exit Function
                End If

                If CDbl(sums(place)) <> .difference Then
                    StateError = CategoryName(.category) & ": the amounts of number " & .id & _
                                 " do not give its Amount difference."

                    Exit Function
                End If

            End If

        End With

    Next rowIndex

    For side = 1 To 2

        For category = IN_MATCHED To 5

            ' a cell keeps a Double
            cellValues(category - 1, side) = CLng(cellValues(category - 1, side))
            cellValues(category - 1, side + 2) = CDbl(totals(category, side))
        Next category

        If cellValues(4, side) <> state.oldFigures(4, side) Or _
           cellValues(4, side + 2) <> state.oldFigures(4, side + 2) Then

            StateError = "Side " & Mid$("AB", side, 1) & ": the report holds " & cellValues(4, side) & _
                         " rows that add up to " & totals(5, side) & ", Summary says " & state.oldFigures(4, side) & _
                         " rows and " & state.oldFigures(4, side + 2) & "."

            Exit Function
        End If

    Next side

    figures = cellValues

End Function

Private Function CategoryName(ByVal category As Long) As String

    CategoryName = IIf(category = IN_MATCHED, svcReconcileReport.MATCHED, svcReconcileReport.SUGGESTED)

End Function

Private Function SideAndRow(ByRef row As ReportRow) As String

    SideAndRow = "Side " & Mid$("AB", row.side, 1) & ", row " & row.sourceRow

End Function

' ---------------------------------------------------------------- the new state

' The numbers with Yes beside any of their rows.
Private Function AcceptedIds(ByRef state As ReportState) As Object

    Dim accepted As Object
    Dim cellValue As Variant
    Dim rowIndex As Long

    Set accepted = CreateObject("Scripting.Dictionary")

    For rowIndex = 1 To state.rowCount

        If state.rows(rowIndex).category = IN_SUGGESTED Then
            cellValue = state.sheets(IN_SUGGESTED).cellValues(state.rows(rowIndex).sheetRow, 1)

            If VarType(cellValue) = vbString Then

                If LCase$(Trim$(Replace(cellValue, ChrW$(160), " "))) = "yes" Then
                    accepted(state.rows(rowIndex).id) = True
                End If

            End If

        End If

    Next rowIndex

    Set AcceptedIds = accepted

End Function

' Highlights the accepted suggestions that share a row and names them; "" when there are none.
' acceptedRows gets the rows of the accepted suggestions.
Private Function ConflictError(ByRef state As ReportState, ByVal accepted As Object, _
                               ByVal acceptedRows As Object) As String

    Dim conflicts As Object
    Dim names As String
    Dim id As Variant
    Dim rowIndex As Long
    Dim named As Long

    Set conflicts = CreateObject("Scripting.Dictionary")

    For rowIndex = 1 To state.rowCount

        With state.rows(rowIndex)

            If .category = IN_SUGGESTED And accepted.Exists(.id) Then

                If acceptedRows.Exists(.rowKey) Then
                    conflicts(acceptedRows(.rowKey)) = True
                    conflicts(.id) = True

                Else
                    acceptedRows.Add .rowKey, .id
                End If

            End If

        End With

    Next rowIndex

    If conflicts.Count = 0 Then Exit Function

    ClearHighlight state.sheets(IN_SUGGESTED)

    For rowIndex = 1 To state.rowCount

        If state.rows(rowIndex).category = IN_SUGGESTED And conflicts.Exists(state.rows(rowIndex).id) Then
            OwnCells(state.sheets(IN_SUGGESTED), state.rows(rowIndex).sheetRow).Interior.Color = _
                coreRange.HIGHLIGHT_COLOR
        End If

    Next rowIndex

    For Each id In conflicts.Keys
        named = named + 1

        If named <= MOST_NAMED Then names = names & IIf(names = "", "", ", ") & id
    Next id

    If named > MOST_NAMED Then names = names & " and " & named - MOST_NAMED & " more"

    ConflictError = "These accepted suggestions share a row: " & names & ". Their rows are highlighted: " & _
                    "leave Yes on one of those that share a row."

End Function

Private Function OwnCells(ByRef target As CategorySheet, ByVal sheetRow As Long) As Range

    Set OwnCells = target.sheet.Cells(sheetRow, 1).Resize(1, UBound(target.headers) + 1)

End Function

' Only rows that are highlighted from the first column to the last: a single cell in this
' color is the user's.
Private Sub ClearHighlight(ByRef suggestedRows As CategorySheet)

    Dim sheetRow As Long

    For sheetRow = 2 To suggestedRows.lastRow

        With OwnCells(suggestedRows, sheetRow).Interior

            If Not IsNull(.Color) Then

                If .Color = coreRange.HIGHLIGHT_COLOR Then .Pattern = xlNone
            End If

        End With

    Next sheetRow

End Sub

' Gives the rows their new categories: accepted, dropped with a rival, or left in no suggestion.
Private Sub MoveRows(ByRef state As ReportState, ByVal accepted As Object, ByVal acceptedRows As Object)

    Dim dropped As Object
    Dim placedRows As Object
    Dim rowIndex As Long

    Set dropped = CreateObject("Scripting.Dictionary")
    Set placedRows = CreateObject("Scripting.Dictionary")

    For rowIndex = 1 To state.rowCount

        With state.rows(rowIndex)

            If .category = IN_SUGGESTED Then

                If accepted.Exists(.id) Then
                    .category = IN_MATCHED
                    placedRows(.rowKey) = True

                ElseIf acceptedRows.Exists(.rowKey) Then
                    dropped(.id) = True
                End If

            End If

        End With

    Next rowIndex

    For rowIndex = 1 To state.rowCount

        With state.rows(rowIndex)

            If .category = IN_SUGGESTED And Not dropped.Exists(.id) Then placedRows(.rowKey) = True
        End With

    Next rowIndex

    For rowIndex = 1 To state.rowCount

        With state.rows(rowIndex)

            If .category = IN_SUGGESTED And dropped.Exists(.id) Then
                .category = IIf(placedRows.Exists(.rowKey), GONE, IN_UNMATCHED)
                placedRows(.rowKey) = True
            End If

        End With

    Next rowIndex

End Sub

' ---------------------------------------------------------------- writing

Private Sub WriteState(ByVal report As Workbook, ByRef state As ReportState, ByVal figures As Variant)

    Dim written As ReportState
    Dim writtenFigures As Variant
    Dim message As String
    Dim category As Long
    Dim rowIndex As Long
    Dim columnIndex As Long

    With state.sheets(IN_SUGGESTED)
        state.oldFormulas = .sheet.Range("A1").Resize(UBound(.cellValues, 1), UBound(.cellValues, 2)).Formula
    End With

    Set state.deletedRuns = New Collection

    ' a block written over filtered rows lands on the wrong ones
    ClearFilters state.summarySheet

    For category = IN_MATCHED To IN_UNMATCHED
        ClearFilters state.sheets(category).sheet
    Next category

    state.writing = True

    AppendRows state, IN_MATCHED, state.addedMatched
    AppendRows state, IN_UNMATCHED, state.addedUnmatched

    state.summarySheet.Range(FIGURE_CELLS).Value2 = figures

    DeleteMovedRows state, state.deletedRuns

    message = ReadReport(report, written)

    If message = "" Then message = StateError(written, writtenFigures)

    If message = "" Then

        For rowIndex = 1 To 4

            For columnIndex = 1 To 4

                If writtenFigures(rowIndex, columnIndex) <> figures(rowIndex, columnIndex) Then
                    message = "the rows were not written as they should be."
                End If

            Next columnIndex

        Next rowIndex

    End If

    If message <> "" Then Err.Raise vbObjectError + 513, , message

    ClearHighlight written.sheets(IN_SUGGESTED)

End Sub

Private Sub ClearFilters(ByVal sheet As Worksheet)

    Dim table As ListObject

    For Each table In sheet.ListObjects

        If Not table.AutoFilter Is Nothing Then

            If table.AutoFilter.FilterMode Then table.AutoFilter.ShowAllData
        End If

    Next table

    ' the sheet's own ShowAllData fails when only the header row is filtered
    If sheet.AutoFilterMode Then

        If sheet.AutoFilter.FilterMode Then sheet.AutoFilter.ShowAllData
    End If

    ' an advanced filter
    If sheet.FilterMode Then sheet.ShowAllData

End Sub

' Writes the rows that left Suggested for this category under its last row. added is set
' before anything is written.
Private Sub AppendRows(ByRef state As ReportState, ByVal category As Long, ByRef added As Range)

    Dim cellValues() As Variant
    Dim sideColumn As Long
    Dim sheetRow As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim rowCount As Long

    For rowIndex = 1 To state.rowCount

        If IsMovedTo(state, rowIndex, category) Then rowCount = rowCount + 1
    Next rowIndex

    If rowCount = 0 Then Exit Sub

    With state.sheets(category)
        sideColumn = .sideColumn

        ReDim cellValues(1 To rowCount, 1 To UBound(.headers) + 1)
    End With

    rowCount = 0

    For rowIndex = 1 To state.rowCount

        If IsMovedTo(state, rowIndex, category) Then
            rowCount = rowCount + 1
            sheetRow = state.rows(rowIndex).sheetRow

            With state.sheets(IN_SUGGESTED)

                ' from Side to Description, and in Matched the two differences
                For columnIndex = 0 To IIf(category = IN_MATCHED, 7, 5)
                    cellValues(rowCount, sideColumn + columnIndex) = .cellValues(sheetRow, .sideColumn + columnIndex)
                Next columnIndex

                For columnIndex = sideColumn + 4 To sideColumn + 5
                    cellValues(rowCount, columnIndex) = svcReconcileReport.TextOf(cellValues(rowCount, columnIndex))
                Next columnIndex

                If category = IN_MATCHED Then
                    cellValues(rowCount, 1) = state.rows(rowIndex).id
                    cellValues(rowCount, 2) = RULE_BY_USER
                Else
                    cellValues(rowCount, 7) = WarningIn(.cellValues(sheetRow, .sideColumn - 1))
                End If

            End With

        End If

    Next rowIndex

    With state.sheets(category)
        Set added = .sheet.Cells(.lastRow + 1, 1).Resize(rowCount, UBound(cellValues, 2))

        added.EntireRow.Hidden = False

        For columnIndex = 1 To UBound(cellValues, 2)
            svcReconcileReport.FormatColumn added.Columns(columnIndex), .headers(columnIndex - 1)
        Next columnIndex
    End With

    added.Value2 = cellValues

    WidenColumns added

End Sub

Private Function IsMovedTo(ByRef state As ReportState, ByVal rowIndex As Long, ByVal category As Long) As Boolean

    IsMovedTo = (state.rows(rowIndex).category = category And state.rows(rowIndex).origin <> category)

End Function

' The warning that the report puts after the reason, as text whatever it begins with.
Private Function WarningIn(ByVal reason As Variant) As Variant

    Dim place As Long

    If VarType(reason) = vbString Then place = InStr(reason, ". ")

    If place > 0 Then WarningIn = "'" & Mid$(reason, place + 2)

End Function

' A date or an amount in a column that is too narrow shows as ####.
Private Sub WidenColumns(ByVal added As Range)

    Dim column As Range
    Dim oldWidth As Double

    For Each column In added.Columns
        oldWidth = column.ColumnWidth

        If oldWidth > 0 Then
            column.AutoFit

            If column.ColumnWidth < oldWidth Then column.ColumnWidth = oldWidth
        End If

    Next column

End Sub

' Run by run and from the bottom up: Excel refuses several areas at once in a table.
Private Sub DeleteMovedRows(ByRef state As ReportState, ByVal deletedRuns As Collection)

    Dim suggestedSheet As Worksheet
    Dim moved() As Boolean
    Dim rowIndex As Long
    Dim firstRow As Long
    Dim lastRow As Long

    Set suggestedSheet = state.sheets(IN_SUGGESTED).sheet

    ReDim moved(1 To state.sheets(IN_SUGGESTED).lastRow)

    For rowIndex = 1 To state.rowCount

        If state.rows(rowIndex).origin = IN_SUGGESTED And state.rows(rowIndex).category <> IN_SUGGESTED Then
            moved(state.rows(rowIndex).sheetRow) = True
        End If

    Next rowIndex

    ' row 1 holds the headers and never moves, so a run always ends above it
    For firstRow = UBound(moved) To 2 Step -1

        If moved(firstRow) Then

            If lastRow = 0 Then lastRow = firstRow

            If Not moved(firstRow - 1) Then
                suggestedSheet.Rows(firstRow & ":" & lastRow).Delete
                deletedRuns.Add Array(firstRow, lastRow)
                lastRow = 0
            End If

        End If

    Next firstRow

End Sub

' Undoes WriteState as far as it went. The deleted rows come back with their contents, not
' with their fills.
Private Sub PutBack(ByRef state As ReportState)

    Dim suggestedSheet As Worksheet
    Dim place As Long
    Dim run As Variant

    If Not state.addedMatched Is Nothing Then state.addedMatched.Value2 = Empty

    If Not state.addedUnmatched Is Nothing Then state.addedUnmatched.Value2 = Empty

    state.summarySheet.Range(FIGURE_CELLS).Value2 = state.oldFigures

    Set suggestedSheet = state.sheets(IN_SUGGESTED).sheet

    ' an insert would paste copied cells
    Application.CutCopyMode = False

    ' the last run deleted is the topmost, so each one finds its old place
    For place = state.deletedRuns.Count To 1 Step -1
        run = state.deletedRuns(place)

        suggestedSheet.Rows(run(0) & ":" & run(1)).Insert CopyOrigin:=xlFormatFromRightOrBelow

        RewriteRows state, run(0), run(1)
    Next place

End Sub

Private Sub RewriteRows(ByRef state As ReportState, ByVal firstRow As Long, ByVal lastRow As Long)

    Dim block As Range
    Dim cellValues() As Variant
    Dim formulaMask() As Boolean
    Dim changed() As Boolean
    Dim oldFormula As String
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim columnCount As Long
    Dim isTextColumn As Boolean

    columnCount = UBound(state.oldFormulas, 2)

    Set block = state.sheets(IN_SUGGESTED).sheet.Cells(firstRow, 1).Resize(lastRow - firstRow + 1, columnCount)

    ReDim cellValues(1 To lastRow - firstRow + 1, 1 To columnCount)
    ReDim formulaMask(1 To lastRow - firstRow + 1, 1 To columnCount)
    ReDim changed(1 To lastRow - firstRow + 1, 1 To columnCount)

    For columnIndex = 1 To columnCount

        If columnIndex <= UBound(state.sheets(IN_SUGGESTED).headers) + 1 Then
            svcReconcileReport.FormatColumn block.Columns(columnIndex), _
                                            state.sheets(IN_SUGGESTED).headers(columnIndex - 1)
        End If

        isTextColumn = (block.Cells(1, columnIndex).NumberFormat = "@")

        For rowIndex = 1 To lastRow - firstRow + 1
            cellValues(rowIndex, columnIndex) = _
                state.sheets(IN_SUGGESTED).cellValues(firstRow + rowIndex - 1, columnIndex)
            oldFormula = state.oldFormulas(firstRow + rowIndex - 1, columnIndex)
            changed(rowIndex, columnIndex) = True

            If isTextColumn Then
                cellValues(rowIndex, columnIndex) = svcReconcileReport.KeptText(cellValues(rowIndex, columnIndex))

            ' a text that begins with "=" is its own formula text
            ElseIf Left$(oldFormula, 1) = "=" And Not IsText(cellValues(rowIndex, columnIndex), oldFormula) Then
                cellValues(rowIndex, columnIndex) = oldFormula
                formulaMask(rowIndex, columnIndex) = True
            End If

        Next rowIndex

    Next columnIndex

    coreRange.WriteCells block, cellValues, changed, formulaMask

End Sub
