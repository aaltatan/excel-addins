Attribute VB_Name = "svcReconcile"
'==============================================================================
' svcReconcile - matches the rows of two tables, from arrays to an array. It
' never reads or writes a sheet.
'
' The rows that match for certain leave first, by reference and then by amount
' and date. A tie is never settled: what is left with a candidate is Suggested,
' the rest is Unmatched.
'
' rowsA / rowsB: 1-based (n, 5) = source row, amount, date serial or Empty,
'                reference, description; Empty when there are no rows
' settings:      0-based (0..5) = amount tolerance, date tolerance, group limit,
'                opposite signs, tries per row, tries in all
' results:       1-based (m, 6) = category, id, side, row index in rowsA/rowsB,
'                rule, note; Empty when both tables are; one Error row, its
'                message in note, when it failed
'==============================================================================
Option Explicit
Option Private Module

Private Const MATCHED As String = "Matched"
Private Const SUGGESTED As String = "Suggested"
Private Const UNMATCHED As String = "Unmatched"
Private Const WARNING_ROW As String = "Warning"
Private Const ERROR_ROW As String = "Error"

Private Const SUGGESTION_LIMIT As Long = 3

Private Type RowTable
    count As Long
    amounts() As Currency
    dated() As Boolean
    days() As Long
    references() As String
    descriptions() As String
    placed() As Boolean             ' in a match or a suggestion
End Type

Private Type Candidate
    rowIndex As Long
    difference As Currency
    daysApart As Double
    similarity As Double            ' -1 until a tie needs it
End Type

Public Function Reconcile(ByVal rowsA As Variant, ByVal rowsB As Variant, ByVal settings As Variant) As Variant

    Dim tableA As RowTable
    Dim tableB As RowTable
    Dim results As Collection
    Dim lastId As Long

    On Error GoTo Failed

    Set results = New Collection

    ReadRows rowsA, False, tableA
    ReadRows rowsB, CBool(settings(3)), tableB

    MatchReferences tableA, tableB, CCur(settings(0)), results, lastId
    MatchAmounts tableA, tableB, CCur(settings(0)), CDbl(settings(1)), results, lastId
    AddUnmatched tableA, tableB, results

    Reconcile = ResultArray(results)

    Exit Function

Failed:
    Set results = New Collection
    results.Add Array(ERROR_ROW, Empty, "", Empty, "", Err.Description)

    Reconcile = ResultArray(results)

End Function

' "" when every row is in one category and the amounts add up to those of the tables.
Public Function ConservationError(ByVal rowsA As Variant, ByVal rowsB As Variant, ByVal results As Variant) As String

    On Error GoTo Failed

    If IsArray(results) Then

        If results(1, 1) = ERROR_ROW Then
            ConservationError = results(1, 6)

            Exit Function
        End If

    End If

    ConservationError = SideError(rowsA, results, "A")

    If ConservationError = "" Then ConservationError = SideError(rowsB, results, "B")

    Exit Function

Failed:
    ConservationError = "The results could not be checked: " & Err.Description

End Function

Private Function SideError(ByRef tableRows As Variant, ByRef results As Variant, ByVal side As String) As String

    Dim categories() As String
    Dim rowCount As Long
    Dim resultIndex As Long
    Dim rowIndex As Long
    Dim category As String
    Dim resultTotal As Currency
    Dim tableTotal As Currency

    If IsArray(tableRows) Then rowCount = UBound(tableRows, 1)

    ReDim categories(0 To rowCount)

    If IsArray(results) Then

        For resultIndex = 1 To UBound(results, 1)
            category = results(resultIndex, 1)

            If results(resultIndex, 3) = side And category <> WARNING_ROW Then
                rowIndex = results(resultIndex, 4)

                If categories(rowIndex) = "" Then
                    categories(rowIndex) = category
                    resultTotal = resultTotal + CCur(tableRows(rowIndex, 2))

                ElseIf category <> SUGGESTED Or categories(rowIndex) <> SUGGESTED Then
                    SideError = "Side " & side & ", row " & tableRows(rowIndex, 1) & " is in the results twice: " & _
                                categories(rowIndex) & " and " & category & "."

                    Exit Function
                End If

            End If

        Next resultIndex

    End If

    For rowIndex = 1 To rowCount

        If categories(rowIndex) = "" Then
            SideError = "Side " & side & ", row " & tableRows(rowIndex, 1) & " is missing from the results."

            Exit Function
        End If

        tableTotal = tableTotal + CCur(tableRows(rowIndex, 2))
    Next rowIndex

    If resultTotal <> tableTotal Then
        SideError = "Side " & side & ": the results add up to " & resultTotal & ", the table to " & tableTotal & "."
    End If

End Function

Private Sub ReadRows(ByRef tableRows As Variant, ByVal oppositeSigns As Boolean, ByRef table As RowTable)

    Dim rowIndex As Long

    If IsArray(tableRows) Then table.count = UBound(tableRows, 1)

    ReDim table.amounts(0 To table.count)
    ReDim table.dated(0 To table.count)
    ReDim table.days(0 To table.count)
    ReDim table.references(0 To table.count)
    ReDim table.descriptions(0 To table.count)
    ReDim table.placed(0 To table.count)

    For rowIndex = 1 To table.count
        table.amounts(rowIndex) = CCur(tableRows(rowIndex, 2))

        If oppositeSigns Then table.amounts(rowIndex) = -table.amounts(rowIndex)

        table.dated(rowIndex) = Not IsEmpty(tableRows(rowIndex, 3))

        ' whole days: the time of day does not count
        If table.dated(rowIndex) Then table.days(rowIndex) = Int(CDbl(tableRows(rowIndex, 3)))

        table.references(rowIndex) = PlainText(tableRows(rowIndex, 4))
        table.descriptions(rowIndex) = PlainText(tableRows(rowIndex, 5))
    Next rowIndex

End Sub

' Trimmed of hard spaces, tabs and line breaks too. An error value is no text: two #N/A
' would otherwise be the same reference.
Private Function PlainText(ByVal cellValue As Variant) As String

    Dim blankCode As Variant

    If IsError(cellValue) Then Exit Function

    PlainText = CStr(cellValue)

    For Each blankCode In Array(9, 10, 13, 160)
        PlainText = Replace(PlainText, ChrW$(blankCode), " ")
    Next blankCode

    PlainText = Trim$(PlainText)

End Function

' Certain: the same reference, amounts within tolerance, and no other such row on either side.
Private Sub MatchReferences(ByRef tableA As RowTable, ByRef tableB As RowTable, ByVal amountTolerance As Currency, _
                            ByVal results As Collection, ByRef lastId As Long)

    Dim rowsByReference As Object
    Dim countsA() As Long
    Dim countsB() As Long
    Dim partners() As Long
    Dim rowA As Long
    Dim rowB As Variant

    ReDim countsA(0 To tableA.count)
    ReDim countsB(0 To tableB.count)
    ReDim partners(0 To tableA.count)

    Set rowsByReference = CreateObject("Scripting.Dictionary")

    For rowB = 1 To tableB.count

        If tableB.references(rowB) <> "" Then

            If Not rowsByReference.Exists(tableB.references(rowB)) Then
                rowsByReference.Add tableB.references(rowB), New Collection
            End If

            rowsByReference(tableB.references(rowB)).Add rowB
        End If

    Next rowB

    For rowA = 1 To tableA.count

        If rowsByReference.Exists(tableA.references(rowA)) Then

            For Each rowB In rowsByReference(tableA.references(rowA))

                If Abs(tableA.amounts(rowA) - tableB.amounts(rowB)) <= amountTolerance Then
                    countsA(rowA) = countsA(rowA) + 1
                    countsB(rowB) = countsB(rowB) + 1
                    partners(rowA) = rowB
                End If

            Next rowB

        End If

    Next rowA

    For rowA = 1 To tableA.count

        If countsA(rowA) = 1 And countsB(partners(rowA)) = 1 Then
            AddPair tableA, tableB, rowA, partners(rowA), MATCHED, "Reference", results, lastId
        End If

    Next rowA

End Sub

' Pairs the rows still left whose amounts and dates are within tolerance. Certain when both
' rows have no other candidate, both have a date and their references do not differ; the
' other pairs are suggested, the closest three for each row of A.
' shortcut: rows of one amount are compared pair by pair (1,000 a side without dates: 9 s),
' order them by date too if real tables hold thousands of one amount.
Private Sub MatchAmounts(ByRef tableA As RowTable, ByRef tableB As RowTable, ByVal amountTolerance As Currency, _
                         ByVal dateTolerance As Double, ByVal results As Collection, ByRef lastId As Long)

    Dim order() As Long
    Dim countsA() As Long
    Dim countsB() As Long
    Dim nearest() As Long
    Dim closest(1 To SUGGESTION_LIMIT) As Candidate
    Dim found As Candidate
    Dim position As Long
    Dim place As Long
    Dim rowA As Long
    Dim rowB As Long
    Dim rule As String

    order = OrderByAmount(tableB)

    ReDim countsA(0 To tableA.count)
    ReDim countsB(0 To tableB.count)
    ReDim nearest(0 To tableA.count, 1 To SUGGESTION_LIMIT)

    For rowA = 1 To tableA.count

        If Not tableA.placed(rowA) Then

            For position = FirstAtLeast(tableB, order, tableA.amounts(rowA) - amountTolerance) To UBound(order)
                rowB = order(position)

                If tableB.amounts(rowB) > tableA.amounts(rowA) + amountTolerance Then Exit For

                If IsCandidate(tableA, tableB, rowA, rowB, dateTolerance) Then
                    countsA(rowA) = countsA(rowA) + 1
                    countsB(rowB) = countsB(rowB) + 1

                    found.rowIndex = rowB
                    found.difference = Abs(tableA.amounts(rowA) - tableB.amounts(rowB))
                    found.daysApart = DaysBetween(tableA, tableB, rowA, rowB)
                    found.similarity = -1

                    InsertCandidate found, closest, countsA(rowA), tableA.descriptions(rowA), tableB
                End If

            Next position

            For place = 1 To SUGGESTION_LIMIT

                If place <= countsA(rowA) Then nearest(rowA, place) = closest(place).rowIndex

            Next place

        End If

    Next rowA

    For rowA = 1 To tableA.count
        rowB = nearest(rowA, 1)

        If countsA(rowA) = 1 And countsB(rowB) = 1 Then

            If PairRule(tableA, tableB, rowA, rowB) = "" Then
                AddPair tableA, tableB, rowA, rowB, MATCHED, "Amount and date", results, lastId
            End If

        End If

    Next rowA

    For rowA = 1 To tableA.count

        If Not tableA.placed(rowA) Then

            For place = 1 To SUGGESTION_LIMIT
                rowB = nearest(rowA, place)

                If rowB = 0 Then Exit For

                rule = PairRule(tableA, tableB, rowA, rowB)

                If rule = "" Then rule = "Several candidates"

                AddPair tableA, tableB, rowA, rowB, SUGGESTED, rule, results, lastId
            Next place

        End If

    Next rowA

End Sub

' The amounts are already known to be within tolerance. Rows left with the same reference are
' ones that tied on it, so they stay candidates whatever their dates.
Private Function IsCandidate(ByRef tableA As RowTable, ByRef tableB As RowTable, ByVal rowA As Long, _
                             ByVal rowB As Long, ByVal dateTolerance As Double) As Boolean

    If Not (tableA.dated(rowA) And tableB.dated(rowB)) Then
        IsCandidate = True

    ElseIf DaysBetween(tableA, tableB, rowA, rowB) <= dateTolerance Then
        IsCandidate = True

    ElseIf tableA.references(rowA) <> "" Then
        IsCandidate = tableA.references(rowA) = tableB.references(rowB)
    End If

End Function

' A missing date comes after every known distance.
Private Function DaysBetween(ByRef tableA As RowTable, ByRef tableB As RowTable, ByVal rowA As Long, _
                             ByVal rowB As Long) As Double

    If tableA.dated(rowA) And tableB.dated(rowB) Then
        DaysBetween = Abs(CDbl(tableA.days(rowA)) - tableB.days(rowB))

    Else
        DaysBetween = 1E+300
    End If

End Function

' What keeps a pair from being certain even when it is the only one; "" for nothing.
Private Function PairRule(ByRef tableA As RowTable, ByRef tableB As RowTable, ByVal rowA As Long, _
                          ByVal rowB As Long) As String

    If Not (tableA.dated(rowA) And tableB.dated(rowB)) Then
        PairRule = "No date"

    ElseIf tableA.references(rowA) <> "" And tableB.references(rowB) <> "" Then

        If tableA.references(rowA) <> tableB.references(rowB) Then PairRule = "Different references"

    End If

End Function

' Puts the candidate in its place among the closest ones; candidateCount counts it too.
Private Sub InsertCandidate(ByRef found As Candidate, ByRef closest() As Candidate, ByVal candidateCount As Long, _
                            ByVal description As String, ByRef tableB As RowTable)

    Dim place As Long

    place = IIf(candidateCount > SUGGESTION_LIMIT, SUGGESTION_LIMIT + 1, candidateCount)

    Do While place > 1

        If Not IsCloser(found, closest(place - 1), place > SUGGESTION_LIMIT, description, tableB) Then Exit Do

        If place <= SUGGESTION_LIMIT Then closest(place) = closest(place - 1)

        place = place - 1
    Loop

    If place <= SUGGESTION_LIMIT Then closest(place) = found

End Sub

' By amount, then days, then description, then row number. With dropIfLess, a similarity
' under the listed one is not worked out: that candidate is not kept.
Private Function IsCloser(ByRef found As Candidate, ByRef listed As Candidate, ByVal dropIfLess As Boolean, _
                          ByVal description As String, ByRef tableB As RowTable) As Boolean

    If found.difference <> listed.difference Then
        IsCloser = found.difference < listed.difference

        Exit Function
    End If

    If found.daysApart <> listed.daysApart Then
        IsCloser = found.daysApart < listed.daysApart

        Exit Function
    End If

    If listed.similarity < 0 Then
        listed.similarity = Similarity(description, tableB.descriptions(listed.rowIndex), 0)
    End If

    If found.similarity < 0 Then
        found.similarity = Similarity(description, tableB.descriptions(found.rowIndex), _
                                      IIf(dropIfLess, listed.similarity, 0))
    End If

    If found.similarity <> listed.similarity Then
        IsCloser = found.similarity > listed.similarity

    Else
        IsCloser = found.rowIndex < listed.rowIndex
    End If

End Function

Private Function Similarity(ByVal firstText As String, ByVal secondText As String, ByVal leastScore As Double) As Double

    Dim firstLetters() As Byte
    Dim secondLetters() As Byte

    firstLetters = firstText
    secondLetters = secondText

    Similarity = coreText.LetterSimilarity(firstLetters, secondLetters, leastScore)

End Function

' The rows not placed yet, from position 1, smallest amount first.
Private Function OrderByAmount(ByRef table As RowTable) As Long()

    Dim order() As Long
    Dim rowIndex As Long
    Dim lastPosition As Long

    ReDim order(0 To table.count)

    For rowIndex = 1 To table.count

        If Not table.placed(rowIndex) Then
            lastPosition = lastPosition + 1
            order(lastPosition) = rowIndex
        End If

    Next rowIndex

    ReDim Preserve order(0 To lastPosition)

    SortByAmount table, order, 1, lastPosition

    OrderByAmount = order

End Function

Private Sub SortByAmount(ByRef table As RowTable, ByRef order() As Long, ByVal first As Long, ByVal last As Long)

    Dim middleAmount As Currency
    Dim low As Long
    Dim high As Long
    Dim held As Long

    If first >= last Then Exit Sub

    middleAmount = table.amounts(order((first + last) \ 2))
    low = first
    high = last

    Do While low <= high

        Do While table.amounts(order(low)) < middleAmount
            low = low + 1
        Loop

        Do While table.amounts(order(high)) > middleAmount
            high = high - 1
        Loop

        If low <= high Then
            held = order(low)
            order(low) = order(high)
            order(high) = held

            low = low + 1
            high = high - 1
        End If

    Loop

    SortByAmount table, order, first, high
    SortByAmount table, order, low, last

End Sub

' The first position in order whose amount is not under leastAmount; one past the end if none.
Private Function FirstAtLeast(ByRef table As RowTable, ByRef order() As Long, ByVal leastAmount As Currency) As Long

    Dim low As Long
    Dim high As Long
    Dim middle As Long

    low = 1
    high = UBound(order) + 1

    Do While low < high
        middle = (low + high) \ 2

        If table.amounts(order(middle)) < leastAmount Then
            low = middle + 1

        Else
            high = middle
        End If

    Loop

    FirstAtLeast = low

End Function

Private Sub AddPair(ByRef tableA As RowTable, ByRef tableB As RowTable, ByVal rowA As Long, ByVal rowB As Long, _
                    ByVal category As String, ByVal rule As String, ByVal results As Collection, ByRef lastId As Long)

    lastId = lastId + 1

    results.Add Array(category, lastId, "A", rowA, rule, "")
    results.Add Array(category, lastId, "B", rowB, rule, "")

    tableA.placed(rowA) = True
    tableB.placed(rowB) = True

End Sub

Private Sub AddUnmatched(ByRef tableA As RowTable, ByRef tableB As RowTable, ByVal results As Collection)

    Dim referencesA As Object
    Dim referencesB As Object

    Set referencesA = UnmatchedReferences(tableA)
    Set referencesB = UnmatchedReferences(tableB)

    AddUnmatchedSide tableA, "A", referencesB, results
    AddUnmatchedSide tableB, "B", referencesA, results

End Sub

Private Function UnmatchedReferences(ByRef table As RowTable) As Object

    Dim references As Object
    Dim rowIndex As Long

    Set references = CreateObject("Scripting.Dictionary")

    For rowIndex = 1 To table.count

        If Not table.placed(rowIndex) And table.references(rowIndex) <> "" Then
            references(table.references(rowIndex)) = True
        End If

    Next rowIndex

    Set UnmatchedReferences = references

End Function

' Two unmatched rows with the same reference always differ in amount: otherwise they would
' have been candidates for each other, and the row of A would have a match or a suggestion.
Private Sub AddUnmatchedSide(ByRef table As RowTable, ByVal side As String, ByVal otherReferences As Object, _
                             ByVal results As Collection)

    Dim rowIndex As Long
    Dim note As String

    For rowIndex = 1 To table.count

        If Not table.placed(rowIndex) Then
            note = IIf(otherReferences.Exists(table.references(rowIndex)), "Same reference, different amount", "")

            results.Add Array(UNMATCHED, Empty, side, rowIndex, "", note)
        End If

    Next rowIndex

End Sub

Private Function ResultArray(ByVal results As Collection) As Variant

    Dim resultRows() As Variant
    Dim resultRow As Variant
    Dim rowIndex As Long
    Dim columnIndex As Long

    If results.Count = 0 Then Exit Function

    ReDim resultRows(1 To results.Count, 1 To 6)

    For Each resultRow In results
        rowIndex = rowIndex + 1

        For columnIndex = 1 To 6
            resultRows(rowIndex, columnIndex) = resultRow(columnIndex - 1)
        Next columnIndex

    Next resultRow

    ResultArray = resultRows

End Function
