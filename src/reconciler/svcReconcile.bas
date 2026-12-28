Attribute VB_Name = "svcReconcile"
'==============================================================================
' svcReconcile - matches the rows of two tables, from arrays to an array. It
' never reads or writes a sheet.
'
' The rows that match for certain leave first, by reference and then by amount
' and date. A tie is never settled: what is left with a candidate is Suggested,
' then what is left with a group of rows that adds up to it. The rest is Unmatched.
'
' rowsA / rowsB: 1-based (n, 5) = source row, amount, date serial or Empty,
'                reference, description; Empty when there are no rows
' settings:      0-based (0..5) = amount tolerance, date tolerance, group limit,
'                opposite signs, tries per row, tries in all
' results:       1-based (m, 6) = category, id, side, row index in rowsA/rowsB,
'                rule, note; Empty when both tables are; one Error row, its
'                message in note, when it failed or Esc stopped it. A Warning
'                row names a row whose groups were not all looked at, or not
'                at all
'==============================================================================
Option Explicit
Option Private Module

Private Const MATCHED As String = "Matched"
Private Const SUGGESTED As String = "Suggested"
Private Const UNMATCHED As String = "Unmatched"
Private Const WARNING_ROW As String = "Warning"
Private Const ERROR_ROW As String = "Error"

Private Const PASSED_OVER As String = "Its amount fitted a row of A in Suggested, but it was not among that row's " & _
                                      "closest three"

Private Const SUGGESTION_LIMIT As Long = 3

' shortcut: a row of A with more candidates gets equally close ones in row order, not by description
' (a comparison takes 0.1 to 0.3 ms); compare each different text once if that order matters.
Private Const MOST_COMPARED As Long = 50

Private Const PROGRESS_EVERY As Double = 0.2     ' seconds
Private Const ESC_PRESSED As Long = 18

' Set by the form on Esc or Cancel while Reconcile runs, and seen in ShowProgress. VBA's own Esc
' stays off (the callers set xlDisabled): it could end the whole macro and leave events off.
Public stopRequested As Boolean

Private lastProgress As Double

Private Type RowTable
    count As Long
    amounts() As Currency
    dated() As Boolean
    days() As Long
    references() As String
    descriptions() As String
    placed() As Boolean             ' in a match or a suggestion
    wasCandidate() As Boolean       ' of B only: for a row of A, by amount and date
End Type

Private Type Candidate
    rowIndex As Long
    difference As Currency
    daysApart As Double
    similarity As Double            ' -1 until a tie needs it, 0 when descriptions are not compared
End Type

Private Type MemberList
    count As Long
    rows() As Long                  ' largest amount first
    sums() As Currency              ' sums(n): the first n amounts added up
    positiveCount As Long
End Type

Public Function Reconcile(ByVal rowsA As Variant, ByVal rowsB As Variant, ByVal settings As Variant) As Variant

    Dim tableA As RowTable
    Dim tableB As RowTable
    Dim results As Collection
    Dim lastId As Long
    Dim triesLeft As Long
    Dim failure As String

    On Error GoTo Failed

    stopRequested = False

    Set results = New Collection

    ReadRows rowsA, False, tableA
    ReadRows rowsB, CBool(settings(3)), tableB

    MatchReferences tableA, tableB, CCur(settings(0)), results, lastId
    MatchAmounts tableA, tableB, CCur(settings(0)), CDbl(settings(1)), results, lastId

    triesLeft = settings(5)

    SuggestGroups tableA, tableB, "A", "One to many", settings, triesLeft, results, lastId
    SuggestGroups tableB, tableA, "B", "Many to one", settings, triesLeft, results, lastId

    AddUnmatched tableA, tableB, results

    Reconcile = ResultArray(results)

    Application.StatusBar = False

    Exit Function

Failed:
    failure = IIf(Err.Number = ESC_PRESSED, "Stopped with Esc.", Err.Description)

    Application.StatusBar = False

    Set results = New Collection
    results.Add Array(ERROR_ROW, Empty, "", Empty, "", failure)

    Reconcile = ResultArray(results)

End Function

' "" when every row is in one category, no suggestion holds a row twice and the amounts add
' up to those of the tables.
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
    Dim suggestedRows As Object
    Dim suggestedRow As String
    Dim rowCount As Long
    Dim resultIndex As Long
    Dim rowIndex As Long
    Dim category As String
    Dim resultTotal As Currency
    Dim tableTotal As Currency

    If IsArray(tableRows) Then rowCount = UBound(tableRows, 1)

    ReDim categories(0 To rowCount)

    Set suggestedRows = CreateObject("Scripting.Dictionary")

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

                If category = SUGGESTED Then
                    suggestedRow = results(resultIndex, 2) & "|" & rowIndex

                    If suggestedRows.Exists(suggestedRow) Then
                        SideError = "Side " & side & ", row " & tableRows(rowIndex, 1) & " is in suggestion " & _
                                    results(resultIndex, 2) & " twice."

                        Exit Function
                    End If

                    suggestedRows.Add suggestedRow, True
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
    ReDim table.wasCandidate(0 To table.count)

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

        ShowProgress "references", rowA, tableA.count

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
' shortcut: rows of one amount are compared pair by pair (without dates 1,000 a side: 2 s,
' 10,000: over 90 s), order them by date too if real tables hold thousands of one amount.
Private Sub MatchAmounts(ByRef tableA As RowTable, ByRef tableB As RowTable, ByVal amountTolerance As Currency, _
                         ByVal dateTolerance As Double, ByVal results As Collection, ByRef lastId As Long)

    Dim order() As Long
    Dim countsA() As Long
    Dim countsB() As Long
    Dim nearest() As Long
    Dim candidates() As Long
    Dim closest(1 To SUGGESTION_LIMIT) As Candidate
    Dim found As Candidate
    Dim firstSimilarity As Double
    Dim position As Long
    Dim place As Long
    Dim rowA As Long
    Dim rowB As Long
    Dim rule As String

    order = OrderByAmount(tableB)

    ReDim countsA(0 To tableA.count)
    ReDim countsB(0 To tableB.count)
    ReDim nearest(0 To tableA.count, 1 To SUGGESTION_LIMIT)
    ReDim candidates(0 To tableB.count)

    For rowA = 1 To tableA.count

        ShowProgress "amounts and dates", rowA, tableA.count

        If Not tableA.placed(rowA) Then

            For position = FirstAtLeast(tableB, order, tableA.amounts(rowA) - amountTolerance) To UBound(order)
                rowB = order(position)

                If tableB.amounts(rowB) > tableA.amounts(rowA) + amountTolerance Then Exit For

                If IsCandidate(tableA, tableB, rowA, rowB, dateTolerance) Then
                    countsA(rowA) = countsA(rowA) + 1
                    countsB(rowB) = countsB(rowB) + 1
                    candidates(countsA(rowA)) = rowB
                End If

            Next position

            ' known only now that all are counted; with one similarity for all, no text is compared
            firstSimilarity = IIf(countsA(rowA) > MOST_COMPARED, 0, -1)

            For position = 1 To countsA(rowA)
                rowB = candidates(position)

                found.rowIndex = rowB
                found.difference = Abs(tableA.amounts(rowA) - tableB.amounts(rowB))
                found.daysApart = DaysBetween(tableA, tableB, rowA, rowB)
                found.similarity = firstSimilarity

                InsertCandidate found, closest, position, tableA.descriptions(rowA), tableB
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

    For rowB = 1 To tableB.count
        tableB.wasCandidate(rowB) = countsB(rowB) > 0
    Next rowB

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

' Suggests, for each dated row of targets still left, up to three groups of rows of others
' that add up to it. The rows of a suggestion are left out for the targets after it.
Private Sub SuggestGroups(ByRef targets As RowTable, ByRef others As RowTable, ByVal targetSide As String, _
                          ByVal rule As String, ByRef settings As Variant, ByRef triesLeft As Long, _
                          ByVal results As Collection, ByRef lastId As Long)

    Dim order() As Long
    Dim members As MemberList
    Dim groups As Collection
    Dim memberRows As Variant
    Dim memberRow As Variant
    Dim targetRow As Long
    Dim tries As Long
    Dim finished As Boolean

    order = OrderByAmount(others)

    ReDim members.rows(0 To UBound(order))
    ReDim members.sums(0 To UBound(order))

    For targetRow = 1 To targets.count

        ShowProgress LCase$(rule), targetRow, targets.count

        If targets.dated(targetRow) And Not targets.placed(targetRow) Then
            CollectMembers others, order, targets.days(targetRow), CDbl(settings(1)), members

            If Not CanReach(members, 0, settings(2), targets.amounts(targetRow), settings(0)) Then
                ' no group can add up to it, so nothing is missed

            ElseIf triesLeft <= 0 Then
                results.Add Array(WARNING_ROW, Empty, targetSide, targetRow, rule, _
                                  "Not searched for groups: the tries for the whole run ran out.")

            Else
                Set groups = New Collection
                tries = 0

                finished = FindGroups(members, targets.amounts(targetRow), settings(0), settings(2), _
                                      IIf(settings(4) < triesLeft, settings(4), triesLeft), tries, groups)

                triesLeft = triesLeft - tries

                For Each memberRows In groups
                    lastId = lastId + 1
                    targets.placed(targetRow) = True

                    results.Add Array(SUGGESTED, lastId, targetSide, targetRow, rule, "")

                    For Each memberRow In memberRows
                        others.placed(memberRow) = True

                        results.Add Array(SUGGESTED, lastId, OtherSide(targetSide), memberRow, rule, "")
                    Next memberRow

                Next memberRows

                If Not finished Then
                    results.Add Array(WARNING_ROW, Empty, targetSide, targetRow, rule, _
                                      "The search for groups was not finished: it stopped after " & tries & " tries.")
                End If

            End If

        End If

    Next targetRow

End Sub

Private Function OtherSide(ByVal side As String) As String

    OtherSide = IIf(side = "A", "B", "A")

End Function

' The rows still left within the date tolerance of targetDay. A zero never changes a sum, so
' it is no member.
Private Sub CollectMembers(ByRef table As RowTable, ByRef order() As Long, ByVal targetDay As Double, _
                           ByVal dateTolerance As Double, ByRef members As MemberList)

    Dim position As Long
    Dim rowIndex As Long
    Dim firstDay As Double
    Dim lastDay As Double

    firstDay = targetDay - dateTolerance
    lastDay = targetDay + dateTolerance

    members.count = 0
    members.positiveCount = 0

    For position = UBound(order) To 1 Step -1
        rowIndex = order(position)

        If table.days(rowIndex) >= firstDay And table.days(rowIndex) <= lastDay Then

            If table.dated(rowIndex) And Not table.placed(rowIndex) And table.amounts(rowIndex) <> 0 Then
                members.count = members.count + 1
                members.rows(members.count) = rowIndex
                members.sums(members.count) = members.sums(members.count - 1) + table.amounts(rowIndex)

                If table.amounts(rowIndex) > 0 Then members.positiveCount = members.count
            End If

        End If

    Next position

End Sub

' Adds to groups up to three groups of 2 to groupLimit members that add up to amount, each an
' array of rows. A try is one set of members looked at; False when mostTries cut the search.
Private Function FindGroups(ByRef members As MemberList, ByVal amount As Currency, ByVal amountTolerance As Currency, _
                            ByVal groupLimit As Long, ByVal mostTries As Long, ByRef tries As Long, _
                            ByVal groups As Collection) As Boolean

    Dim chosen() As Long
    Dim chosenCount As Long
    Dim passed As Long              ' members already chosen or skipped
    Dim missing As Currency
    Dim memberRows() As Long
    Dim place As Long

    ReDim chosen(1 To groupLimit)

    missing = amount

    Do

        If CanReach(members, passed, groupLimit - chosenCount, missing, amountTolerance) Then

            If tries >= mostTries Then Exit Function

            tries = tries + 1
            passed = passed + 1
            chosenCount = chosenCount + 1
            chosen(chosenCount) = passed
            missing = missing - AmountOf(members, passed)

            If chosenCount > 1 And Abs(missing) <= amountTolerance Then
                ReDim memberRows(1 To chosenCount)

                For place = 1 To chosenCount
                    memberRows(place) = members.rows(chosen(place))
                Next place

                groups.Add memberRows

                If groups.Count = SUGGESTION_LIMIT Then Exit Do

            End If

        Else

            ' put the last one back and go on after it
            If chosenCount = 0 Then Exit Do

            passed = chosen(chosenCount)
            missing = missing + AmountOf(members, passed)
            chosenCount = chosenCount - 1
        End If

    Loop

    FindGroups = True

End Function

Private Function AmountOf(ByRef members As MemberList, ByVal position As Long) As Currency

    AmountOf = members.sums(position) - members.sums(position - 1)

End Function

' Whether 1 to mostPicks of the members after the passed ones can add up to missing: it lies
' between the sums of the smallest and of the largest ones.
Private Function CanReach(ByRef members As MemberList, ByVal passed As Long, ByVal mostPicks As Long, _
                          ByVal missing As Currency, ByVal amountTolerance As Currency) As Boolean

    Dim lastLargest As Long
    Dim beforeSmallest As Long

    If passed >= members.count Or mostPicks < 1 Then Exit Function

    lastLargest = passed + mostPicks

    If lastLargest > members.positiveCount Then lastLargest = members.positiveCount

    If lastLargest <= passed Then lastLargest = passed + 1

    If members.sums(lastLargest) - members.sums(passed) < missing - amountTolerance Then Exit Function

    beforeSmallest = members.count - mostPicks

    If beforeSmallest < members.positiveCount Then beforeSmallest = members.positiveCount

    If beforeSmallest < passed Then beforeSmallest = passed

    If beforeSmallest = members.count Then beforeSmallest = members.count - 1

    CanReach = members.sums(members.count) - members.sums(beforeSmallest) <= missing + amountTolerance

End Function

' Called for every row; the clock decides, since a row can take from microseconds to a tenth of a
' second. DoEvents keeps Excel from looking hung, and lets Esc and Cancel reach the form, which sets
' stopRequested.
Private Sub ShowProgress(ByVal stage As String, ByVal rowIndex As Long, ByVal rowCount As Long)

    ' Abs: Timer starts again from 0 at midnight
    If Abs(Timer - lastProgress) < PROGRESS_EVERY Then Exit Sub

    lastProgress = Timer

    Application.StatusBar = "Reconcile, " & stage & ": row " & rowIndex & " of " & rowCount & " (Esc stops)"

    DoEvents

    If stopRequested Then Err.Raise ESC_PRESSED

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

            If table.wasCandidate(rowIndex) Then note = note & IIf(note = "", "", ". ") & PASSED_OVER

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
