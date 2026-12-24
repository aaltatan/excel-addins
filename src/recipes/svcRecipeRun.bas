Attribute VB_Name = "svcRecipeRun"
'==============================================================================
' svcRecipeRun - runs the steps of a recipe on a sheet, and a recipe on a file.
'
' The sheet is always a copy: the steps change it in place, and after a message
' it is half done, so the caller throws it away. RunFile opens its file read-only
' and copies one sheet's values and number formats into a new workbook.
'
' The regex and date tools write right of their column over whatever is there, so
' empty columns are inserted for them first.
'==============================================================================
Option Explicit
Option Private Module

Private Const TOOL As Long = 1
Private Const SOURCE As Long = 2
Private Const TARGET As Long = 3
Private Const OPTION1 As Long = 4
Private Const OPTION2 As Long = 5
Private Const OPTION3 As Long = 6

Private Const NO_ROWS As String = "The sheet holds no rows under its header."

' Runs a recipe (LoadRecipe's result) on one file and saves what it leaves as a new .xlsx.
' Array(file name, "OK" / "Check" / "Failed", rows before, rows after, failed step, message, lost values)
Public Function RunFile(ByVal filePath As String, ByVal recipe As Variant, ByVal outputPath As String) As Variant

    Dim files As Object
    Dim before As Variant
    Dim copied As Variant
    Dim result As Variant
    Dim book As Workbook
    Dim sheet As Worksheet
    Dim fileName As String
    Dim unfinished As String
    Dim message As String
    Dim headerRow As Long
    Dim rowsBefore As Long
    Dim rowsAfter As Long
    Dim failedStep As Long
    Dim lostCount As Long

    On Error GoTo Failed

    before = QuietSettings()
    Set files = CreateObject("Scripting.FileSystemObject")
    fileName = files.GetFileName(filePath)
    message = recipe(0)

    If message = "" And LCase$(Right$(outputPath, 5)) <> ".xlsx" Then
        message = "An output file name must end in .xlsx."
    End If

    If message = "" And files.FileExists(outputPath) Then
        message = "The output file already exists: nothing was saved."
    End If

    If message <> "" Then GoTo Done

    headerRow = recipe(2)
    copied = CopyOfSheet(filePath, recipe(1))
    message = copied(0)

    If message <> "" Then GoTo Done

    Set book = copied(1)
    Set sheet = book.Worksheets(1)
    rowsBefore = LastRowOf(sheet, headerRow) - headerRow

    result = RunSteps(sheet, headerRow, recipe(3))
    message = result(0)
    failedStep = result(1)
    lostCount = result(2)

    If message <> "" Then GoTo Done

    rowsAfter = LastRowOf(sheet, headerRow) - headerRow

    ' SaveAs would overwrite a file that appeared since the check, and may stop half way;
    ' MoveFile refuses an existing file
    unfinished = files.BuildPath(files.GetParentFolderName(outputPath), _
                                 files.GetTempName & " " & files.GetFileName(outputPath))

    ' without Local, VBA saves the Currency style's format in its American form
    book.SaveAs unfinished, FileFormat:=xlOpenXMLWorkbook, Local:=True
    book.Close SaveChanges:=False
    Set book = Nothing
    files.MoveFile unfinished, outputPath
    unfinished = ""

Done:
    On Error Resume Next

    If Not book Is Nothing Then book.Close SaveChanges:=False

    If unfinished <> "" Then files.DeleteFile unfinished

    PutBack before

    If message <> "" Then
        RunFile = Array(fileName, "Failed", rowsBefore, 0, failedStep, message, lostCount)
    Else
        RunFile = Array(fileName, IIf(lostCount > 0, "Check", "OK"), rowsBefore, rowsAfter, 0, "", lostCount)
    End If

    Exit Function

Failed:
    message = "The file was not finished: " & Err.Description

    Resume Done

End Function

' Array(message, workbook): a new unsaved workbook with the sheet's values and number formats,
' in the same cells. An empty sheet name means the first worksheet.
Public Function CopyOfSheet(ByVal filePath As String, ByVal sheetName As String) As Variant

    Dim before As Variant
    Dim source As Workbook
    Dim book As Workbook
    Dim message As String

    On Error GoTo Failed

    before = QuietSettings()

    ' made before the file is opened: with no workbook open Excel has no calculation mode to set.
    ' In manual mode, formulas saved without results (by other programs) would come out empty.
    Set book = Application.Workbooks.Add(xlWBATWorksheet)
    Application.Calculation = xlCalculationAutomatic

    message = svcRecipe.OpenUntrusted(filePath, source)

    If message = "" Then message = CopySheet(source, sheetName, book.Worksheets(1))

Done:
    On Error Resume Next

    Application.CutCopyMode = False

    If Not source Is Nothing Then source.Close SaveChanges:=False

    If message <> "" Then
        book.Close SaveChanges:=False
        Set book = Nothing
    End If

    PutBack before
    CopyOfSheet = Array(message, book)

    Exit Function

Failed:
    message = "The sheet could not be copied: " & Err.Description

    Resume Done

End Function

' "" or why the sheet was not copied whole.
Private Function CopySheet(ByVal source As Workbook, ByVal sheetName As String, ByVal target As Worksheet) As String

    Dim sheet As Worksheet

    If sheetName = "" Then
        Set sheet = source.Worksheets(1)
    Else
        Set sheet = svcRecipe.SheetNamed(source, sheetName)
    End If

    If sheet Is Nothing Then
        CopySheet = "The file has no sheet named """ & sheetName & """."

        Exit Function
    End If

    CopySheet = ClearFilters(sheet)

    If CopySheet <> "" Then Exit Function

    ' the same serial number is another day in the other date system
    target.Parent.Date1904 = source.Date1904
    target.Name = sheet.Name

    sheet.UsedRange.Copy
    target.Range(sheet.UsedRange.Address).PasteSpecial xlPasteValuesAndNumberFormats

    If Application.WorksheetFunction.CountA(sheet.Cells) <> Application.WorksheetFunction.CountA(target.Cells) Then
        CopySheet = "Some cells of the sheet were not copied."
    End If

End Function

' Copy takes only the rows a filter shows. Rows hidden by hand are copied.
Private Function ClearFilters(ByVal sheet As Worksheet) As String

    Dim table As ListObject

    On Error GoTo Failed

    For Each table In sheet.ListObjects

        If Not table.AutoFilter Is Nothing Then

            If table.AutoFilter.FilterMode Then table.AutoFilter.ShowAllData
        End If

    Next table

    If sheet.FilterMode Then sheet.ShowAllData

    Exit Function

Failed:

    If sheet.ProtectContents Then
        ClearFilters = "The sheet is protected, so its filter could not be cleared."
    Else
        ClearFilters = "The filter could not be cleared: " & Err.Description
    End If

End Function

' Turns off the settings that a run needs off and returns them as they were, for PutBack.
Private Function QuietSettings() As Variant

    Dim calculationMode As Variant

    ' stays Empty when no workbook is open: then reading the mode raises
    On Error Resume Next
    calculationMode = Application.Calculation
    On Error GoTo 0

    With Application
        QuietSettings = Array(calculationMode, .EnableEvents, .DisplayAlerts, .ScreenUpdating)
        .EnableEvents = False
        .DisplayAlerts = False
        .ScreenUpdating = False
    End With

End Function

Private Sub PutBack(ByVal settings As Variant)

    With Application

        If Not IsEmpty(settings(0)) Then .Calculation = settings(0)

        .EnableEvents = settings(1)
        .DisplayAlerts = settings(2)
        .ScreenUpdating = settings(3)
    End With

End Sub

' Runs on the sheet itself (always a copy). Array(message, failed step or 0, lost values)
Public Function RunSteps(ByVal sheet As Worksheet, ByVal headerRow As Long, ByVal steps As Variant) As Variant

    Dim fields() As String
    Dim message As String
    Dim rowIndex As Long
    Dim stepNumber As Long
    Dim lostCount As Long
    Dim calculationBefore As XlCalculation
    Dim wereEvents As Boolean
    Dim wasUpdating As Boolean

    On Error GoTo Failed

    calculationBefore = Application.Calculation
    wereEvents = Application.EnableEvents
    wasUpdating = Application.ScreenUpdating

    message = svcRecipe.CheckRecipe(steps, HeadersOf(sheet, headerRow))

    If message <> "" Then

        ' "Step 2: ..."
        stepNumber = Val(Mid$(message, 6))

        GoTo Done
    End If

    If LastRowOf(sheet, headerRow) = headerRow Then
        message = NO_ROWS

        GoTo Done
    End If

    For rowIndex = LBound(steps, 1) To UBound(steps, 1)
        stepNumber = stepNumber + 1

        ' the tools turn both on again when they end
        Application.EnableEvents = False
        Application.ScreenUpdating = False

        fields = svcRecipe.OneStep(steps, rowIndex)
        message = RunStep(sheet, headerRow, fields, lostCount)

        If message <> "" Then GoTo Done
    Next rowIndex

    stepNumber = 0

Done:
    On Error Resume Next

    ' the cells kept for Ctrl+Z are on a sheet that is about to go
    coreUndo.Forget
    coreAppState.RestoreAfterFailure

    Application.Calculation = calculationBefore
    Application.EnableEvents = wereEvents
    Application.ScreenUpdating = wasUpdating

    RunSteps = Array(message, stepNumber, lostCount)

    Exit Function

Failed:
    message = "The recipe stopped: " & Err.Description

    Resume Done

End Function

' "" or why the step stopped. The step was checked by CheckRecipe.
Private Function RunStep(ByVal sheet As Worksheet, ByVal headerRow As Long, ByRef fields() As String, _
                         ByRef lostCount As Long) As String

    Dim data As Range
    Dim header As Range
    Dim block As Range
    Dim rowCount As Long
    Dim letter As Long

    rowCount = LastRowOf(sheet, headerRow) - headerRow

    If rowCount = 0 Then
        RunStep = NO_ROWS

        Exit Function
    End If

    If fields(SOURCE) <> "" Then
        Set header = sheet.Cells(headerRow, ColumnOf(HeadersOf(sheet, headerRow), fields(SOURCE)))
        Set data = header.Offset(1, 0).Resize(rowCount, 1)
    End If

    Select Case fields(TOOL)
        Case "Clean text", "Remove characters", "Find and replace"
            RunStep = ChangeTexts(data, fields)

        Case "Regex replace", "Read text as dates", "Hijri / Gregorian"
            RunStep = ConvertColumn(header, data, fields, lostCount)

        Case "Date parts"
            InsertColumns header, Len(fields(OPTION1))

            For letter = 1 To Len(fields(OPTION1))
                WriteHeader header.Offset(0, letter), fields(TARGET) & " " & Mid$(fields(OPTION1), letter, 1)
            Next letter

            RunStep = svcDates.WriteDateParts(data, fields(OPTION1))

            ' the parts of one cell are all there or all blank
            If RunStep = "" Then
                lostCount = lostCount + LostIn(coreRange.ValuesOf(data), coreRange.ValuesOf(data.Offset(0, 1)), True)
            End If

        Case "Fill blanks down"
            FillDown data

        Case "Delete blank rows"
            Set block = sheet.Cells(headerRow + 1, 1).Resize(rowCount, LastColumnOf(sheet))
            ClearEmptyTexts block
            svcLayout.DeleteBlanks block, True, False, False

        Case "Rename column"
            WriteHeader header, fields(TARGET)

        Case "Delete column"
            header.EntireColumn.Delete

        Case Else
            RunStep = "unknown tool """ & fields(TOOL) & """."
    End Select

End Function

' The tools that change texts where they are. They write the whole column back, which rounds
' numbers in a currency format and times and drops a first apostrophe in a Text column. With
' a hidden row in it they write only the cells they change, so one is hidden for them.
Private Function ChangeTexts(ByVal data As Range, ByRef fields() As String) As String

    Dim cellValues As Variant
    Dim rowIndex As Long
    Dim hidesRow As Boolean

    cellValues = coreRange.ValuesOf(data)

    For rowIndex = 1 To UBound(cellValues, 1)

        If VarType(cellValues(rowIndex, 1)) = vbString Then
            hidesRow = (Left$(cellValues(rowIndex, 1), 1) = "'")
        Else
            hidesRow = Not IsEmpty(cellValues(rowIndex, 1))
        End If

        If hidesRow Then Exit For
    Next rowIndex

    If hidesRow Then data.Rows(1).EntireRow.Hidden = True

    Select Case fields(TOOL)
        Case "Clean text"
            ChangeTexts = svcTextTools.CleanText(data, HasWord(fields(OPTION1), "spaces"), _
                                                 HasWord(fields(OPTION1), "trim"), LetterCaseOf(fields(OPTION2)), _
                                                 HasWord(fields(OPTION1), "digits"), _
                                                 HasWord(fields(OPTION1), "numbers"), _
                                                 HasWord(fields(OPTION1), "zeros"), HasWord(fields(OPTION1), "hidden"))

        Case "Remove characters"
            ChangeTexts = svcTextTools.RemoveCharacters(data, HasWord(fields(OPTION1), "digits"), _
                                                        HasWord(fields(OPTION1), "letters"), _
                                                        HasWord(fields(OPTION1), "symbols"), _
                                                        HasWord(fields(OPTION1), "spaces"), _
                                                        HasWord(fields(OPTION1), "harakat"), fields(OPTION2))

        Case "Find and replace"
            ChangeTexts = svcTextTools.FindReplace(data, fields(OPTION1), fields(OPTION2), False)

            ' the only message that is no failure: a month without the text is a normal month
            If ChangeTexts = "Nothing found." Then ChangeTexts = ""
    End Select

    If hidesRow Then data.Rows(1).EntireRow.Hidden = False

End Function

' The tools that turn a column into another one: into a new column after it, or in its place.
Private Function ConvertColumn(ByVal header As Range, ByVal data As Range, ByRef fields() As String, _
                               ByRef lostCount As Long) As String

    Dim result As Range
    Dim output As Range
    Dim inputs As Variant
    Dim matcher As VBScript_RegExp_55.RegExp

    inputs = coreRange.ValuesOf(data)
    InsertColumns header, 1
    Set result = data.Offset(0, 1)

    Select Case fields(TOOL)
        Case "Regex replace"
            Set matcher = svcTextTools.NewRegex(fields(OPTION1), fields(OPTION3) = "i", False, True)
            svcTextTools.AppendRegexReplace data, matcher, fields(OPTION2)

        Case "Read text as dates"
            ConvertColumn = svcDates.ParseDates(data, fields(OPTION1) = "dmy")

        Case "Hijri / Gregorian"
            ConvertColumn = svcDates.HijriConvert(data, fields(OPTION1) = "to hijri")
    End Select

    If ConvertColumn <> "" Then Exit Function

    ' in place the result is copied back, not the source deleted: the rows above the header stay
    If fields(TARGET) <> "" Then
        WriteHeader header.Offset(0, 1), fields(TARGET)
        Set output = result
    ElseIf fields(TOOL) = "Regex replace" Then
        CopyBackReplaced result, data, inputs, matcher
        Set output = data
    Else
        result.Copy data
        Set output = data
    End If

    lostCount = lostCount + LostIn(inputs, coreRange.ValuesOf(output), fields(TOOL) <> "Regex replace")

    If fields(TARGET) = "" Then result.EntireColumn.Delete

End Function

' The regex tool makes a text of every cell. Only texts and matching cells are taken from its
' result: a number, date or other cell that does not match stays as it is.
Private Sub CopyBackReplaced(ByVal result As Range, ByVal data As Range, ByRef inputs As Variant, _
                             ByVal matcher As VBScript_RegExp_55.RegExp)

    Dim rowIndex As Long
    Dim runStart As Long
    Dim isReplaced As Boolean

    For rowIndex = 1 To UBound(inputs, 1) + 1

        If rowIndex > UBound(inputs, 1) Then
            isReplaced = False
        ElseIf IsError(inputs(rowIndex, 1)) Then
            isReplaced = False
        ElseIf VarType(inputs(rowIndex, 1)) = vbString Then
            isReplaced = True
        Else
            isReplaced = matcher.Test(CStr(inputs(rowIndex, 1)))
        End If

        If isReplaced And runStart = 0 Then
            runStart = rowIndex
        ElseIf Not isReplaced And runStart > 0 Then

            ' not Range.Copy: some 16 ms a call, and there may be a run every other row
            With data.Cells(runStart, 1).Resize(rowIndex - runStart, 1)
                .NumberFormat = "@"
                .Value = result.Cells(runStart, 1).Resize(rowIndex - runStart, 1).Value
            End With

            runStart = 0
        End If

    Next rowIndex

End Sub

' How many inputs the results no longer hold. A pattern may empty a text on purpose, so
' without ofDates only error values count: the regex tool reads them as "".
' A date that became a Hijri text has lost its time, if it had one.
Private Function LostIn(ByRef inputs As Variant, ByVal results As Variant, ByVal ofDates As Boolean) As Long

    Dim rowIndex As Long
    Dim isLost As Boolean

    For rowIndex = 1 To UBound(inputs, 1)

        If IsError(inputs(rowIndex, 1)) Then
            isLost = Not IsError(results(rowIndex, 1))
        ElseIf Not ofDates Then
            isLost = False
        ElseIf VarType(inputs(rowIndex, 1)) = vbDate And VarType(results(rowIndex, 1)) = vbString Then
            isLost = (CDbl(inputs(rowIndex, 1)) <> Int(CDbl(inputs(rowIndex, 1))))
        Else
            isLost = (Trim$(CStr(inputs(rowIndex, 1))) <> "" And IsEmpty(results(rowIndex, 1)))
        End If

        If isLost Then LostIn = LostIn + 1
    Next rowIndex

End Function

' Empty General columns right after the header's column.
Private Sub InsertColumns(ByVal header As Range, ByVal columnCount As Long)

    ' with cells copied or cut, Insert puts those in instead of empty columns
    Application.CutCopyMode = False
    header.Offset(0, 1).Resize(1, columnCount).EntireColumn.Insert
    header.Offset(0, 1).Resize(1, columnCount).EntireColumn.NumberFormat = "General"

End Sub

' As text: "2024" or "1-2" must stay the name that later steps look for.
Private Sub WriteHeader(ByVal header As Range, ByVal headerText As String)

    header.NumberFormat = "@"

    ' Excel takes a first apostrophe for its own prefix, even in a Text cell
    header.Value = IIf(Left$(headerText, 1) = "'", "'", "") & headerText

End Sub

' From the first cell that holds something: the tool fills a first blank from the header.
Private Sub FillDown(ByVal data As Range)

    Dim cellValues As Variant
    Dim rowIndex As Long

    ClearEmptyTexts data
    cellValues = coreRange.ValuesOf(data)

    For rowIndex = 1 To UBound(cellValues, 1)

        If Not IsEmpty(cellValues(rowIndex, 1)) Then
            svcLayout.FillBlanks data.Cells(rowIndex, 1).Resize(UBound(cellValues, 1) - rowIndex + 1, 1), True, False

            Exit Sub
        End If

    Next rowIndex

End Sub

' Cells holding "" (left by the text tools, or a formula's result pasted as a value) become
' really empty: Fill blanks and Delete blanks do not take them for blank.
Private Sub ClearEmptyTexts(ByVal block As Range)

    Dim cellValues As Variant
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim runStart As Long
    Dim isEmptyText As Boolean

    cellValues = coreRange.ValuesOf(block)

    For columnIndex = 1 To UBound(cellValues, 2)
        runStart = 0

        For rowIndex = 1 To UBound(cellValues, 1) + 1
            isEmptyText = False

            If rowIndex <= UBound(cellValues, 1) Then

                If VarType(cellValues(rowIndex, columnIndex)) = vbString Then
                    isEmptyText = (cellValues(rowIndex, columnIndex) = "")
                End If

            End If

            If isEmptyText And runStart = 0 Then
                runStart = rowIndex
            ElseIf Not isEmptyText And runStart > 0 Then
                block.Cells(runStart, columnIndex).Resize(rowIndex - runStart, 1).ClearContents
                runStart = 0
            End If

        Next rowIndex

    Next columnIndex

End Sub

' The header row as a (1, c) array.
Private Function HeadersOf(ByVal sheet As Worksheet, ByVal headerRow As Long) As Variant

    HeadersOf = coreRange.ValuesOf(sheet.Cells(headerRow, 1).Resize(1, LastColumnOf(sheet)))

End Function

' The column of a header, compared as CheckRecipe does.
Private Function ColumnOf(ByVal headers As Variant, ByVal wanted As String) As Long

    Dim columnIndex As Long

    For columnIndex = 1 To UBound(headers, 2)

        If Not IsError(headers(1, columnIndex)) Then

            If StrComp(Trim$(CStr(headers(1, columnIndex))), wanted, vbTextCompare) = 0 Then
                ColumnOf = columnIndex

                Exit Function
            End If

        End If

    Next columnIndex

End Function

Private Function LastColumnOf(ByVal sheet As Worksheet) As Long

    LastColumnOf = sheet.UsedRange.Column + sheet.UsedRange.Columns.Count - 1

End Function

' The last row that holds something, or headerRow. The used range alone also counts formatted
' cells, maybe a million rows of them, so the rows are halved, not walked.
Private Function LastRowOf(ByVal sheet As Worksheet, ByVal headerRow As Long) As Long

    Dim lastRow As Long
    Dim middle As Long

    LastRowOf = headerRow
    lastRow = sheet.UsedRange.Row + sheet.UsedRange.Rows.Count - 1

    Do While LastRowOf < lastRow
        middle = LastRowOf + (lastRow - LastRowOf + 1) \ 2

        If Application.WorksheetFunction.CountA(sheet.Range(sheet.Rows(middle), sheet.Rows(lastRow))) > 0 Then
            LastRowOf = middle
        Else
            lastRow = middle - 1
        End If

    Loop

End Function

Private Function HasWord(ByVal listText As String, ByVal word As String) As Boolean

    HasWord = InStr(", " & listText & ",", ", " & word & ",") > 0

End Function

' The number CleanText takes for keep / upper / lower / title.
Private Function LetterCaseOf(ByVal word As String) As Long

    Select Case word
        Case "upper"
            LetterCaseOf = 1

        Case "lower"
            LetterCaseOf = 2

        Case "title"
            LetterCaseOf = 3
    End Select

End Function
