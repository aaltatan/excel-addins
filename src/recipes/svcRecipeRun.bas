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

' The id in the files of openpyxl and XlsxWriter, which do not calculate. No Excel file has it.
Private Const OTHER_PROGRAM_VERSION As Long = 124519

' Excel's own limit for the whole path of a workbook
Private Const LONGEST_PATH As Long = 218

' Excel's own limit for the text of a cell
Private Const LONGEST_TEXT As Long = 32767

' and for a formula, also for a text that only looks like one
Private Const LONGEST_FORMULA As Long = 8192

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

    If message = "" Then message = TooLongPath(outputPath)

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

    If unfinished <> "" Then
        files.DeleteFile unfinished

        If files.FileExists(unfinished) Then
            message = message & " An unfinished file was left, delete it: " & unfinished
        End If

    End If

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

' "" or that Excel cannot save a file there.
Public Function TooLongPath(ByVal outputPath As String) As String

    If Len(outputPath) > LONGEST_PATH Then
        TooLongPath = "The path of the output is too long for Excel: " & Len(outputPath) & " characters, " & _
                      LONGEST_PATH & " at most. Use a folder with a shorter path or a shorter file name."
    End If

End Function

' Array(message, workbook): a new unsaved workbook with the sheet's values and number formats,
' in the same cells. An empty sheet name means the first worksheet. sheetNames becomes the list of
' the file's worksheets (1-based) once the file is open, even if the copy then fails.
Public Function CopyOfSheet(ByVal filePath As String, ByVal sheetName As String, _
                            Optional ByRef sheetNames As Variant) As Variant

    Dim before As Variant
    Dim original As Workbook
    Dim book As Workbook
    Dim message As String
    Dim wasPending As Boolean

    On Error GoTo Failed

    before = QuietSettings()

    ' made before the file is opened: with no workbook open Excel has no calculation mode to set.
    ' Manual, because results stored in the file may not come out again: its macros are off and
    ' the workbooks it refers to are closed.
    Set book = Application.Workbooks.Add(xlWBATWorksheet)
    Application.Calculation = xlCalculationManual
    wasPending = (Application.CalculationState <> xlDone)

    message = svcRecipe.OpenUntrusted(filePath, original)

    If message = "" Then
        sheetNames = WorksheetNames(original)
        message = CopySheet(original, sheetName, book.Worksheets(1), wasPending)
    End If

Done:
    On Error Resume Next

    Application.CutCopyMode = False

    If Not original Is Nothing Then original.Close SaveChanges:=False

    ' while a workbook is still open: without one the mode cannot be set
    Application.Calculation = before(0)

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

Private Function WorksheetNames(ByVal book As Workbook) As Variant

    Dim names() As String
    Dim index As Long

    ' a file may hold chart sheets only
    If book.Worksheets.Count = 0 Then Exit Function

    ReDim names(1 To book.Worksheets.Count)

    For index = 1 To UBound(names)
        names(index) = book.Worksheets(index).Name
    Next index

    WorksheetNames = names

End Function

' "" or why the sheet was not copied whole.
Private Function CopySheet(ByVal original As Workbook, ByVal sheetName As String, ByVal target As Worksheet, _
                           ByVal wasPending As Boolean) As String

    Dim sheet As Worksheet

    If sheetName = "" Then
        Set sheet = original.Worksheets(1)
    Else
        Set sheet = svcRecipe.SheetNamed(original, sheetName)
    End If

    If sheet Is Nothing Then
        CopySheet = "The file has no sheet named """ & sheetName & """."

        Exit Function
    End If

    CopySheet = ClearFilters(sheet)

    If CopySheet <> "" Then Exit Function

    ' the same serial number is another day in the other date system
    target.Parent.Date1904 = original.Date1904
    target.Name = sheet.Name

    ' the stored results are copied first: looking for missing ones may calculate others
    CopySheet = CopyCells(sheet, target)

    If CopySheet <> "" Or Not NeedsCalculation(sheet) Then Exit Function

    CopySheet = Calculate(sheet, target, wasPending)

    If CopySheet = "" Then CopySheet = CopyCells(sheet, target)

End Function

Private Function CopyCells(ByVal sheet As Worksheet, ByVal target As Worksheet) As String

    WriteCopy sheet.UsedRange, target.Range(sheet.UsedRange.Address)

    If Application.WorksheetFunction.CountA(sheet.Cells) <> Application.WorksheetFunction.CountA(target.Cells) Then
        CopyCells = "Some cells of the sheet were not copied."
    End If

End Function

' The values and number formats of one range into another of its size. Not by the clipboard: Excel
' may crash on its own copy when it closes a workbook, and takes the user's workbooks with it.
Private Sub WriteCopy(ByVal original As Range, ByVal target As Range)

    Dim cellValues As Variant
    Dim column As Range
    Dim columnIndex As Long
    Dim rowIndex As Long
    Dim filledCount As Long
    Dim isAllText As Boolean

    target.ClearContents

    For columnIndex = 1 To original.Columns.Count
        Set column = original.Columns(columnIndex)
        cellValues = coreRange.RawValuesOf(column)
        filledCount = 0
        isAllText = True

        For rowIndex = 1 To UBound(cellValues, 1)

            If Not IsEmpty(cellValues(rowIndex, 1)) Then
                filledCount = rowIndex

                If VarType(cellValues(rowIndex, 1)) <> vbString Then isAllText = False
            End If

        Next rowIndex

        ' the blank rest gets no values: they would make the used range larger
        If filledCount > 0 Then
            WriteValues cellValues, target.Cells(1, columnIndex).Resize(filledCount), isAllText
            WriteFormats column.Resize(filledCount), target.Cells(1, columnIndex).Resize(filledCount)
        End If

        If filledCount < column.Rows.Count Then
            WriteFormats column.Offset(filledCount).Resize(column.Rows.Count - filledCount), _
                         target.Cells(filledCount + 1, columnIndex).Resize(column.Rows.Count - filledCount)
        End If

    Next columnIndex

End Sub

' Texts stay texts: Excel would read "007" as a number and takes a first apostrophe for its own
' prefix. A Text column keeps them but makes texts of numbers, so beside those each gets a prefix.
Private Sub WriteValues(ByRef cellValues As Variant, ByVal target As Range, ByVal isAllText As Boolean)

    Dim longTexts As Object
    Dim longRow As Variant
    Dim rowIndex As Long
    Dim cellText As String
    Dim needsPrefix As Boolean

    Set longTexts = CreateObject("Scripting.Dictionary")

    For rowIndex = 1 To target.Rows.Count

        If VarType(cellValues(rowIndex, 1)) = vbString Then
            cellText = cellValues(rowIndex, 1)

            needsPrefix = Not isAllText Or cellText = "" Or Left$(cellText, 1) = "'"

            If Len(cellText) > LONGEST_FORMULA Then needsPrefix = needsPrefix Or (cellText Like "[=+@-]*")

            If needsPrefix Then

                If Len(cellText) = LONGEST_TEXT Then longTexts.Add rowIndex, cellText

                cellValues(rowIndex, 1) = "'" & cellText
            End If

        End If

    Next rowIndex

    target.NumberFormat = IIf(isAllText, "@", "General")
    target.Value2 = cellValues

    ' the prefix took the place of their last character
    For Each longRow In longTexts.Keys
        target.Cells(longRow, 1).NumberFormat = "@"
        target.Cells(longRow, 1).Value2 = longTexts(longRow)
    Next longRow

    ' Excel turns it on for a text with a line break
    target.WrapText = False

End Sub

' The number formats of one column, halved until each part has a single one. NumberFormat
' alone takes a "$" in the file for this computer's currency, and NumberFormatLocal alone takes
' yyyy-mm-dd for its short date, so the second is written only where the first was not enough.
Private Sub WriteFormats(ByVal original As Range, ByVal target As Range)

    Dim cellFormat As Variant
    Dim localFormat As Variant
    Dim half As Long

    cellFormat = original.NumberFormat
    localFormat = original.NumberFormatLocal

    ' Null when the cells differ
    If Not IsNull(cellFormat) And Not IsNull(localFormat) Then

        If IsNull(target.NumberFormat) Or target.NumberFormat <> cellFormat Then target.NumberFormat = cellFormat

        If IsNull(target.NumberFormatLocal) Or target.NumberFormatLocal <> localFormat Then
            target.NumberFormatLocal = localFormat
        End If

        Exit Sub
    End If

    half = original.Rows.Count \ 2
    WriteFormats original.Resize(half), target.Resize(half)
    WriteFormats original.Offset(half).Resize(original.Rows.Count - half), _
                 target.Offset(half).Resize(original.Rows.Count - half)

End Sub

' True when the file was saved without the results of the sheet's formulas.
Private Function NeedsCalculation(ByVal sheet As Worksheet) As Boolean

    Dim version As Long

    ' Null when only some cells hold formulas
    If sheet.UsedRange.HasFormula = False Then Exit Function

    version = sheet.Parent.CalculationVersion

    ' shortcut: zeros stored for later calculation under a normal Excel version pass as results, read
    ' fullCalcOnLoad from the file's XML when a program that writes them so turns up.
    ' CalculationState does not tell: it is pending for any file with TODAY() or from an older Excel.
    If version = 0 Or version = OTHER_PROGRAM_VERSION Then
        NeedsCalculation = True
    Else
        NeedsCalculation = HasMissingResult(sheet)
    End If

End Function

' "" or why the results cannot be had here. stored holds the results as they were in the file.
' wasPending: Excel had something to calculate before the file was opened.
Private Function Calculate(ByVal sheet As Worksheet, ByVal stored As Worksheet, ByVal wasPending As Boolean) As String

    Dim used As Range
    Dim oldValues As Variant
    Dim newValues As Variant
    Dim rowIndex As Long
    Dim columnIndex As Long

    If sheet.Parent.HasVBProject Then
        Calculate = "The file has formulas without up-to-date results, and its macros are off. " & _
                    "Open it in Excel, save it, and try again."

        Exit Function
    End If

    Application.Calculate

    ' the state is one for all open workbooks. What was pending before may stay so (a workbook that
    ' forces full calculation does); with the interrupt key off, Calculate has still run to its end.
    If Application.CalculationState <> xlDone And Not wasPending Then
        Calculate = "The formulas of the file could not be calculated. Open it in Excel, save it, and try again."

        Exit Function
    End If

    Set used = sheet.UsedRange
    newValues = coreRange.RawValuesOf(used)
    oldValues = coreRange.RawValuesOf(stored.Range(used.Address))

    For rowIndex = 1 To UBound(newValues, 1)

        For columnIndex = 1 To UBound(newValues, 2)

            If IsError(newValues(rowIndex, columnIndex)) And Not IsError(oldValues(rowIndex, columnIndex)) Then
                Calculate = "A formula gives an error when calculated here (cell " & _
                            used.Cells(rowIndex, columnIndex).Address(False, False) & "). " & _
                            "Open the file in Excel, save it, and try again."

                Exit Function
            End If

        Next columnIndex

    Next rowIndex

End Function

' True when a formula of the sheet was stored without a result. Excel gives such a cell as "",
' like a formula whose result is "", so those cells alone are calculated: a real "" stays "".
' The other sheets are asked too, as a formula that only refers to a missing result stays "".
Private Function HasMissingResult(ByVal sheet As Worksheet) As Boolean

    Dim other As Worksheet
    Dim emptyResults As Collection
    Dim leftCells As Collection
    Dim leftSheets As Collection
    Dim sheetIndex As Long
    Dim countErrors As Boolean

    If EmptyResultsOf(sheet).Count = 0 Then Exit Function

    ' with VBA code an error may only mean that the macros are off, unless no formula has a result
    countErrors = True

    If sheet.Parent.HasVBProject Then countErrors = Not HasAnyResult(sheet)

    Set leftCells = New Collection
    Set leftSheets = New Collection

    For Each other In sheet.Parent.Worksheets
        Set emptyResults = EmptyResultsOf(other)

        If Not CalculateOnly(emptyResults, other.ProtectContents) Then
            leftCells.Add emptyResults
            leftSheets.Add other
        End If

        If AnyChanges(emptyResults, countErrors) Then
            HasMissingResult = True

            Exit Function
        End If

    Next other

    ' last, as it may replace stored results that formulas on the other sheets read
    For sheetIndex = 1 To leftSheets.Count
        leftSheets(sheetIndex).UsedRange.Calculate

        If AnyChanges(leftCells(sheetIndex), countErrors) Then
            HasMissingResult = True

            Exit Function
        End If

    Next sheetIndex

End Function

' True when a formula of the sheet shows something other than "".
Private Function HasAnyResult(ByVal sheet As Worksheet) As Boolean

    Dim column As Range
    Dim cellValues As Variant
    Dim rowIndex As Long
    Dim isFilled As Boolean

    For Each column In sheet.UsedRange.Columns

        ' Null when only some cells hold formulas
        If IsNull(column.HasFormula) Or column.HasFormula Then
            cellValues = coreRange.RawValuesOf(column)

            For rowIndex = 1 To UBound(cellValues, 1)
                isFilled = True

                If Not IsError(cellValues(rowIndex, 1)) Then isFilled = (cellValues(rowIndex, 1) <> "")

                If isFilled Then

                    If column.Cells(rowIndex, 1).HasFormula Then
                        HasAnyResult = True

                        Exit Function
                    End If

                End If

            Next rowIndex

        End If

    Next column

End Function

' Calculates these cells and as few others as Excel allows. False when some are left: part of an
' array formula on a protected sheet, where Excel does not say how far the array goes.
Private Function CalculateOnly(ByVal emptyResults As Collection, ByVal isProtected As Boolean) As Boolean

    Dim pieces As Collection
    Dim piece As Variant

    CalculateOnly = True

    If isProtected Then
        Set pieces = New Collection

        For Each piece In emptyResults

            ' Null when only some cells are in an array
            If piece.HasArray = False Then
                pieces.Add piece
            ElseIf Not IsCalculated(piece) Then
                CalculateOnly = False
            End If

        Next piece

    Else
        Set pieces = WithWholeArrays(emptyResults)
    End If

    For Each piece In coreRange.UnionsOf(pieces)
        piece.Calculate
    Next piece

End Function

' False when the cells hold part of an array formula: Calculate raises for them.
Private Function IsCalculated(ByVal block As Range) As Boolean

    On Error GoTo Failed

    block.Calculate
    IsCalculated = True

Failed:

End Function

' True when one of these cells, all "" in the file, now shows something else.
Private Function AnyChanges(ByVal emptyResults As Collection, ByVal countErrors As Boolean) As Boolean

    Dim piece As Variant
    Dim cellValue As Variant

    For Each piece In emptyResults

        For Each cellValue In coreRange.RawValuesOf(piece)

            If IsError(cellValue) Then
                AnyChanges = countErrors
            ElseIf cellValue <> "" Then
                AnyChanges = True
            End If

            If AnyChanges Then Exit Function
        Next cellValue

    Next piece

End Function

' The same cells, with every array formula they touch whole and once: Calculate raises for a part.
Private Function WithWholeArrays(ByVal pieces As Collection) As Collection

    Dim piece As Variant
    Dim cell As Range
    Dim seen As Object

    Set WithWholeArrays = New Collection
    Set seen = CreateObject("Scripting.Dictionary")

    For Each piece In pieces

        ' Null when only some cells are in an array
        If piece.HasArray = False Then
            WithWholeArrays.Add piece
        Else

            For Each cell In piece.Cells

                If Not cell.HasArray Then
                    WithWholeArrays.Add cell
                ElseIf Not seen.Exists(cell.CurrentArray.Address) Then
                    seen.Add cell.CurrentArray.Address, True
                    WithWholeArrays.Add cell.CurrentArray
                End If

            Next cell

        End If

    Next piece

End Function

' The formula cells that show "", as runs down their columns. Asks HasFormula, because Formula
' raises for hidden formulas on a protected sheet.
Private Function EmptyResultsOf(ByVal sheet As Worksheet) As Collection

    Dim column As Range
    Dim cellValues As Variant
    Dim rowIndex As Long
    Dim runStart As Long
    Dim isEmptyResult As Boolean

    Set EmptyResultsOf = New Collection

    For Each column In sheet.UsedRange.Columns

        ' Null when only some cells hold formulas
        If IsNull(column.HasFormula) Or column.HasFormula Then
            cellValues = coreRange.RawValuesOf(column)
            runStart = 0

            For rowIndex = 1 To UBound(cellValues, 1) + 1
                isEmptyResult = False

                If rowIndex <= UBound(cellValues, 1) Then

                    If VarType(cellValues(rowIndex, 1)) = vbString Then

                        If cellValues(rowIndex, 1) = "" Then isEmptyResult = column.Cells(rowIndex, 1).HasFormula
                    End If

                End If

                If isEmptyResult And runStart = 0 Then
                    runStart = rowIndex
                ElseIf Not isEmptyResult And runStart > 0 Then
                    EmptyResultsOf.Add column.Cells(runStart, 1).Resize(rowIndex - runStart, 1)
                    runStart = 0
                End If

            Next rowIndex

        End If

    Next column

End Function

' A filter that cannot be cleared, on a protected sheet, refuses the file: the user is told, instead
' of getting rows that they do not see. The copy itself does not need it: it takes hidden rows too.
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
Public Function QuietSettings() As Variant

    Dim calculationMode As Long
    Dim savedBooks As Collection
    Dim book As Workbook

    ' with no workbook open Excel has no mode: reading it raises or gives a number that is none
    On Error Resume Next
    calculationMode = Application.Calculation
    On Error GoTo 0

    Select Case calculationMode
        Case xlCalculationAutomatic, xlCalculationManual, xlCalculationSemiautomatic

        Case Else
            calculationMode = xlCalculationAutomatic
    End Select

    Set savedBooks = New Collection

    For Each book In Application.Workbooks

        If book.Saved Then savedBooks.Add book
    Next book

    With Application
        QuietSettings = Array(calculationMode, .EnableEvents, .DisplayAlerts, .ScreenUpdating, _
                              .CalculationInterruptKey, savedBooks)
        .EnableEvents = False
        .DisplayAlerts = False
        .ScreenUpdating = False

        ' by default any key stops a calculation half way
        .CalculationInterruptKey = xlNoKey
    End With

End Function

Public Sub PutBack(ByVal settings As Variant)

    Dim book As Workbook

    With Application
        .EnableEvents = settings(1)
        .DisplayAlerts = settings(2)
        .ScreenUpdating = settings(3)
        .CalculationInterruptKey = settings(4)

        ' last: an error here must not skip the others
        .Calculation = settings(0)
    End With

    ' calculating, and going back to Automatic, mark the user's workbooks as changed
    For Each book In settings(5)
        book.Saved = True
    Next book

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
        WriteCopy result, data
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
Public Function HeadersOf(ByVal sheet As Worksheet, ByVal headerRow As Long) As Variant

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
