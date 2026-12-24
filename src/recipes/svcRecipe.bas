Attribute VB_Name = "svcRecipe"
'==============================================================================
' svcRecipe - the recipe file: save it, load it, check its steps against the
' headers of a sheet.
'
' A recipe is an .xlsx with a Recipe sheet (name / value pairs in A:B) and a
' Steps sheet (a title row, then one step per row in A:H, as text). steps is
' always an (n, 8) array: Tool, Column, New column, Option 1 .. Option 5.
'
' Recipes are edited by hand and passed around, so nothing in one is trusted.
' No public procedure raises: each returns "" or a message.
'==============================================================================
Option Explicit
Option Private Module

Private Const FORMAT_VERSION As Long = 1
Private Const FIELD_COUNT As Long = 8
Private Const TOOL As Long = 1
Private Const SOURCE As Long = 2
Private Const TARGET As Long = 3
Private Const OPTION1 As Long = 4
Private Const OPTION2 As Long = 5
Private Const OPTION3 As Long = 6
Private Const OPTION4 As Long = 7

Private Const TOOL_NAMES As String = "Clean text|Remove characters|Find and replace|Regex replace|" & _
                                     "Read text as dates|Date parts|Hijri / Gregorian|Fill blanks down|" & _
                                     "Delete blank rows|Rename column|Delete column"
Private Const STEP_TITLES As String = "Tool|Column|New column|Option 1|Option 2|Option 3|Option 4|Option 5"
Private Const CLEAN_ACTIONS As String = "spaces|trim|digits|numbers|zeros|hidden"
Private Const REMOVE_KINDS As String = "digits|letters|symbols|spaces|harakat"
Private Const DATE_PARTS As String = "YMDWKQ"
Private Const NOT_A_WORKBOOK As String = "This is not a real Excel workbook: open it in Excel, " & _
                                         "save it as .xlsx, and try again."
Private Const NOT_A_RECIPE As String = "This file is not a recipe."

' Saves a new recipe file; an existing file is left alone.
Public Function SaveRecipe(ByVal filePath As String, ByVal sheetName As String, ByVal headerRow As Long, _
                           ByVal steps As Variant) As String

    Dim book As Workbook
    Dim pairs As Worksheet
    Dim list As Worksheet
    Dim table As Variant
    Dim titles() As String
    Dim cellText As String
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim wasUpdating As Boolean
    Dim wereEvents As Boolean

    On Error GoTo Failed

    wasUpdating = Application.ScreenUpdating
    wereEvents = Application.EnableEvents

    ' without the extension Excel adds it, and the file checked below is not the file written
    If LCase$(Right$(filePath, 5)) <> ".xlsx" Then
        SaveRecipe = "A recipe file name must end in .xlsx."

        Exit Function
    End If

    If CreateObject("Scripting.FileSystemObject").FileExists(filePath) Then
        SaveRecipe = "The file already exists: nothing was saved."

        Exit Function
    End If

    titles = Split(STEP_TITLES, "|")
    ReDim table(0 To UBound(steps, 1) - LBound(steps, 1) + 1, 0 To FIELD_COUNT - 1)

    For columnIndex = 0 To FIELD_COUNT - 1
        table(0, columnIndex) = titles(columnIndex)

        For rowIndex = 1 To UBound(table, 1)
            cellText = CStr(steps(LBound(steps, 1) + rowIndex - 1, LBound(steps, 2) + columnIndex))

            ' Excel takes a first apostrophe for its own prefix, even in a Text cell
            If Left$(cellText, 1) = "'" Then cellText = "'" & cellText

            table(rowIndex, columnIndex) = cellText
        Next rowIndex

    Next columnIndex

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set book = Application.Workbooks.Add(xlWBATWorksheet)
    Set pairs = book.Worksheets(1)
    pairs.Name = "Recipe"
    pairs.Range("B2").NumberFormat = "@"
    pairs.Range("A1:B1").Value = Array("Format version", FORMAT_VERSION)
    pairs.Range("A2:B2").Value = Array("Sheet", sheetName)
    pairs.Range("A3:B3").Value = Array("Header row", headerRow)
    pairs.Columns("A:B").AutoFit

    Set list = book.Worksheets.Add(After:=pairs)
    list.Name = "Steps"

    With list.Range("A1").Resize(UBound(table, 1) + 1, FIELD_COUNT)
        .NumberFormat = "@"
        .Value = table
    End With

    book.SaveAs filePath, FileFormat:=xlOpenXMLWorkbook
    book.Close SaveChanges:=False

    Application.EnableEvents = wereEvents
    Application.ScreenUpdating = wasUpdating

    Exit Function

Failed:
    SaveRecipe = "The recipe was not saved: " & Err.Description

    On Error Resume Next

    If Not book Is Nothing Then book.Close SaveChanges:=False

    Application.EnableEvents = wereEvents
    Application.ScreenUpdating = wasUpdating

End Function

' Array(message, sheet name, header row, steps). Tool names and options come in one spelling.
Public Function LoadRecipe(ByVal filePath As String) As Variant

    Dim book As Workbook
    Dim sheetName As String
    Dim headerRow As Long
    Dim steps As Variant
    Dim message As String

    On Error GoTo Failed

    message = OpenUntrusted(filePath, book)

    If message = "" Then message = ReadRecipe(book, sheetName, headerRow, steps)

Done:
    On Error Resume Next

    If Not book Is Nothing Then book.Close SaveChanges:=False

    If message = "" Then
        LoadRecipe = Array("", sheetName, headerRow, steps)
    Else
        LoadRecipe = Array(message, "", 0, Empty)
    End If

    Exit Function

Failed:
    message = "The recipe could not be read: " & Err.Description

    Resume Done

End Function

' Opens a file that is not trusted: read-only, links not updated, macros disabled, no
' password prompt. "" and the workbook, which the caller closes unsaved; else why not.
Public Function OpenUntrusted(ByVal filePath As String, ByRef book As Workbook) As String

    Dim files As Object
    Dim other As Workbook
    Dim fileName As String
    Dim security As MsoAutomationSecurity
    Dim wereEvents As Boolean
    Dim wereAlerts As Boolean
    Dim wasUpdating As Boolean

    On Error GoTo Failed

    security = Application.AutomationSecurity
    wereEvents = Application.EnableEvents
    wereAlerts = Application.DisplayAlerts
    wasUpdating = Application.ScreenUpdating

    Set files = CreateObject("Scripting.FileSystemObject")

    If Not files.FileExists(filePath) Then
        OpenUntrusted = "The file was not found."

        Exit Function
    End If

    fileName = files.GetFileName(filePath)

    ' Open would hand back the user's workbook, or offer to discard its changes
    For Each other In Application.Workbooks

        If StrComp(other.Name, fileName, vbTextCompare) = 0 Then
            OpenUntrusted = "A workbook named " & fileName & " is already open in Excel. Close it first."

            Exit Function
        End If

    Next other

    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    ' the made-up password is ignored by an unprotected file and fails, unasked, on a protected one
    Set book = Application.Workbooks.Open(filePath, UpdateLinks:=0, ReadOnly:=True, Password:="?", _
                                          WriteResPassword:="?", IgnoreReadOnlyRecommended:=True, _
                                          Notify:=False, AddToMru:=False)

    If Not IsWorkbookFormat(book.FileFormat) Then
        OpenUntrusted = NOT_A_WORKBOOK
        book.Close SaveChanges:=False
        Set book = Nothing
    End If

Restore:
    On Error Resume Next

    Application.AutomationSecurity = security
    Application.EnableEvents = wereEvents
    Application.DisplayAlerts = wereAlerts
    Application.ScreenUpdating = wasUpdating

    Exit Function

Failed:
    OpenUntrusted = "The file could not be opened: " & Err.Description

    Resume Restore

End Function

' False for text, HTML and the like under a workbook's file name: Excel has already read 007 as 7
' and 1-2 as a date.
Private Function IsWorkbookFormat(ByVal fileFormat As XlFileFormat) As Boolean

    Select Case fileFormat
        Case xlOpenXMLWorkbook, xlOpenXMLWorkbookMacroEnabled, xlOpenXMLStrictWorkbook, xlExcel12, _
             xlOpenXMLTemplate, xlOpenXMLTemplateMacroEnabled
            IsWorkbookFormat = True

        ' .xls, from the newest to Excel 2
        Case xlExcel8, xlWorkbookNormal, xlTemplate8, xlExcel9795, xlExcel7, xlExcel4Workbook, xlExcel4, _
             xlExcel3, xlExcel2, xlExcel2FarEast
            IsWorkbookFormat = True
    End Select

End Function

' "" or the first problem. headers: (1, c); they are followed through the steps.
Public Function CheckRecipe(ByVal steps As Variant, ByVal headers As Variant) As String

    Dim names As Collection
    Dim fields() As String
    Dim columnIndex As Long
    Dim rowIndex As Long
    Dim stepNumber As Long
    Dim problem As String

    On Error GoTo Failed

    Set names = New Collection

    For columnIndex = LBound(headers, 2) To UBound(headers, 2)

        If IsError(headers(LBound(headers, 1), columnIndex)) Then
            names.Add ""
        Else
            names.Add Trim$(CStr(headers(LBound(headers, 1), columnIndex)))
        End If

    Next columnIndex

    For rowIndex = LBound(steps, 1) To UBound(steps, 1)
        stepNumber = stepNumber + 1
        fields = OneStep(steps, rowIndex)
        problem = CheckStep(fields, names)

        If problem <> "" Then
            CheckRecipe = "Step " & stepNumber & ": " & problem

            Exit Function
        End If

    Next rowIndex

    Exit Function

Failed:
    CheckRecipe = "Step " & IIf(stepNumber = 0, 1, stepNumber) & ": " & Err.Description

End Function

' "" or why the book is not a recipe this version can run.
Private Function ReadRecipe(ByVal book As Workbook, ByRef sheetName As String, ByRef headerRow As Long, _
                            ByRef steps As Variant) As String

    Dim pairs As Worksheet
    Dim list As Worksheet
    Dim version As String
    Dim rowText As String
    Dim titles() As String
    Dim table As Variant
    Dim found() As String
    Dim kept() As String
    Dim fields() As String
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim stepCount As Long

    ReadRecipe = NOT_A_RECIPE
    Set pairs = SheetNamed(book, "Recipe")
    Set list = SheetNamed(book, "Steps")

    If pairs Is Nothing Or list Is Nothing Then Exit Function

    version = PairValue(pairs, "Format version")

    If Not IsNumeric(version) Then Exit Function

    If CDbl(version) > FORMAT_VERSION Then
        ReadRecipe = "This recipe was made by a newer version."

        Exit Function
    End If

    If CDbl(version) <> FORMAT_VERSION Then Exit Function

    titles = Split(STEP_TITLES, "|")

    For columnIndex = 1 To FIELD_COUNT

        If StrComp(Trim$(CStr(list.Cells(1, columnIndex).Value2)), titles(columnIndex - 1), vbTextCompare) <> 0 Then
            Exit Function
        End If

    Next columnIndex

    sheetName = PairValue(pairs, "Sheet")
    rowText = PairValue(pairs, "Header row")
    ReadRecipe = "The header row of this recipe is not a row number."

    If Not IsNumeric(rowText) Then Exit Function

    If CDbl(rowText) < 1 Or CDbl(rowText) >= pairs.Rows.Count Or CDbl(rowText) <> Int(CDbl(rowText)) Then Exit Function

    headerRow = CLng(rowText)

    lastRow = list.UsedRange.Row + list.UsedRange.Rows.Count - 1
    ReadRecipe = "This recipe has no steps."

    If lastRow < 2 Then Exit Function

    table = list.Range("A2").Resize(lastRow - 1, FIELD_COUNT).Value2
    ReDim found(1 To lastRow - 1, 1 To FIELD_COUNT)

    For rowIndex = 1 To lastRow - 1
        fields = OneStep(table, rowIndex)

        ' an empty row is skipped
        If Join(fields, "") <> "" Then
            stepCount = stepCount + 1

            For columnIndex = 1 To FIELD_COUNT
                found(stepCount, columnIndex) = fields(columnIndex)
            Next columnIndex

        End If

    Next rowIndex

    If stepCount = 0 Then Exit Function

    ReDim kept(1 To stepCount, 1 To FIELD_COUNT)

    For rowIndex = 1 To stepCount

        For columnIndex = 1 To FIELD_COUNT
            kept(rowIndex, columnIndex) = found(rowIndex, columnIndex)
        Next columnIndex

    Next rowIndex

    steps = kept
    ReadRecipe = ""

End Function

' The worksheet of that name, in any case; Nothing when there is none.
Public Function SheetNamed(ByVal book As Workbook, ByVal sheetName As String) As Worksheet

    Dim sheet As Worksheet

    For Each sheet In book.Worksheets

        If StrComp(sheet.Name, sheetName, vbTextCompare) = 0 Then Set SheetNamed = sheet
    Next sheet

End Function

' The value beside the name in column A; "" when the name is not there.
Private Function PairValue(ByVal pairs As Worksheet, ByVal pairName As String) As String

    Dim rowIndex As Long

    For rowIndex = 1 To 20

        If StrComp(Trim$(CStr(pairs.Cells(rowIndex, 1).Value2)), pairName, vbTextCompare) = 0 Then
            PairValue = CStr(pairs.Cells(rowIndex, 2).Value2)

            Exit Function
        End If

    Next rowIndex

End Function

' One row of steps as fields 1 .. 8 in the one spelling the rest of the add-in compares:
' tool names as in TOOL_NAMES, keyword options trimmed and in one case. Texts that a tool
' searches for or writes (find, replace, pattern, extra characters) stay as typed. What
' is not recognised stays too, for CheckStep to report.
Public Function OneStep(ByRef steps As Variant, ByVal rowIndex As Long) As String()

    Dim fields(1 To FIELD_COUNT) As String
    Dim known As Variant
    Dim columnIndex As Long

    For columnIndex = 1 To FIELD_COUNT
        fields(columnIndex) = CStr(steps(rowIndex, LBound(steps, 2) + columnIndex - 1))
    Next columnIndex

    For columnIndex = TOOL To TARGET
        fields(columnIndex) = Trim$(fields(columnIndex))
    Next columnIndex

    For columnIndex = OPTION4 To FIELD_COUNT
        fields(columnIndex) = Trim$(fields(columnIndex))
    Next columnIndex

    For Each known In Split(TOOL_NAMES, "|")

        If StrComp(fields(TOOL), known, vbTextCompare) = 0 Then fields(TOOL) = known
    Next known

    Select Case fields(TOOL)
        Case "Clean text"
            fields(OPTION1) = ListOf(fields(OPTION1), CLEAN_ACTIONS)
            fields(OPTION2) = LCase$(Trim$(fields(OPTION2)))

            If fields(OPTION2) = "" Then fields(OPTION2) = "keep"

        Case "Remove characters"
            fields(OPTION1) = ListOf(fields(OPTION1), REMOVE_KINDS)

        Case "Find and replace"
            fields(OPTION1) = Replace(fields(OPTION1), vbCr, "")

        Case "Regex replace"
            fields(OPTION3) = LCase$(Trim$(fields(OPTION3)))

        Case "Read text as dates", "Hijri / Gregorian"
            fields(OPTION1) = LCase$(Trim$(fields(OPTION1)))

        Case "Date parts"
            fields(OPTION1) = PartsOf(fields(OPTION1))
    End Select

    OneStep = fields

End Function

' "TRIM,spaces" -> "trim, spaces".
Private Function ListOf(ByVal listText As String, ByVal known As String) As String

    Dim item As Variant
    Dim word As String
    Dim result As String

    For Each item In Split(listText, ",")
        word = LCase$(Trim$(item))

        If word <> "" Then result = result & IIf(result = "", "", ", ") & word
    Next item

    ListOf = result

End Function

' "qmy" -> "YMQ", the order Date parts writes its columns in.
Private Function PartsOf(ByVal letters As String) As String

    Dim wanted As String
    Dim result As String
    Dim position As Long

    wanted = UCase$(Trim$(letters))
    PartsOf = wanted

    For position = 1 To Len(wanted)

        If InStr(DATE_PARTS, Mid$(wanted, position, 1)) = 0 Then Exit Function
    Next position

    For position = 1 To Len(DATE_PARTS)

        If InStr(wanted, Mid$(DATE_PARTS, position, 1)) > 0 Then result = result & Mid$(DATE_PARTS, position, 1)
    Next position

    PartsOf = result

End Function

' "" or what is wrong with the step; names (the headers) become what the step leaves.
Private Function CheckStep(ByRef fields() As String, ByVal names As Collection) As String

    Dim toolName As String
    Dim position As Long
    Dim used As String
    Dim columnIndex As Long
    Dim letter As Long

    toolName = fields(TOOL)

    ' the fields a tool reads besides Tool; any other one must be empty
    Select Case toolName
        Case "Clean text", "Remove characters", "Find and replace"
            used = "2 4 5"

        Case "Regex replace"
            used = "2 3 4 5 6"

        Case "Read text as dates", "Date parts", "Hijri / Gregorian"
            used = "2 3 4"

        Case "Fill blanks down", "Delete column"
            used = "2"

        Case "Delete blank rows"
            used = ""

        Case "Rename column"
            used = "2 3"

        Case Else
            CheckStep = "unknown tool """ & toolName & """."

            Exit Function
    End Select

    For columnIndex = SOURCE To FIELD_COUNT

        If fields(columnIndex) <> "" And InStr(used, CStr(columnIndex)) = 0 Then
            CheckStep = toolName & " does not use " & Split(STEP_TITLES, "|")(columnIndex - 1) & ": leave it empty."

            Exit Function
        End If

    Next columnIndex

    CheckStep = CheckOptions(fields)

    If CheckStep <> "" Or used = "" Then Exit Function

    If fields(SOURCE) = "" Then
        CheckStep = toolName & " needs a column."

        Exit Function
    End If

    Select Case CountOf(names, fields(SOURCE), position)
        Case 0
            CheckStep = "column """ & fields(SOURCE) & """ was not found."

            Exit Function

        Case Is > 1
            CheckStep = "column """ & fields(SOURCE) & """ appears more than once."

            Exit Function
    End Select

    Select Case toolName
        Case "Delete column"
            names.Remove position

        Case "Rename column"

            ' a change of letter case only is not a second column of that name
            names.Remove position
            CheckStep = AddName(names, fields(TARGET), position)

        Case "Date parts"

            For letter = 1 To Len(fields(OPTION1))

                If CheckStep = "" Then
                    CheckStep = AddName(names, fields(TARGET) & " " & Mid$(fields(OPTION1), letter, 1), _
                                        position + letter)
                End If

            Next letter

        Case Else

            If fields(TARGET) <> "" Then CheckStep = AddName(names, fields(TARGET), position + 1)
    End Select

End Function

' The options on their own, whatever the sheet holds.
Private Function CheckOptions(ByRef fields() As String) As String

    Select Case fields(TOOL)
        Case "Clean text"
            CheckOptions = CheckList(fields(OPTION1), CLEAN_ACTIONS)

            If Not IsOneOf(fields(OPTION2), "keep|upper|lower|title") Then
                CheckOptions = "Option 2 must be keep, upper, lower or title."
            End If

        Case "Remove characters"
            CheckOptions = CheckList(fields(OPTION1), REMOVE_KINDS)

        Case "Find and replace"

            If Replace(fields(OPTION1), vbLf, "") = "" Then CheckOptions = "Option 1 needs the text to find."

        Case "Regex replace"

            If fields(OPTION1) = "" Then
                CheckOptions = "Option 1 needs a pattern."
            ElseIf fields(OPTION3) <> "" And fields(OPTION3) <> "i" Then
                CheckOptions = "Option 3 must be i or empty."
            ElseIf Not IsPattern(fields(OPTION1)) Then
                CheckOptions = """" & fields(OPTION1) & """ is not a valid pattern."
            End If

        Case "Read text as dates"

            If fields(OPTION1) <> "dmy" And fields(OPTION1) <> "mdy" Then CheckOptions = "Option 1 must be dmy or mdy."

        Case "Date parts"

            If fields(TARGET) = "" Then
                CheckOptions = "Date parts needs a new column name."
            ElseIf fields(OPTION1) = "" Or fields(OPTION1) Like "*[!" & DATE_PARTS & "]*" Then
                CheckOptions = "Option 1 must be letters from " & DATE_PARTS & "."
            End If

        Case "Hijri / Gregorian"

            If fields(OPTION1) <> "to hijri" And fields(OPTION1) <> "to gregorian" Then
                CheckOptions = "Option 1 must be to hijri or to gregorian."
            End If

        Case "Rename column"

            If fields(TARGET) = "" Then CheckOptions = "Rename column needs a new column name."
    End Select

End Function

Private Function CheckList(ByVal listText As String, ByVal known As String) As String

    Dim item As Variant

    For Each item In Split(listText, ", ")

        If Not IsOneOf(item, known) Then CheckList = "unknown option """ & item & """."
    Next item

End Function

' True when word is one of the words of known ("a|b"). Not a substring search: "a|b" is not a word.
Private Function IsOneOf(ByVal word As String, ByVal known As String) As Boolean

    Dim item As Variant

    For Each item In Split(known, "|")

        If word = item Then IsOneOf = True
    Next item

End Function

' An invalid pattern raises only when it is used.
Private Function IsPattern(ByVal pattern As String) As Boolean

    On Error GoTo Failed

    svcTextTools.NewRegex(pattern, False, False, True).Test "a"
    IsPattern = True

Failed:

End Function

' How many headers are wanted (any case); position is the first of them.
Private Function CountOf(ByVal names As Collection, ByVal wanted As String, ByRef position As Long) As Long

    Dim index As Long

    position = 0

    For index = 1 To names.Count

        If StrComp(names(index), wanted, vbTextCompare) = 0 Then
            CountOf = CountOf + 1

            If position = 0 Then position = index
        End If

    Next index

End Function

' Puts a new header at position; "" unless the name is taken.
Private Function AddName(ByVal names As Collection, ByVal newName As String, ByVal position As Long) As String

    Dim unused As Long

    If CountOf(names, newName, unused) > 0 Then
        AddName = "a column named """ & newName & """ already exists."

        Exit Function
    End If

    If position > names.Count Then
        names.Add newName
    Else
        names.Add newName, Before:=position
    End If

End Function
