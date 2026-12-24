Attribute VB_Name = "svcRecipeFolder"
'==============================================================================
' svcRecipeFolder - runs a recipe on a list of files.
'
' The results go into one new folder beside the first file, with a Log.xlsx that
' has one row for every file given, whatever became of it. The user reads the log
' instead of opening the files. Esc stops the run after the file it is in.
'==============================================================================
Option Explicit
Option Private Module

Private Const LOG_NAME As String = "Log.xlsx"
Private Const LOG_TITLES As String = "File|Status|Rows before|Rows after|Failed step|Message|Lost values"
Private Const LOG_FILE As Long = 1
Private Const LOG_STATUS As Long = 2
Private Const LOG_STEP As Long = 5
Private Const LOG_MESSAGE As Long = 6
Private Const LOG_COLUMNS As Long = 7

Private Const WM_KEYDOWN As Long = &H100
Private Const PM_REMOVE As Long = 1

Private Type WindowMessage
    window As LongPtr
    message As Long
    wParam As LongPtr
    lParam As LongPtr
    time As Long
    x As Long
    y As Long
    unused As Long
End Type

Private Declare PtrSafe Function PeekMessage Lib "user32" Alias "PeekMessageW" ( _
    ByRef found As WindowMessage, ByVal window As LongPtr, ByVal firstMessage As Long, _
    ByVal lastMessage As Long, ByVal removal As Long) As Long

' files: 1-based list of full paths. Array(message, output folder, ok count, check count, failed count)
' No output folder means that no file was run.
Public Function RunFiles(ByVal files As Variant, ByVal recipePath As String) As Variant

    Dim settings As Variant
    Dim recipe As Variant
    Dim result As Variant
    Dim logRows As Variant
    Dim textBefore As Variant
    Dim outputNames() As String
    Dim logBook As Workbook
    Dim disk As Object
    Dim outputFolder As String
    Dim message As String
    Dim logMessage As String
    Dim keyBefore As XlEnableCancelKey
    Dim fileCount As Long
    Dim fileIndex As Long
    Dim columnIndex As Long
    Dim okCount As Long
    Dim checkCount As Long
    Dim failedCount As Long
    Dim notRunCount As Long

    On Error GoTo Failed

    settings = svcRecipeRun.QuietSettings()
    textBefore = Application.StatusBar
    keyBefore = Application.EnableCancelKey
    Application.EnableCancelKey = xlDisabled

    If Not IsArray(files) Then
        message = "There are no files to run."

        GoTo Done
    End If

    ' made first: with no workbook open Excel would take its calculation mode from the recipe
    Set logBook = Application.Workbooks.Add(xlWBATWorksheet)

    recipe = svcRecipe.LoadRecipe(recipePath)
    message = recipe(0)

    If message = "" Then message = CheckOptions(recipe(3))

    If message <> "" Then GoTo Done

    Set disk = CreateObject("Scripting.FileSystemObject")
    fileCount = UBound(files) - LBound(files) + 1
    outputNames = OutputNamesOf(files)
    ReDim logRows(1 To fileCount, 1 To LOG_COLUMNS)

    For fileIndex = 1 To fileCount
        logRows(fileIndex, LOG_FILE) = disk.GetFileName(files(LBound(files) + fileIndex - 1))
        logRows(fileIndex, LOG_STATUS) = "Not run"
    Next fileIndex

    message = MakeFolder(disk.GetParentFolderName(files(LBound(files))), outputFolder)

    If message <> "" Then GoTo Done

    For fileIndex = 1 To fileCount

        If EscWasPressed() Then
            message = "Stopped with Esc"

            Exit For
        End If

        Application.StatusBar = "Recipe: file " & fileIndex & " of " & fileCount & ". Esc stops after this file."
        result = svcRecipeRun.RunFile(files(LBound(files) + fileIndex - 1), recipe, _
                                      disk.BuildPath(outputFolder, outputNames(fileIndex)))

        For columnIndex = 1 To LOG_COLUMNS
            logRows(fileIndex, columnIndex) = result(columnIndex - 1)
        Next columnIndex

        ' blank, not 0 and not a text of no length
        If result(LOG_STEP - 1) = 0 Then logRows(fileIndex, LOG_STEP) = Empty

        If result(LOG_MESSAGE - 1) = "" Then logRows(fileIndex, LOG_MESSAGE) = Empty

        Select Case result(LOG_STATUS - 1)
            Case "OK"
                okCount = okCount + 1

            Case "Check"
                checkCount = checkCount + 1

            Case Else
                failedCount = failedCount + 1
        End Select

        If result(LOG_STATUS - 1) <> "Failed" And _
           StrComp(outputNames(fileIndex), result(LOG_FILE - 1), vbTextCompare) <> 0 Then
            logRows(fileIndex, LOG_MESSAGE) = "Saved as " & outputNames(fileIndex) & "."
        End If

    Next fileIndex

Done:
    On Error Resume Next

    If outputFolder <> "" Then
        notRunCount = fileCount - okCount - checkCount - failedCount

        If message <> "" Then message = message & ": " & notRunCount & " of " & fileCount & " files were not run."

        logMessage = SaveLog(logBook, logRows, outputFolder)

        If logMessage <> "" Then
            message = logMessage & " The results are in " & outputFolder & "." & IIf(message = "", "", " ") & message
        End If

    End If

    ' still open when there was no folder to save it in
    If Not logBook Is Nothing Then logBook.Close SaveChanges:=False

    ' StatusBar gives False while the text is Excel's own, but "FALSE" once a macro has set it
    If VarType(textBefore) = vbString And StrComp(textBefore, CStr(False), vbTextCompare) <> 0 Then
        Application.StatusBar = textBefore
    Else
        Application.StatusBar = False
    End If

    ' one that is left would close the message shown next
    EscWasPressed
    Application.EnableCancelKey = keyBefore
    svcRecipeRun.PutBack settings

    RunFiles = Array(message, outputFolder, okCount, checkCount, failedCount)

    Exit Function

Failed:
    message = "The run stopped (" & Err.Description & ")"

    Resume Done

End Function

' The full paths of the workbooks in a folder, without its subfolders, sorted (1-based).
' Empty when there are none or the folder cannot be read.
Public Function FilesIn(ByVal folderPath As String) As Variant

    Dim disk As Object
    Dim file As Object
    Dim paths() As String
    Dim fileCount As Long
    Dim position As Long

    On Error GoTo Failed

    Set disk = CreateObject("Scripting.FileSystemObject")

    For Each file In disk.GetFolder(folderPath).Files

        Select Case LCase$(disk.GetExtensionName(file.Name))
            Case "xlsx", "xlsm", "xls", "xlsb"

                ' ~$ is what Excel leaves beside a workbook that is open
                If Left$(file.Name, 2) <> "~$" Then
                    fileCount = fileCount + 1
                    ReDim Preserve paths(1 To fileCount)
                    position = fileCount

                    Do While position > 1

                        If StrComp(paths(position - 1), file.Path, vbTextCompare) <= 0 Then Exit Do

                        paths(position) = paths(position - 1)
                        position = position - 1
                    Loop

                    paths(position) = file.Path
                End If

        End Select

    Next file

    If fileCount > 0 Then FilesIn = paths

Failed:

End Function

' "" or the first step whose tool or options are wrong whatever the files hold: each step is
' checked alone, on a sheet that has just the column it asks for.
Private Function CheckOptions(ByVal steps As Variant) As String

    Dim oneRow(1 To 1, 1 To 8) As Variant
    Dim header(1 To 1, 1 To 1) As Variant
    Dim fields() As String
    Dim rowIndex As Long
    Dim columnIndex As Long

    For rowIndex = LBound(steps, 1) To UBound(steps, 1)
        fields = svcRecipe.OneStep(steps, rowIndex)
        header(1, 1) = fields(2)

        For columnIndex = 1 To 8
            oneRow(1, columnIndex) = fields(columnIndex)
        Next columnIndex

        CheckOptions = svcRecipe.CheckRecipe(oneRow, header)

        If CheckOptions <> "" Then

            ' its own number in place of the 1 of "Step 1: "
            CheckOptions = "Step " & (rowIndex - LBound(steps, 1) + 1) & Mid$(CheckOptions, 7)

            Exit Function
        End If

    Next rowIndex

End Function

' An output name for each file (1-based): its own with .xlsx, or with a number if that is taken.
' No number makes a name that another file has by itself.
Private Function OutputNamesOf(ByVal files As Variant) As String()

    Dim disk As Object
    Dim ownNames As Object
    Dim taken As Object
    Dim result() As String
    Dim baseName As String
    Dim fileIndex As Long
    Dim number As Long

    Set disk = CreateObject("Scripting.FileSystemObject")
    Set ownNames = CreateObject("Scripting.Dictionary")
    Set taken = CreateObject("Scripting.Dictionary")
    ownNames.CompareMode = vbTextCompare
    taken.CompareMode = vbTextCompare
    taken(LOG_NAME) = True

    ReDim result(1 To UBound(files) - LBound(files) + 1)

    For fileIndex = 1 To UBound(result)
        ownNames(disk.GetBaseName(files(LBound(files) + fileIndex - 1)) & ".xlsx") = True
    Next fileIndex

    For fileIndex = 1 To UBound(result)
        baseName = disk.GetBaseName(files(LBound(files) + fileIndex - 1))
        result(fileIndex) = baseName & ".xlsx"
        number = 1

        Do While taken.Exists(result(fileIndex)) Or (number > 1 And ownNames.Exists(result(fileIndex)))
            number = number + 1
            result(fileIndex) = baseName & " (" & number & ").xlsx"
        Loop

        taken(result(fileIndex)) = True
    Next fileIndex

    OutputNamesOf = result

End Function

' "" and the new folder, or why there is none.
Private Function MakeFolder(ByVal parentPath As String, ByRef outputFolder As String) As String

    Dim disk As Object
    Dim firstPath As String
    Dim folderPath As String
    Dim probePath As String
    Dim number As Long
    Dim isMade As Boolean

    On Error GoTo Failed

    Set disk = CreateObject("Scripting.FileSystemObject")
    firstPath = disk.BuildPath(parentPath, "Recipe output " & Format$(Now, "yyyy-mm-dd hhnnss"))
    folderPath = firstPath
    number = 1

    Do While disk.FolderExists(folderPath) Or disk.FileExists(folderPath)
        number = number + 1
        folderPath = firstPath & " (" & number & ")"
    Loop

    disk.CreateFolder folderPath
    isMade = True

    ' Excel's SaveAs never returns in a folder that forbids deleting
    probePath = disk.BuildPath(folderPath, disk.GetTempName)
    disk.CreateTextFile(probePath, False).Close
    disk.DeleteFile probePath

    outputFolder = folderPath

    Exit Function

CleanUp:
    On Error Resume Next

    disk.DeleteFolder folderPath

    If disk.FolderExists(folderPath) Then MakeFolder = MakeFolder & " It was left, delete it: " & folderPath

    Exit Function

Failed:

    If Not isMade Then
        MakeFolder = "The output folder could not be made: " & Err.Description & " (" & folderPath & ")"

        Exit Function
    End If

    MakeFolder = "Files cannot be created and deleted in the output folder: " & Sentence(Err.Description)

    Resume CleanUp

End Function

' "" or why the log was not saved. The book is closed in both cases.
Private Function SaveLog(ByRef book As Workbook, ByVal logRows As Variant, ByVal folderPath As String) As String

    Dim disk As Object
    Dim unfinished As String
    Dim rowIndex As Long
    Dim columnIndex As Variant

    On Error GoTo Failed

    ' Excel takes a first apostrophe for its own prefix, even in a Text cell
    For rowIndex = 1 To UBound(logRows, 1)

        For Each columnIndex In Array(LOG_FILE, LOG_MESSAGE)

            If Left$(logRows(rowIndex, columnIndex), 1) = "'" Then
                logRows(rowIndex, columnIndex) = "'" & logRows(rowIndex, columnIndex)
            End If

        Next columnIndex

    Next rowIndex

    With book.Worksheets(1)
        .Columns(LOG_FILE).NumberFormat = "@"
        .Columns(LOG_STATUS).NumberFormat = "@"
        .Columns(LOG_MESSAGE).NumberFormat = "@"
        .Range("A1").Resize(1, LOG_COLUMNS).Value = Split(LOG_TITLES, "|")
        .Range("A2").Resize(UBound(logRows, 1), LOG_COLUMNS).Value = logRows
        .Columns(1).Resize(, LOG_COLUMNS).AutoFit
    End With

    ' under another name first: Excel refuses SaveAs to the name of an open workbook, and the
    ' log of an earlier run may be open
    Set disk = CreateObject("Scripting.FileSystemObject")
    unfinished = disk.BuildPath(folderPath, disk.GetTempName & " " & LOG_NAME)
    book.SaveAs unfinished, FileFormat:=xlOpenXMLWorkbook
    book.Close SaveChanges:=False
    Set book = Nothing
    disk.MoveFile unfinished, disk.BuildPath(folderPath, LOG_NAME)

    Exit Function

CleanUp:
    On Error Resume Next

    If Not book Is Nothing Then book.Close SaveChanges:=False

    Set book = Nothing

    If unfinished <> "" Then disk.DeleteFile unfinished

    Exit Function

Failed:
    SaveLog = "The log could not be saved: " & Sentence(Err.Description)

    Resume CleanUp

End Function

' Some of Excel's error texts end with a full stop, others do not.
Private Function Sentence(ByVal text As String) As String

    Sentence = text & IIf(Right$(text, 1) = ".", "", ".")

End Function

' True when Esc was pressed in this Excel since the last call. With the interrupt key off VBA does
' not look at the keys, so they wait in the window's queue; the other keys in it are dropped.
Private Function EscWasPressed() As Boolean

    Dim found As WindowMessage

    Do While PeekMessage(found, 0, WM_KEYDOWN, WM_KEYDOWN, PM_REMOVE) <> 0

        If found.wParam = vbKeyEscape Then EscWasPressed = True
    Loop

End Function
