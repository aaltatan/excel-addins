Attribute VB_Name = "svcRecipeBuild"
'==============================================================================
' svcRecipeBuild - what the Build tab of the form does: the temporary copy of a
' sample sheet, one step at a time on it, and the folder of recipes.
'
' A step is kept as OneStep gives it (fields 1 .. 8), the steps as a Collection of
' those. No public procedure raises: a message comes back instead, and what the
' caller holds is then as it was before.
'==============================================================================
Option Explicit
Option Private Module

Private Const FIELD_COUNT As Long = 8
Private Const FOLDER_NAME As String = "Excel Recipes"

' Array(message, workbook, sheet names, headers before the steps, lost values of each step): a new
' temporary copy of the sheet with the steps run on it. The caller closes it unsaved. The sheet
' names come with a message too when the file could be opened, else they are Empty.
Public Function SampleCopy(ByVal filePath As String, ByVal sheetName As String, ByVal headerRow As Long, _
                           ByVal steps As Collection) As Variant

    Dim copied As Variant
    Dim sheetNames As Variant
    Dim headers As Variant
    Dim result As Variant
    Dim book As Workbook
    Dim lostCounts As Collection
    Dim message As String
    Dim stepNumber As Long
    Dim wasUpdating As Boolean

    On Error GoTo Failed

    wasUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set lostCounts = New Collection

    copied = svcRecipeRun.CopyOfSheet(filePath, sheetName, sheetNames)
    message = copied(0)

    If message <> "" Then GoTo Done

    Set book = copied(1)
    headers = svcRecipeRun.HeadersOf(book.Worksheets(1), headerRow)

    For stepNumber = 1 To steps.Count
        result = RunAlone(book.Worksheets(1), headerRow, steps(stepNumber), stepNumber)
        message = result(0)

        If message <> "" Then GoTo Done

        lostCounts.Add result(1)
    Next stepNumber

    ' the copy has no column widths, and a date that does not fit shows as ####
    book.Worksheets(1).UsedRange.Columns.AutoFit
    book.Windows(1).Caption = "Temporary copy of " & CreateObject("Scripting.FileSystemObject").GetFileName(filePath) & _
                              " (closed without saving)"

Done:
    On Error Resume Next

    If message <> "" And Not book Is Nothing Then
        book.Close SaveChanges:=False
        Set book = Nothing
    End If

    Application.ScreenUpdating = wasUpdating
    SampleCopy = Array(message, book, sheetNames, headers, lostCounts)

    Exit Function

Failed:
    message = "The copy could not be made: " & Err.Description

    Resume Done

End Function

' Array(message, lost values). The step runs on a second copy of the sheet, which takes the place of
' the first only when it succeeds: a step that fails may leave the sheet half done.
Public Function TryStep(ByVal book As Workbook, ByVal headerRow As Long, ByVal fields As Variant, _
                        ByVal stepNumber As Long) As Variant

    Dim sheet As Worksheet
    Dim trial As Worksheet
    Dim result As Variant
    Dim message As String
    Dim sheetName As String
    Dim lostCount As Long
    Dim wereAlerts As Boolean
    Dim wasUpdating As Boolean

    On Error GoTo Failed

    wereAlerts = Application.DisplayAlerts
    wasUpdating = Application.ScreenUpdating
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    Set sheet = book.Worksheets(1)
    sheetName = sheet.Name
    sheet.Copy After:=sheet
    Set trial = book.Worksheets(2)

    result = RunAlone(trial, headerRow, fields, stepNumber)
    message = result(0)
    lostCount = result(1)

    If message = "" Then
        trial.UsedRange.Columns.AutoFit
        sheet.Delete
        Set sheet = trial
        Set trial = Nothing
        sheet.Name = sheetName
    End If

Done:
    On Error Resume Next

    If Not trial Is Nothing Then trial.Delete

    Application.DisplayAlerts = wereAlerts
    Application.ScreenUpdating = wasUpdating
    TryStep = Array(message, lostCount)

    Exit Function

Failed:
    message = "The step could not be tried: " & Err.Description

    Resume Done

End Function

' The steps as the (n, 8) array the other modules take.
Public Function StepTable(ByVal steps As Collection) As Variant

    Dim table() As Variant
    Dim rowIndex As Long
    Dim columnIndex As Long

    ReDim table(1 To steps.Count, 1 To FIELD_COUNT)

    For rowIndex = 1 To steps.Count

        For columnIndex = 1 To FIELD_COUNT
            table(rowIndex, columnIndex) = steps(rowIndex)(columnIndex)
        Next columnIndex

    Next rowIndex

    StepTable = table

End Function

' Documents\Excel Recipes. Windows says where Documents is: it may have been moved to OneDrive.
Public Function RecipeFolder() As String

    RecipeFolder = CreateObject("WScript.Shell").SpecialFolders("MyDocuments") & "\" & FOLDER_NAME

End Function

Public Function RecipePath(ByVal recipeName As String) As String

    RecipePath = RecipeFolder() & "\" & recipeName & ".xlsx"

End Function

' Array(message, names): the recipes in the folder, without .xlsx. No folder means none yet.
Public Function RecipeNames() As Variant

    Dim disk As Object
    Dim files As Variant
    Dim filePath As Variant
    Dim names As Collection
    Dim message As String

    On Error GoTo Failed

    Set names = New Collection
    Set disk = CreateObject("Scripting.FileSystemObject")

    If disk.FolderExists(RecipeFolder()) Then
        files = svcRecipeFolder.FilesIn(RecipeFolder())

        If VarType(files) = vbString Then
            message = files
        ElseIf IsArray(files) Then

            For Each filePath In files

                If LCase$(disk.GetExtensionName(filePath)) = "xlsx" Then names.Add disk.GetBaseName(filePath)
            Next filePath

        End If

    End If

Done:
    RecipeNames = Array(message, names)

    Exit Function

Failed:
    message = "The recipes could not be listed: " & Err.Description

    Resume Done

End Function

' "" or why this cannot be the name of a recipe.
Public Function NameProblem(ByVal recipeName As String) As String

    Dim character As Variant
    Dim position As Long

    ' [ and ] are allowed by Windows but not by Excel
    For Each character In Array("\", "/", ":", "*", "?", """", "<", ">", "|", "[", "]")

        If InStr(recipeName, character) > 0 Then
            NameProblem = "A recipe name cannot hold any of \ / : * ? "" < > | [ ]"

            Exit Function
        End If

    Next character

    For position = 1 To Len(recipeName)

        If AscW(Mid$(recipeName, position, 1)) >= 0 And AscW(Mid$(recipeName, position, 1)) < 32 Then
            NameProblem = "A recipe name must be on one line, without tabs."

            Exit Function
        End If

    Next position

    ' ~$ is what Excel leaves beside an open workbook, so the list skips it
    If recipeName = "" Or Left$(recipeName, 2) = "~$" Then
        NameProblem = "Type a name for the recipe."
    Else
        NameProblem = svcRecipeRun.TooLongPath(RecipePath(recipeName))
    End If

End Function

' "" or why the recipe was not saved. The folder is made when it is missing. An older recipe of the
' name is replaced only with mayReplace, and only once the new one is whole on the disk.
Public Function StoreRecipe(ByVal recipeName As String, ByVal mayReplace As Boolean, ByVal sheetName As String, _
                            ByVal headerRow As Long, ByVal steps As Collection) As String

    Dim disk As Object
    Dim newPath As String
    Dim message As String
    Dim isMoved As Boolean

    On Error GoTo Failed

    Set disk = CreateObject("Scripting.FileSystemObject")

    If Not disk.FolderExists(RecipeFolder()) Then disk.CreateFolder RecipeFolder()

    newPath = disk.BuildPath(RecipeFolder(), disk.GetTempName & ".xlsx")
    message = svcRecipe.SaveRecipe(newPath, sheetName, headerRow, StepTable(steps))

    If message = "" Then

        If mayReplace And disk.FileExists(RecipePath(recipeName)) Then disk.DeleteFile RecipePath(recipeName)

        ' refuses an existing file
        disk.MoveFile newPath, RecipePath(recipeName)
        isMoved = True
    End If

Done:
    On Error Resume Next

    If Not isMoved And disk.FileExists(newPath) Then

        ' with the older one gone, this is the only copy
        If mayReplace And Not disk.FileExists(RecipePath(recipeName)) Then
            message = message & " It is in " & newPath & "."
        Else
            disk.DeleteFile newPath
        End If

    End If

    StoreRecipe = message

    Exit Function

Failed:
    message = "The recipe was not saved as """ & recipeName & """: " & Err.Description

    Resume Done

End Function

' Array(message, lost values) of one step, the message with the step's own number.
Private Function RunAlone(ByVal sheet As Worksheet, ByVal headerRow As Long, ByVal fields As Variant, _
                          ByVal stepNumber As Long) As Variant

    Dim one As Collection
    Dim result As Variant
    Dim message As String

    Set one = New Collection
    one.Add fields
    result = svcRecipeRun.RunSteps(sheet, headerRow, StepTable(one))
    message = result(0)

    If Left$(message, 8) = "Step 1: " Then message = "Step " & stepNumber & Mid$(message, 7)

    RunAlone = Array(message, result(2))

End Function
