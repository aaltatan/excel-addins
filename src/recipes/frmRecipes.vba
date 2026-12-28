'==============================================================================
' frmRecipes - makes a recipe on a temporary copy of a sample sheet (Build), and runs
' one on files (Run). The design is in frmRecipes.json.
'
' The copy on screen always matches the list of steps. Whatever changes the sample, its
' sheet, the header row or an earlier step makes a new copy (MakeCopy), which takes the
' place of the old one only when all the steps have run on it. Otherwise all stays as it
' was. The user's own workbooks are neither closed nor changed.
'
' The form stays open during a run, with only its Close button left: that, Esc and the
' close box ask svcRecipeFolder to stop after the file it is in.
'==============================================================================
Option Explicit

Private Const TITLE As String = "Recipes"
Private Const FIRST_SHEET As String = "(first sheet)"
Private Const RUN_TAB As Long = 0
Private Const BUILD_TAB As Long = 1
Private Const RUN_CONTROLS As String = "|lblRecipes|lstRecipes|lblFolder|btnRunFiles|btnRunFolder|lblRun|"
Private Const SHARED_CONTROLS As String = "|tabMain|btnCancel|"
Private Const LARGEST_HEADER_ROW As Long = 1048575
Private Const FILE_FILTER As String = "Excel workbooks (*.xlsx;*.xlsm;*.xls;*.xlsb),*.xlsx;*.xlsm;*.xls;*.xlsb"
Private Const NO_SAMPLE As String = "Open a sample first."
Private Const UNSAVED As String = "The recipe has steps that are not saved. Go on without saving them?"
Private Const ABOUT_RUN As String = "The results go into a new folder beside the files, as values without formulas. " & _
                                    "The files themselves are not changed."
Private Const RUNNING As String = "Running. Stop, or Esc, ends the run: the current file is finished first. " & _
                                  "Excel can miss an Esc while it opens a file: press it again."

' the first word of an item is what the recipe holds
Private Const CLEAN_ITEMS As String = "spaces (runs become one)|trim (both ends)|digits (Arabic to 0-9)|" & _
                                      "numbers (from text)|zeros (keep 007 a text)|hidden (characters)"
Private Const REMOVE_ITEMS As String = "digits|letters|symbols|spaces|harakat (and tatweel)"
Private Const PART_ITEMS As String = "Y (year)|M (month)|D (day)|W (weekday)|K (week)|Q (quarter)"

Private Const GWL_OWNER As Long = -8
Private Const KEEP_PLACE_AND_FOCUS As Long = &H13

#If Win64 Then
    Private Declare PtrSafe Function SetWindowLong Lib "user32" Alias "SetWindowLongPtrA" ( _
        ByVal window As LongPtr, ByVal index As Long, ByVal value As LongPtr) As LongPtr
#Else
    Private Declare PtrSafe Function SetWindowLong Lib "user32" Alias "SetWindowLongA" ( _
        ByVal window As LongPtr, ByVal index As Long, ByVal value As LongPtr) As LongPtr
#End If

Private Declare PtrSafe Function SetWindowPos Lib "user32" ( _
    ByVal window As LongPtr, ByVal after As LongPtr, ByVal x As Long, ByVal y As Long, _
    ByVal width As Long, ByVal height As Long, ByVal flags As Long) As Long

Private Declare PtrSafe Function SetActiveWindow Lib "user32" (ByVal window As LongPtr) As LongPtr

' IUnknown_GetWindow, which has only a number
Private Declare PtrSafe Function GetWindowOf Lib "shlwapi" Alias "#172" ( _
    ByVal form As IUnknown, ByRef window As LongPtr) As Long

' the window the form was opened over
Private firstOwner As LongPtr

' the sample, and what has been done to its copy
Private sampleFile As String
Private sheetWanted As String
Private headerRow As Long
Private sampleHeaders As Variant
Private copyBook As Workbook
Private steps As Collection
Private lostCounts As Collection

Private recipeName As String
Private isUnsaved As Boolean
Private isFilling As Boolean
Private isRunning As Boolean

'------------------------------------------------------------------------------
' Form
'------------------------------------------------------------------------------

Private Sub UserForm_Initialize()

    On Error GoTo Failed

    Set steps = New Collection
    Set lostCounts = New Collection

    tabMain.Tabs(RUN_TAB).Caption = "Run"
    tabMain.Tabs(BUILD_TAB).Caption = "Build"
    lblRun.Caption = ABOUT_RUN
    lblResult.Caption = ""

    lblSample.WordWrap = False
    cboSheet.Style = fmStyleDropDownList
    cboTool.Style = fmStyleDropDownList
    cboColumn.Style = fmStyleDropDownList
    cboOption1.Style = fmStyleDropDownList
    cboOption2.Style = fmStyleDropDownList
    lstOption1.MultiSelect = fmMultiSelectMulti
    lstOption1.ListStyle = fmListStyleOption
    cboTool.ListRows = 11
    cboTool.List = Split(svcRecipe.TOOL_NAMES, "|")
    cboTool.ListIndex = 0

    btnCancel.Cancel = True

    ShowRecipes
    tabMain.Value = IIf(lstRecipes.ListCount = 0, BUILD_TAB, RUN_TAB)
    ShowTab

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    If isRunning Then
        svcRecipeFolder.StopRun
        Cancel = True

    ElseIf MayLoseSteps() Then
        CloseCopy
    Else
        Cancel = True
    End If

End Sub

Private Sub btnCancel_Click()

    Unload Me

End Sub

Private Sub tabMain_Change()

    ShowTab

End Sub

Private Sub cboTool_Change()

    ShowTool True

End Sub

Private Sub ShowTab()

    Dim control As MSForms.control
    Dim isForRun As Boolean

    For Each control In Me.Controls

        If InStr(SHARED_CONTROLS, "|" & control.Name & "|") = 0 Then
            isForRun = InStr(RUN_CONTROLS, "|" & control.Name & "|") > 0
            control.Visible = (isForRun = (tabMain.Value = RUN_TAB))
        End If

    Next control

    If tabMain.Value = BUILD_TAB Then ShowTool False

End Sub

'------------------------------------------------------------------------------
' The sample and its temporary copy
'------------------------------------------------------------------------------

Private Sub btnSample_Click()

    Dim picked As Variant

    If isRunning Then Exit Sub

    On Error GoTo Failed

    picked = Application.GetOpenFilename(FILE_FILTER, Title:="A file like those the recipe is for")

    ' False on Cancel
    If VarType(picked) = vbString Then ShowMessage OpenSample(picked)

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub

' "" or what the user has to know. After a refusal the sample before stays.
Private Function OpenSample(ByVal filePath As String) As String

    Dim noSteps As Collection
    Dim sheetNames As Variant
    Dim unused As Variant
    Dim index As Long

    If Not MayLoseSteps() Then Exit Function

    Set noSteps = New Collection
    OpenSample = MakeCopy(filePath, "", 1, noSteps, sheetNames)

    If OpenSample <> "" And IsArray(sheetNames) Then

        ' the first sheet may be one that cannot be copied, the data on another
        For index = 2 To UBound(sheetNames)

            If MakeCopy(filePath, sheetNames(index), 1, noSteps, unused) = "" Then
                OpenSample = OpenSample & vbCrLf & vbCrLf & "The sheet """ & sheetNames(index) & """ was opened instead."

                Exit Function
            End If

        Next index

    End If

End Function

' Makes a new copy with the steps run on it, and only then lets go of the old one. "" or why
' nothing has changed.
Private Function MakeCopy(ByVal filePath As String, ByVal sheetName As String, ByVal rowNumber As Long, _
                          ByVal stepsToRun As Collection, ByRef sheetNames As Variant) As String

    Dim result As Variant
    Dim oldCopy As Workbook

    result = svcRecipeBuild.SampleCopy(filePath, sheetName, rowNumber, stepsToRun)
    sheetNames = result(2)
    MakeCopy = result(0)

    If MakeCopy <> "" Then Exit Function

    Set oldCopy = copyBook
    Set copyBook = result(1)
    ShowCopyBehind
    CloseBook oldCopy

    sampleHeaders = result(3)
    Set lostCounts = result(4)
    Set steps = stepsToRun
    sampleFile = filePath
    sheetWanted = sheetName
    headerRow = rowNumber
    isUnsaved = (steps.Count > 0)

    lblSample.Caption = CreateObject("Scripting.FileSystemObject").GetFileName(filePath)
    lblSample.ControlTipText = filePath

    isFilling = True
    cboSheet.List = Split(FIRST_SHEET & vbTab & Join(sheetNames, vbTab), vbTab)
    isFilling = False

    ShowPlace
    ShowColumns
    ShowSteps

    If steps.Count = 0 Then
        lblResult.Caption = "Choose a tool and a column, then Add."
    Else
        lblResult.Caption = "The steps were run again on a new copy." & LostText(LostInAll())
    End If

End Function

Private Sub CloseCopy()

    If copyBook Is Nothing Then Exit Sub

    OwnForm firstOwner
    CloseBook copyBook
    Set copyBook = Nothing

End Sub

' The form must not belong to its window any more: it would go with it.
Private Sub CloseBook(ByVal book As Workbook)

    ' it may be gone already
    On Error Resume Next
    book.Close SaveChanges:=False

End Sub

' Windows keeps the window that owns a form right behind it: without this, the workbook the form was
' opened over hides the copy.
Private Sub ShowCopyBehind()

    Dim copyWindow As LongPtr
    Dim ownerBefore As LongPtr

    copyBook.Activate

    ' Application.Hwnd can still be the window before
    copyWindow = copyBook.Windows(1).hwnd
    ownerBefore = OwnForm(copyWindow)

    If firstOwner = 0 Then firstOwner = ownerBefore

    SetWindowPos copyWindow, FormWindow(), 0, 0, 0, 0, KEEP_PLACE_AND_FOCUS

    ' Activate took the keyboard to the copy
    SetActiveWindow FormWindow()

End Sub

' The owner before.
Private Function OwnForm(ByVal owner As LongPtr) As LongPtr

    OwnForm = SetWindowLong(FormWindow(), GWL_OWNER, owner)

End Function

Private Function FormWindow() As LongPtr

    GetWindowOf Me, FormWindow

End Function

' Asks when there is something to lose.
Private Function MayLoseSteps() As Boolean

    MayLoseSteps = True

    If isUnsaved Then MayLoseSteps = Confirmed(UNSAVED)

End Function

Private Sub cboSheet_Change()

    If isFilling Or isRunning Then Exit Sub

    UseTypedPlace

End Sub

Private Sub txtHeaderRow_AfterUpdate()

    If isRunning Or copyBook Is Nothing Then Exit Sub

    UseTypedPlace

End Sub

Private Sub UseTypedPlace()

    Dim isTaken As Boolean

    On Error GoTo Failed

    isTaken = PlaceIsTaken()

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub

' True when the copy is of the sheet and header row on screen, after making it again if they were
' changed. False after a message.
Private Function PlaceIsTaken() As Boolean

    Dim typedRow As String
    Dim typedSheet As String
    Dim message As String
    Dim unused As Variant

    If copyBook Is Nothing Then
        ShowMessage NO_SAMPLE

        Exit Function
    End If

    typedRow = Trim$(txtHeaderRow.Value)

    If cboSheet.ListIndex > 0 Then typedSheet = cboSheet.List(cboSheet.ListIndex)

    If typedRow = "" Or typedRow Like "*[!0-9]*" Or Val(typedRow) < 1 Or Val(typedRow) > LARGEST_HEADER_ROW Then
        message = "Header row must be a whole number from 1 to " & LARGEST_HEADER_ROW & "."

    ElseIf typedSheet <> sheetWanted Or CLng(typedRow) <> headerRow Then
        message = MakeCopy(sampleFile, typedSheet, CLng(typedRow), steps, unused)
    End If

    If message = "" Then
        PlaceIsTaken = True
    Else
        ShowPlace
        ShowMessage "The sheet and the header row stay as they were." & vbCrLf & message
    End If

End Function

' The sheet and header row that the copy has.
Private Sub ShowPlace()

    Dim index As Long

    isFilling = True

    cboSheet.ListIndex = 0

    For index = 1 To cboSheet.ListCount - 1

        If sheetWanted <> "" And cboSheet.List(index) = sheetWanted Then cboSheet.ListIndex = index
    Next index

    txtHeaderRow.Value = CStr(headerRow)

    isFilling = False

End Sub

' The headers of the copy as it is now. The chosen column stays chosen if it is still there.
Private Sub ShowColumns()

    Dim headers As Variant
    Dim columnNames() As String
    Dim timesUsed As Object
    Dim chosen As String
    Dim letter As String
    Dim index As Long

    headers = HeadersNow()
    chosen = cboColumn.Text
    Set timesUsed = CreateObject("Scripting.Dictionary")
    timesUsed.CompareMode = vbTextCompare
    ReDim columnNames(0 To UBound(headers) - 1)

    For index = 1 To UBound(headers)
        timesUsed(headers(index)) = timesUsed(headers(index)) + 1
    Next index

    For index = 1 To UBound(headers)
        letter = Split(copyBook.Worksheets(1).Cells(1, index).Address, "$")(1)
        columnNames(index - 1) = Replace(Replace(headers(index), vbCr, " "), vbLf, " ")

        If headers(index) = "" Then
            columnNames(index - 1) = "(no header, column " & letter & ")"
        ElseIf timesUsed(headers(index)) > 1 Then
            columnNames(index - 1) = columnNames(index - 1) & " (repeated, column " & letter & ")"
        End If

    Next index

    cboColumn.List = columnNames
    cboColumn.ListIndex = -1

    For index = 0 To UBound(columnNames)

        If columnNames(index) = chosen Then cboColumn.ListIndex = index
    Next index

End Sub

' The headers (1-based) as the steps look for them; an error value counts as blank.
Private Function HeadersNow() As String()

    Dim cellValues As Variant
    Dim result() As String
    Dim index As Long

    cellValues = svcRecipeRun.HeadersOf(copyBook.Worksheets(1), headerRow)
    ReDim result(1 To UBound(cellValues, 2))

    For index = 1 To UBound(result)

        If Not IsError(cellValues(1, index)) Then result(index) = Trim$(CStr(cellValues(1, index)))
    Next index

    HeadersNow = result

End Function

' Brings the chosen column into view: the sheet cannot be scrolled while the form is open.
Private Sub cboColumn_Change()

    If copyBook Is Nothing Or cboColumn.ListIndex < 0 Then Exit Sub

    ' only for the eye
    On Error Resume Next
    copyBook.Windows(1).ScrollRow = headerRow
    copyBook.Windows(1).ScrollColumn = cboColumn.ListIndex + 1
    On Error GoTo 0

End Sub

'------------------------------------------------------------------------------
' One step
'------------------------------------------------------------------------------

' The boxes that the chosen tool uses, under their names for it; empty for a new tool.
Private Sub ShowTool(ByVal isNewTool As Boolean)

    Dim listItems As String
    Dim choices As String
    Dim label1 As String
    Dim label2 As String
    Dim label3 As String
    Dim targetLabel As String
    Dim hasCases As Boolean
    Dim isShown As Boolean

    Select Case cboTool.Text
        Case "Clean text"
            label1 = "Clean"
            listItems = CLEAN_ITEMS
            label2 = "Letter case"
            hasCases = True

        Case "Remove characters"
            label1 = "Remove"
            listItems = REMOVE_ITEMS
            label2 = "Also these characters"

        Case "Find and replace"
            label1 = "Find (one per line)"
            label2 = "Replace with"

        Case "Regex replace"
            label1 = "Pattern"
            label2 = "Replace with"
            label3 = "Ignore letter case"
            targetLabel = "New column (optional)"

        Case "Read text as dates"
            label1 = "Order"
            choices = "dmy (day first)|mdy (month first)"
            targetLabel = "New column (optional)"

        Case "Date parts"
            label1 = "Parts"
            listItems = PART_ITEMS
            targetLabel = "New columns start with"

        Case "Hijri / Gregorian"
            label1 = "Direction"
            choices = "to hijri|to gregorian"
            targetLabel = "New column (optional)"

        Case "Rename column"
            targetLabel = "New name"
    End Select

    isShown = (tabMain.Value = BUILD_TAB)

    lblColumn.Visible = isShown And cboTool.Text <> "Delete blank rows"
    cboColumn.Visible = lblColumn.Visible

    ShowBox lblTarget, targetLabel, isShown And targetLabel <> ""
    txtTarget.Visible = lblTarget.Visible

    ShowBox lblOption1, label1, isShown And label1 <> ""
    lstOption1.Visible = lblOption1.Visible And listItems <> ""
    cboOption1.Visible = lblOption1.Visible And choices <> ""
    txtOption1.Visible = lblOption1.Visible And listItems = "" And choices = ""

    ' several texts to find, one to a line; a pattern has one line
    txtOption1.MultiLine = (cboTool.Text = "Find and replace")
    txtOption1.EnterKeyBehavior = txtOption1.MultiLine
    txtOption1.Height = IIf(txtOption1.MultiLine, lstOption1.Height, txtOption2.Height)

    ShowBox lblOption2, label2, isShown And label2 <> ""
    cboOption2.Visible = lblOption2.Visible And hasCases
    txtOption2.Visible = lblOption2.Visible And Not hasCases

    ShowBox chkOption3, label3, isShown And label3 <> ""

    If Not isNewTool Then Exit Sub

    txtTarget.Value = ""
    FillList lstOption1, listItems
    FillList cboOption1, choices
    txtOption1.Value = ""
    FillList cboOption2, "keep|upper|lower|title"
    cboOption2.ListIndex = 0
    txtOption2.Value = ""
    chkOption3.Value = False

End Sub

Private Sub FillList(ByVal box As Object, ByVal listItems As String)

    Dim item As Variant

    box.Clear

    For Each item In Split(listItems, "|")
        box.AddItem item
    Next item

End Sub

Private Sub ShowBox(ByVal box As Object, ByVal boxCaption As String, ByVal isShown As Boolean)

    box.Caption = boxCaption
    box.Visible = isShown

End Sub

Private Sub btnAdd_Click()

    Dim fields As Variant
    Dim result As Variant
    Dim message As String

    If isRunning Then Exit Sub

    On Error GoTo Failed

    If Not PlaceIsTaken() Then Exit Sub

    fields = StepOnForm()
    message = StepProblem(fields)

    If message = "" Then
        result = svcRecipeBuild.TryStep(copyBook, headerRow, fields, steps.Count + 1)
        message = result(0)
    End If

    If message <> "" Then
        ShowMessage "The step was not added." & vbCrLf & message

        Exit Sub
    End If

    steps.Add fields
    lostCounts.Add result(1)
    isUnsaved = True

    ShowColumns
    ShowSteps
    lblResult.Caption = "Step " & steps.Count & " was added." & LostText(result(1))

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub

' What the boxes in use hold, as fields 1 .. 8 of a recipe.
Private Function StepOnForm() As Variant

    Dim typed(1 To 1, 1 To 8) As Variant
    Dim listed As String
    Dim index As Long

    typed(1, 1) = cboTool.Text

    If cboTool.Text <> "Delete blank rows" And cboColumn.ListIndex >= 0 Then
        typed(1, 2) = HeadersNow()(cboColumn.ListIndex + 1)
    End If

    typed(1, 3) = txtTarget.Value

    For index = 0 To lstOption1.ListCount - 1

        If lstOption1.Selected(index) Then
            listed = listed & IIf(listed = "" Or cboTool.Text = "Date parts", "", ", ") & _
                     Split(lstOption1.List(index), " (")(0)
        End If

    Next index

    ' only one of the three is in use, the others are empty
    typed(1, 4) = listed & Split(cboOption1.Text & " (", " (")(0) & txtOption1.Value

    If cboTool.Text = "Clean text" Then
        typed(1, 5) = cboOption2.Text
    Else
        typed(1, 5) = txtOption2.Value
    End If

    If chkOption3.Value Then typed(1, 6) = "i"

    StepOnForm = svcRecipe.OneStep(typed, 1)

End Function

' "" or what is missing, in the words of the form. The rest is found by CheckRecipe.
Private Function StepProblem(ByVal fields As Variant) As String

    If fields(1) <> "Delete blank rows" Then

        If cboColumn.ListIndex < 0 Then
            StepProblem = "Choose a column."

        ElseIf fields(2) = "" Then
            StepProblem = "This column has no header, and a recipe finds a column by its header. " & _
                          "Check the header row, or give the column a header in the file."

        ElseIf CountOf(fields(2)) > 1 Then
            StepProblem = "The header """ & fields(2) & """ is there " & CountOf(fields(2)) & " times, " & _
                          "and a recipe finds a column by its header. Give each column its own header in the file."
        End If

    End If

    If StepProblem <> "" Then Exit Function

    Select Case fields(1)
        Case "Clean text"

            If fields(4) = "" And fields(5) = "keep" Then StepProblem = "Choose what to clean, or a letter case."

        Case "Remove characters"

            If fields(4) & fields(5) = "" Then StepProblem = "Choose what to remove."

        Case "Find and replace"

            If Replace(fields(4), vbLf, "") = "" Then StepProblem = "Type the text to find."

        Case "Regex replace"

            If fields(4) = "" Then StepProblem = "Type a pattern."

        Case "Read text as dates", "Hijri / Gregorian", "Date parts"

            If fields(4) = "" Then
                StepProblem = lblOption1.Caption & ": choose one first."
            ElseIf fields(1) = "Date parts" And fields(3) = "" Then
                StepProblem = "Type how the names of the new columns start."
            End If

        Case "Rename column"

            If fields(3) = "" Then StepProblem = "Type the new name."
    End Select

End Function

' How many columns of the copy have the header.
Private Function CountOf(ByVal header As String) As Long

    Dim other As Variant

    For Each other In HeadersNow()

        If StrComp(other, header, vbTextCompare) = 0 Then CountOf = CountOf + 1
    Next other

End Function

'------------------------------------------------------------------------------
' The list of steps
'------------------------------------------------------------------------------

Private Sub ShowSteps()

    Dim fields As Variant
    Dim stepText As String
    Dim stepNumber As Long
    Dim index As Long

    lstSteps.Clear

    For stepNumber = 1 To steps.Count
        fields = steps(stepNumber)
        stepText = ""

        For index = 2 To 6

            If fields(index) <> "" Then stepText = stepText & IIf(stepText = "", ": ", " | ") & fields(index)
        Next index

        If lostCounts(stepNumber) > 0 Then stepText = stepText & " (values lost: " & lostCounts(stepNumber) & ")"

        lstSteps.AddItem stepNumber & ". " & fields(1) & Replace(stepText, vbLf, " / ")
    Next stepNumber

    ' the last one in view
    If lstSteps.ListCount > 0 Then lstSteps.TopIndex = lstSteps.ListCount - 1

End Sub

Private Function LostInAll() As Long

    Dim lostCount As Variant

    For Each lostCount In lostCounts
        LostInAll = LostInAll + lostCount
    Next lostCount

End Function

Private Function LostText(ByVal lostCount As Long) As String

    If lostCount > 0 Then LostText = " Values lost: " & lostCount & ". They could not be read, or lost their time."

End Function

Private Sub btnRemoveLast_Click()

    Dim fewer As Collection
    Dim index As Long
    Dim message As String
    Dim unused As Variant

    If isRunning Then Exit Sub

    On Error GoTo Failed

    If steps.Count = 0 Then
        ShowMessage "There are no steps to remove."

        Exit Sub
    End If

    Set fewer = New Collection

    For index = 1 To steps.Count - 1
        fewer.Add steps(index)
    Next index

    message = MakeCopy(sampleFile, sheetWanted, headerRow, fewer, unused)

    If message <> "" Then ShowMessage "The step was not removed: the sample could not be opened again." & vbCrLf & message

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub

Private Sub btnSave_Click()

    Dim typedName As String
    Dim message As String
    Dim isThere As Boolean

    If isRunning Then Exit Sub

    On Error GoTo Failed

    If Not PlaceIsTaken() Then Exit Sub

    If steps.Count = 0 Then
        ShowMessage "Add a step first."

        Exit Sub
    End If

    message = svcRecipe.CheckRecipe(svcRecipeBuild.StepTable(steps), sampleHeaders)

    If message = "" Then
        typedName = NameOnForm()
        message = svcRecipeBuild.NameProblem(typedName)
    End If

    If message = "" Then
        isThere = CreateObject("Scripting.FileSystemObject").FileExists(svcRecipeBuild.RecipePath(typedName))

        If isThere Then

            If Not Confirmed("There is already a file named """ & typedName & ".xlsx"" in the recipe folder. Replace it?") Then Exit Sub
        End If

        message = svcRecipeBuild.StoreRecipe(typedName, isThere, sheetWanted, headerRow, steps)
    End If

    If message = "" Then
        isUnsaved = False
        recipeName = typedName
        ShowRecipes
        lblResult.Caption = "Saved as " & typedName & ". It is on the Run tab."
    Else
        ShowMessage message
    End If

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub

' A box on the form, not Application.InputBox: that one leaves the workbook windows open to clicks and
' keys under the form.
Private Function NameOnForm() As String

    NameOnForm = Trim$(txtName.Text)

    If LCase$(Right$(NameOnForm, 5)) = ".xlsx" Then NameOnForm = Trim$(Left$(NameOnForm, Len(NameOnForm) - 5))

End Function

'------------------------------------------------------------------------------
' Run
'------------------------------------------------------------------------------

' Fills the list and chooses the recipe that was just saved.
Private Sub ShowRecipes()

    Dim result As Variant
    Dim name As Variant

    result = svcRecipeBuild.RecipeNames()
    lstRecipes.Clear

    For Each name In result(1)
        lstRecipes.AddItem name

        If StrComp(name, recipeName, vbTextCompare) = 0 Then lstRecipes.ListIndex = lstRecipes.ListCount - 1
    Next name

    If result(0) <> "" Then
        lblFolder.Caption = result(0)
    ElseIf lstRecipes.ListCount = 0 Then
        lblFolder.Caption = "No recipes yet: make one on the Build tab. They are kept in " & svcRecipeBuild.RecipeFolder()
    Else
        lblFolder.Caption = "Kept in " & svcRecipeBuild.RecipeFolder()
    End If

End Sub

Private Sub btnRunFiles_Click()

    Dim picked As Variant

    If isRunning Then Exit Sub

    On Error GoTo Failed

    If Not RecipeIsChosen() Then Exit Sub

    picked = Application.GetOpenFilename(FILE_FILTER, Title:="Files to run the recipe on", MultiSelect:=True)

    ' False on Cancel
    If IsArray(picked) Then RunOn picked

    Exit Sub

Failed:
    ' hidden, not unloaded: after Unload the message would not appear
    If isRunning Then Me.Hide

    coreErrors.HandleFailure TITLE

    If isRunning Then CloseAfterRun

End Sub

Private Sub btnRunFolder_Click()

    Dim folderPath As String
    Dim files As Variant

    If isRunning Then Exit Sub

    On Error GoTo Failed

    If Not RecipeIsChosen() Then Exit Sub

    folderPath = PickedFolder()

    If folderPath = "" Then Exit Sub

    files = svcRecipeFolder.FilesIn(folderPath)

    If VarType(files) = vbString Then
        ShowMessage files
    ElseIf IsArray(files) Then
        RunOn files
    Else
        ShowMessage "There are no Excel workbooks in this folder:" & vbCrLf & folderPath
    End If

    Exit Sub

Failed:
    ' hidden, not unloaded: after Unload the message would not appear
    If isRunning Then Me.Hide

    coreErrors.HandleFailure TITLE

    If isRunning Then CloseAfterRun

End Sub

Private Function RecipeIsChosen() As Boolean

    RecipeIsChosen = (lstRecipes.ListIndex >= 0)

    If Not RecipeIsChosen Then ShowMessage "Choose a recipe first."

End Function

' "" on Cancel.
Private Function PickedFolder() As String

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Folder of files to run the recipe on"

        If .Show Then PickedFolder = .SelectedItems(1)
    End With

End Function

Private Sub RunOn(ByVal files As Variant)

    Dim control As MSForms.control
    Dim result As Variant
    Dim recipePath As String

    If Not MayLoseSteps() Then Exit Sub

    CloseCopy
    isUnsaved = False

    recipePath = svcRecipeBuild.RecipePath(lstRecipes.List(lstRecipes.ListIndex))
    isRunning = True
    lblRun.Caption = RUNNING
    btnCancel.Caption = "Stop"

    ' the run lets clicks through, and only this button may take them
    For Each control In Me.Controls

        If control.Name <> "btnCancel" And Not TypeOf control Is MSForms.Label Then control.Enabled = False
    Next control

    Me.Repaint

    result = svcRecipeFolder.RunFiles(files, recipePath)

    ' hidden, not unloaded, while the message shows: after Unload it would not appear
    Me.Hide
    ShowMessage Outcome(result, UBound(files) - LBound(files) + 1)

    CloseAfterRun

End Sub

' What RunFiles gave, for the user.
Private Function Outcome(ByVal result As Variant, ByVal fileCount As Long) As String

    Dim notRunCount As Long

    Outcome = result(0)

    If result(1) = "" Then Exit Function

    notRunCount = fileCount - result(2) - result(3) - result(4)

    Outcome = IIf(Outcome = "", "", Outcome & vbCrLf & vbCrLf) & _
              "OK: " & result(2) & vbCrLf & _
              "Check: " & result(3) & IIf(result(3) > 0, " (values were lost, see Log.xlsx)", "") & vbCrLf & _
              "Failed: " & result(4) & IIf(result(4) > 0, " (no result, see Log.xlsx)", "") & vbCrLf & _
              IIf(notRunCount > 0, "Not run: " & notRunCount & vbCrLf, "") & _
              vbCrLf & "Output folder:" & vbCrLf & result(1)

End Function

Private Sub CloseAfterRun()

    isRunning = False

    On Error Resume Next
    Unload Me
    On Error GoTo 0

End Sub

'------------------------------------------------------------------------------
' Messages
'------------------------------------------------------------------------------

Private Sub ShowMessage(ByVal message As String)

    If message <> "" Then MsgBox message, vbInformation, TITLE

End Sub

Private Function Confirmed(ByVal question As String) As Boolean

    Confirmed = (MsgBox(question, vbYesNo + vbQuestion + vbDefaultButton2, TITLE) = vbYes)

End Function
