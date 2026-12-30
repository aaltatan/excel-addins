'==============================================================================
' frmPathPicker - picks files or a folder in the Windows dialogs and writes the
' paths from the active cell down (svcPath). The design is in frmPathPicker.json.
'
' F picks files, D a folder and Esc closes the form. The format last written is
' kept in the user's registry for next time.
'==============================================================================
Option Explicit

Private Const TITLE As String = "Path Picker"

Private Sub UserForm_Initialize()

    optBash.Value = (coreMemory.SavedNumber("Bash", 0) = 1)

End Sub

Private Sub btnFile_Click()

    WritePicked msoFileDialogFilePicker

End Sub

Private Sub btnFolder_Click()

    WritePicked msoFileDialogFolderPicker

End Sub

Private Sub btnFile_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    HandleKey KeyCode

End Sub

Private Sub btnFolder_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    HandleKey KeyCode

End Sub

Private Sub optWindows_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    HandleKey KeyCode

End Sub

Private Sub optBash_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    HandleKey KeyCode

End Sub

Private Sub HandleKey(ByVal KeyCode As Integer)

    Select Case KeyCode
        Case vbKeyF
            WritePicked msoFileDialogFilePicker

        Case vbKeyD
            WritePicked msoFileDialogFolderPicker

        Case vbKeyEscape
            Unload Me
    End Select

End Sub

Private Sub WritePicked(ByVal dialogType As MsoFileDialogType)

    Dim paths As Collection

    On Error GoTo Failed

    Set paths = PickedPaths(dialogType)

    If paths.Count = 0 Then Exit Sub

    svcPath.WritePaths ActiveCell, paths, optBash.Value
    coreMemory.RememberNumber "Bash", IIf(optBash.Value, 1, 0)
    Unload Me
    Application.OnUndo "Undo " & TITLE, coreUndo.UndoMacro()

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub

' Empty on Cancel.
Private Function PickedPaths(ByVal dialogType As MsoFileDialogType) As Collection

    Dim path As Variant

    Set PickedPaths = New Collection

    With Application.FileDialog(dialogType)

        ' Excel keeps the filters another macro set
        If dialogType = msoFileDialogFilePicker Then
            .Filters.Clear
            .AllowMultiSelect = True
        End If

        If .Show Then

            For Each path In .SelectedItems
                PickedPaths.Add path
            Next path

        End If

    End With

End Function
