Attribute VB_Name = "uiAddin"
'==============================================================================
' uiAddin - the macros of the Path Picker add-in. Ctrl+Shift+H (OnKey, set by
' ThisWorkbook when the add-in loads) runs show_pp, which opens frmPathPicker.
' UndoLastTool is Excel's Ctrl+Z right after a write (Application.OnUndo).
'==============================================================================
Option Explicit

Private Const TITLE As String = "Path Picker"
Private Const NO_SHEET As String = "Open a worksheet first: the path goes into its active cell."

Public Sub show_pp()

    On Error GoTo Failed

    If TypeName(ActiveSheet) = "Worksheet" Then
        frmPathPicker.Show
    Else
        MsgBox NO_SHEET, vbExclamation, TITLE
    End If

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub

Public Sub UndoLastTool()

    Dim reason As String

    On Error GoTo Failed

    reason = coreUndo.UndoLast()

    If reason <> "" Then MsgBox reason, vbInformation, "Undo"

    Exit Sub

Failed:
    coreErrors.HandleFailure "Undo"

End Sub
