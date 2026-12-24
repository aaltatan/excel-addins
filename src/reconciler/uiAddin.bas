Attribute VB_Name = "uiAddin"
'==============================================================================
' uiAddin - the macros of the Reconciler add-in. Ctrl+Shift+M (OnKey, set by
' ThisWorkbook when the add-in loads) runs show_rc: on a report it applies the
' accepted suggestions, on any other workbook it opens frmReconciler.
'==============================================================================
Option Explicit

Private Const TITLE As String = "Reconciler"
Private Const QUESTION As String = "Apply the accepted suggestions?" & vbCrLf & _
                                   "Notes typed beside a suggestion go away with it."

Public Sub show_rc()

    Dim message As String

    On Error GoTo Failed

    If Not svcReconcileDecisions.IsReport(ActiveWorkbook) Then
        frmReconciler.Show

    ElseIf MsgBox(QUESTION, vbOKCancel + vbQuestion, TITLE) = vbOK Then
        message = svcReconcileDecisions.ApplyDecisions(ActiveWorkbook)

        If message <> "" Then MsgBox message, vbInformation, TITLE
    End If

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub
