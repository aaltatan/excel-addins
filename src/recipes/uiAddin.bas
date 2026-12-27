Attribute VB_Name = "uiAddin"
'==============================================================================
' uiAddin - the macros of the Recipes add-in. Ctrl+Shift+E (OnKey, set by
' ThisWorkbook when the add-in loads) runs show_rp, which opens frmRecipes.
'==============================================================================
Option Explicit

Private Const TITLE As String = "Recipes"

Public Sub show_rp()

    On Error GoTo Failed

    ' an Esc while a step runs would open the VBA break dialog; Excel sets it back when the macro ends
    Application.EnableCancelKey = xlDisabled

    frmRecipes.Show

    Exit Sub

Failed:
    coreErrors.HandleFailure TITLE

End Sub
