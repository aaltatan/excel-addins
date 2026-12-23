Attribute VB_Name = "uiAddin"
'==============================================================================
' uiAddin - the macros of the Recipes add-in. Ctrl+Shift+E (OnKey, set by
' ThisWorkbook when the add-in loads) runs show_rp.
'==============================================================================
Option Explicit

Public Sub show_rp()

    MsgBox "Recipes", vbInformation, "Recipes"

End Sub
