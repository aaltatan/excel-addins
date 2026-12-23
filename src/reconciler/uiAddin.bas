Attribute VB_Name = "uiAddin"
'==============================================================================
' uiAddin - the macros of the Reconciler add-in. Ctrl+Shift+M (OnKey, set by
' ThisWorkbook when the add-in loads) runs show_rc.
'==============================================================================
Option Explicit

Public Sub show_rc()

    MsgBox "Reconciler", vbInformation, "Reconciler"

End Sub
