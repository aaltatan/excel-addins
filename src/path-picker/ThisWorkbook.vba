'==============================================================================
' ThisWorkbook of the Path Picker add-in: Ctrl+Shift+H runs show_pp while the
' add-in is loaded. KNOWN ISSUE: Excel ignores the key reset made while the
' add-in closes, so after closing or unticking it the key still opens it (Excel
' loads it again) until Excel is restarted.
'==============================================================================
Option Explicit

Private Sub Workbook_Open()

    Application.OnKey "^+h", "'" & ThisWorkbook.Name & "'!show_pp"

End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)

    Application.OnKey "^+h"

End Sub
