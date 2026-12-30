Attribute VB_Name = "svcPath"
'==============================================================================
' svcPath - turns a Windows path into a Git Bash one, and writes picked paths
' into the sheet (coreRange.WriteChanged keeps the old cells for Ctrl+Z).
'==============================================================================
Option Explicit
Option Private Module

' C:\a b.txt gives /c/a b.txt, and \\server\a gives //server/a. Anything else, such as the
' https address of a cloud file, stays as it is.
Public Function BashPath(ByVal windowsPath As String) As String

    If windowsPath Like "[A-Za-z]:\*" Then
        BashPath = "/" & LCase$(Left$(windowsPath, 1)) & Replace(Mid$(windowsPath, 3), "\", "/")
    ElseIf Left$(windowsPath, 2) = "\\" Then
        BashPath = Replace(windowsPath, "\", "/")
    Else
        BashPath = windowsPath
    End If

End Function

' The paths down the column from firstCell, hidden rows included.
Public Sub WritePaths(ByVal firstCell As Range, ByVal paths As Collection, ByVal asBash As Boolean)

    Dim block As Range
    Dim newValues() As Variant
    Dim changed() As Boolean
    Dim rowIndex As Long

    Set block = firstCell.Resize(paths.Count, 1)

    ' Excel drops what is written to the covered cells of a merged one without a word
    If paths.Count > 1 Then

        If IsNull(block.MergeCells) Or block.MergeCells Then
            Err.Raise vbObjectError + 1, , "Several paths can't go into merged cells. Unmerge them, or pick one file."
        End If

    End If

    ReDim newValues(1 To paths.Count, 1 To 1)
    ReDim changed(1 To paths.Count, 1 To 1)

    For rowIndex = 1 To paths.Count
        newValues(rowIndex, 1) = IIf(asBash, BashPath(paths(rowIndex)), paths(rowIndex))
        changed(rowIndex, 1) = True
    Next rowIndex

    coreRange.WriteChanged block, newValues, changed, "Path Picker"

End Sub
