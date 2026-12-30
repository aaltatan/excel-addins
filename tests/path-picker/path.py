"""The conversion, the writing and the form. The form is loaded but never shown: what would open a window
is replaced in a copy of the add-in."""

from contextlib import contextmanager

ARABIC = "\u0645\u0644\u0641"

BASH = [
    (r"C:\Users\me\my file.txt", "/c/Users/me/my file.txt"),
    ("C:\\", "/c/"),
    (r"d:\Data", "/d/Data"),
    (r"\\server\share\a.txt", "//server/share/a.txt"),
    (rf"C:\{ARABIC}\it's #1.txt", f"/c/{ARABIC}/it's #1.txt"),
    ("https://example.com/a b.xlsx", "https://example.com/a b.xlsx"),
]

SECTION = 'Private Const SECTION_NAME As String = "PathPicker"'

# (module, line, what the copy has in its place)
CHANGES = [
    # the user's own choice is never touched
    ("coreMemory", SECTION, SECTION.replace("PathPicker", "PathPickerTests")),
    ("frmPathPicker", "Set paths = PickedPaths(dialogType)", "Set paths = TestPaths()"),
    ("uiAddin", "frmPathPicker.Show", 'Note "form"'),
    ("uiAddin", "MsgBox NO_SHEET, vbExclamation, TITLE", "Note NO_SHEET"),
    ("coreErrors", 'MsgBox toolName & " stopped:" & vbCrLf & errorText & " (" & errorNumber & ")", vbExclamation, toolName',
     'Note "error: " & errorText'),
]

FORM_PROBE = """
Public Sub ClickFile()

    btnFile_Click

End Sub

Public Sub ClickFolder()

    btnFolder_Click

End Sub
"""

PROBE = """
Option Explicit

Private nextPaths As String
Private notes As String

Public Sub Note(ByVal text As String)

    notes = notes & text

End Sub

Public Function TakeNotes() As String

    TakeNotes = notes
    notes = ""

End Function

Public Function TestPaths() As Collection

    Dim path As Variant

    Set TestPaths = New Collection

    For Each path In Split(nextPaths, "|")
        TestPaths.Add CStr(path)
    Next path

End Function

Public Sub ForgetFormat()

    On Error Resume Next
    DeleteSetting "ExcelAddins", "PathPickerTests"

End Sub

' The format the form starts on; it stays loaded.
Public Function StartsOnBash() As Boolean

    StartsOnBash = frmPathPicker.optBash.Value

End Function

Public Function IsLoaded() As Boolean

    IsLoaded = (VBA.UserForms.Count > 0)

End Function

Public Sub CloseForm()

    If IsLoaded() Then Unload frmPathPicker

End Sub

Public Sub PickIn(ByVal asBash As Boolean, ByVal isFolder As Boolean, ByVal paths As String)

    nextPaths = paths

    If asBash Then
        frmPathPicker.optBash.Value = True
    Else
        frmPathPicker.optWindows.Value = True
    End If

    If isFolder Then
        frmPathPicker.ClickFolder
    Else
        frmPathPicker.ClickFile
    End If

End Sub
"""


@contextmanager
def copy_of(case):
    path = case.tmp / "Form.xlam"
    case.app.Workbooks(case.addin_name).SaveCopyAs(str(path))
    copy = case.app.Workbooks.Open(str(path))
    components = copy.VBProject.VBComponents

    for module, old, new in CHANGES:
        code = components(module).CodeModule
        lines = code.Lines(1, code.CountOfLines).split("\r\n")
        found = [number for number, line in enumerate(lines, 1) if line.strip() == old]

        assert len(found) == 1, f"{module}: {len(found)} lines {old!r}"

        code.ReplaceLine(found[0], new)

    components("frmPathPicker").CodeModule.AddFromString(FORM_PROBE)
    components.Add(1).CodeModule.AddFromString(PROBE)
    case.ws.Parent.Activate()

    def run(macro, *args):
        return case.app.Run(f"'{copy.Name}'!{macro}", *args)

    run("ForgetFormat")

    try:
        yield run

    finally:
        run("CloseForm")
        run("ForgetFormat")
        copy.Close(False)


def bash_path(case):
    for windows, bash in BASH:
        case.same(case.run("svcPath.BashPath", windows), bash, windows)


def write(case):
    with copy_of(case) as run:
        for windows, bash in BASH:
            for as_bash, expected in ((False, windows), (True, bash)):
                case.ws.Range("B2").Select()
                run("PickIn", as_bash, False, windows)
                case.same(case.ws.Range("B2").Value, expected, f"{windows}, bash {as_bash}")

        case.same(run("IsLoaded"), False, "the form closes")
        case.ws.Range("D1").Select()
        run("PickIn", True, True, r"C:\Data")
        case.same(case.ws.Range("D1").Value, "/c/Data", "folder")
        case.same(run("TakeNotes"), "", "no message")


def several(case):
    with copy_of(case) as run:
        case.ws.Rows(3).Hidden = True
        case.ws.Range("B2").Select()
        run("PickIn", True, False, r"C:\a|C:\b|C:\c")
        got = [case.ws.Range(address).Value for address in ("B1", "B2", "B3", "B4", "B5", "C2")]
        case.same(got, [None, "/c/a", "/c/b", "/c/c", None, None], "down the column, hidden row too")


def undo(case):
    with copy_of(case) as run:
        case.ws.Range("A1").Formula = "=1+1"
        case.ws.Range("A2").Value = 7
        case.ws.Range("A1").Select()
        run("PickIn", False, False, r"C:\a|C:\b|C:\c")
        case.same(case.ws.Range("A1").Value, "C:\\a", "written")
        run("UndoLastTool")
        got = [case.ws.Range(address).Formula for address in ("A1", "A2", "A3")]
        case.same(got, ["=1+1", "7", ""], "put back")


def cancel(case):
    with copy_of(case) as run:
        case.ws.Range("A1").Value = "kept"
        case.ws.Range("A1").Select()
        run("PickIn", True, False, "")
        case.same(case.ws.Range("A1").Value, "kept", "cell")
        case.same(run("IsLoaded"), True, "the form stays")


def remembered(case):
    with copy_of(case) as run:
        case.same(run("StartsOnBash"), False, "Windows the first time")
        run("PickIn", True, False, r"C:\a")
        case.same(run("StartsOnBash"), True, "bash after bash")
        run("PickIn", False, False, r"C:\a")
        case.same(run("StartsOnBash"), False, "Windows after Windows")


def protected(case):
    with copy_of(case) as run:
        case.ws.Range("A1").Value = "kept"
        case.ws.Range("A1").Select()
        case.ws.Protect()
        run("PickIn", True, False, r"C:\a")
        case.same("protected" in run("TakeNotes"), True, "message")
        case.same(case.ws.Range("A1").Value, "kept", "cell")
        case.same(run("IsLoaded"), True, "the form stays")
        case.ws.Unprotect()


def merged(case):
    with copy_of(case) as run:
        case.ws.Range("A2:A3").Merge()
        case.ws.Range("A1").Select()
        run("PickIn", True, False, r"C:\a|C:\b|C:\c")
        case.same("merged" in run("TakeNotes"), True, "message")
        case.same(case.ws.Range("A1").Value, None, "several: nothing written")
        run("CloseForm")

        case.ws.Range("A2").Select()
        run("PickIn", True, False, r"C:\a")
        case.same(case.ws.Range("A2").Value, "/c/a", "one path in a merged cell")


def no_sheet(case):
    with copy_of(case) as run:
        run("show_pp")
        case.same(run("TakeNotes"), "form", "on a worksheet")
        case.ws.Parent.Charts.Add()
        run("show_pp")
        case.same("worksheet" in run("TakeNotes"), True, "on a chart sheet")


CASES = {
    "bash_path": bash_path,
    "write": write,
    "several": several,
    "undo": undo,
    "cancel": cancel,
    "remembered": remembered,
    "protected": protected,
    "merged": merged,
    "no_sheet": no_sheet,
}
