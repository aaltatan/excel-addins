"""The button Long list to table of frmAdvancedCopy, in a copy of the add-in that opens no window."""

from contextlib import contextmanager

LIST = [["Name", "Month", "Amount"], ["Ali", "Jan", 10], ["Ali", "Jan", 5], ["Sara", "Feb", 2]]

# (module, the text of a line, what the copy has in its place)
CHANGES = [
    # the user's own window size and last tab are never touched, nor the clipboard
    ("coreMemory", 'Private Const SECTION_NAME As String = "AdvancedCopy"',
     'Private Const SECTION_NAME As String = "AdvancedCopyTests"'),
    ("coreClipboard", "clipboard.PutInClipboard", "notes = clipText"),
    ("frmAdvancedCopy", 'Set corner = AskRange("Click the top left cell for the new table", "Pivot")',
     "Set corner = nextRange"),
    ("frmAdvancedCopy", "MsgBox built(0), vbExclamation, TOOL_NAME", "notes = built(0)"),
    ("frmAdvancedCopy", 'If message <> "" Then MsgBox message, vbInformation, toolName', "notes = notes & message"),
]

PROBE = """
Option Explicit

Public nextRange As Range
Public notes As String

Public Function Click(Optional ByVal corner As Range) As String

    notes = ""
    Set nextRange = corner
    frmAdvancedCopy.btnPivot_Click
    Click = notes

End Function

Public Sub Fill(ByVal name As String, ByVal value As Variant)

    frmAdvancedCopy.Controls(name).Value = value

End Sub

Public Function Shown(ByVal name As String) As Variant

    Shown = frmAdvancedCopy.Controls(name).Value

End Function

Public Function UndoIt() As String

    UndoIt = coreUndo.UndoLast

End Function

Public Sub CloseForm()

    Unload frmAdvancedCopy

    If Not IsEmpty(GetAllSettings("ExcelAddins", "AdvancedCopyTests")) Then DeleteSetting "ExcelAddins", "AdvancedCopyTests"

End Sub
"""


@contextmanager
def form(case):
    path = case.tmp / "Form.xlam"
    case.app.Workbooks(case.addin_name).SaveCopyAs(str(path))
    copy = case.app.Workbooks.Open(str(path))

    try:
        for module, old, new in CHANGES:
            code = copy.VBProject.VBComponents(module).CodeModule
            lines = code.Lines(1, code.CountOfLines).split("\r\n")
            found = [n for n, line in enumerate(lines, 1) if line.strip().lower() == old.lower()]
            case.same(len(found), 1, f"lines like {old}")
            code.ReplaceLine(found[0], new)

        copy.VBProject.VBComponents.Add(1).CodeModule.AddFromString(PROBE)
        case.put("A1", LIST)
        case.ws.Parent.Activate()
        case.ws.Range("A1:C4").Select()

        def run(procedure, *arguments):
            return case.app.Run(f"'{copy.Name}'!{procedure}", *arguments)

        try:
            yield run

        finally:
            run("CloseForm")

    finally:
        copy.Close(False)


def start(case):
    names = ("optPivotCells", "optPivotClipboard", "chkPivotTitles", "optPivotSum", "optPivotJoin", "txtPivotSeparator")

    with form(case) as run:
        case.same([run("Shown", name) for name in names], [True, False, True, True, False, ", "], "at first")
        run("Fill", "optPivotClipboard", True)
        case.same([run("Shown", name) for name in names], [False, True, True, True, False, ", "], "two groups of options")


def into_cells(case):
    with form(case) as run:
        case.same(run("Click", case.ws.Range("E1")), "", "message")
        case.same(case.ws.Range("E1:G3").Value, (("Name", "Jan", "Feb"), ("Ali", 15, None), ("Sara", None, 2)), "table")
        case.same(run("UndoIt"), "", "undo")
        case.same(case.app.WorksheetFunction.CountA(case.ws.Range("E:G")), 0, "undone")


def clipboard(case):
    with form(case) as run:
        for name, value in (("optPivotClipboard", True), ("optPivotJoin", True), ("txtPivotSeparator", "\\n"),
                            ("chkPivotTitles", False)):
            run("Fill", name, value)

        got = run("Click")
        case.same(got, '\tMonth\tJan\tFeb\r\nName\tAmount\t\t\r\nAli\t\t"10\n5"\t\r\nSara\t\t\t2', "copied")
        case.same(case.app.WorksheetFunction.CountA(case.ws.Cells), 12, "nothing written")


def cancelled(case):
    with form(case) as run:
        case.same((run("Click"), case.app.WorksheetFunction.CountA(case.ws.Cells)), ("", 12), "nothing written")


def refused(case):
    with form(case) as run:
        case.ws.Range("A1:B4").Select()
        case.same("three columns" in run("Click", case.ws.Range("E1")), True, "two columns")
        case.ws.Range("A1:C4").Select()
        case.same("not empty" in run("Click", case.ws.Range("C4")), True, "a filled cell")
        case.same(case.app.WorksheetFunction.CountA(case.ws.Cells), 12, "nothing written")


CASES = {f"pivot_form/{function.__name__}": function for function in (start, into_cells, clipboard, cancelled, refused)}
