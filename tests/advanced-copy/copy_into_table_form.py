"""The window of Copy into a table (frmTransfer), filled but never shown, in a copy of the add-in."""

from contextlib import contextmanager

SOURCE = 1  # xlSrcRange
YES = 1  # xlYes

# (module, line, what the copy has in its place)
CHANGES = [
    ("coreMemory", "Private Const SECTION_NAME As String =", 'Private Const SECTION_NAME As String = "AdvancedCopyTests"'),
    ("frmTransfer", "MsgBox message, icon, TITLE", "notes = notes & message"),
    ("frmAdvancedCopy", "MsgBox problem, vbExclamation, TOOL_NAME", "notes = notes & problem"),
    ("frmAdvancedCopy", "frmTransfer.Show", 'notes = notes & "shown": If clickCopy Then LinkPaid: frmTransfer.btnCopy_Click'),
    ("coreErrors", "MsgBox toolName &", 'notes = notes & "error: " & errorText'),
]

PROBE = """
Option Explicit

Public notes As String
Public clickCopy As Boolean

Public Function OpenWindow(ByVal selected As Range) As String

    notes = ""
    Unload frmTransfer
    OpenWindow = frmTransfer.Prepare(svcTransfer.SourceRange(selected))

End Function

Public Sub Fill(ByVal name As String, ByVal value As Variant)

    frmTransfer.Controls(name).Value = value

End Sub

Public Sub Choose(ByVal line As Long)

    frmTransfer.Controls("lstMap").ListIndex = line

End Sub

Public Function Shown(ByVal name As String) As Variant

    Shown = frmTransfer.Controls(name).Value

End Function

Public Function IsEnabled(ByVal name As String) As Boolean

    IsEnabled = frmTransfer.Controls(name).Enabled

End Function

Public Function Map() As String

    Dim index As Long

    With frmTransfer.Controls("lstMap")

        For index = 0 To .ListCount - 1
            Map = Map & IIf(index = 0, "", "|") & .List(index, 0) & "<" & .List(index, 1) & ":" & .List(index, 2)
        Next index

    End With

End Function

Public Sub LinkPaid()

    Fill "cboTargetKey", "Name"
    Fill "cboSourceKey", "Name"
    Choose 1
    Fill "cboTakes", "Paid"
    Fill "cboFilled", "Replace"

End Sub

Public Function ClickTransfer(ByVal copyToo As Boolean) As String

    notes = ""
    clickCopy = copyToo
    frmAdvancedCopy.btnTransfer_Click
    ClickTransfer = notes

End Function

Public Function ClickCopy_() As String

    notes = ""
    frmTransfer.btnCopy_Click
    ClickCopy_ = notes

End Function

Public Sub CloseForms()

    Unload frmTransfer
    Unload frmAdvancedCopy

    If Not IsEmpty(GetAllSettings("ExcelAddins", "AdvancedCopyTests")) Then DeleteSetting "ExcelAddins", "AdvancedCopyTests"

End Sub
"""


@contextmanager
def window(case):
    path = case.tmp / "Form.xlam"
    case.app.Workbooks(case.addin_name).SaveCopyAs(str(path))
    copy = case.app.Workbooks.Open(str(path))

    try:
        for module, start, new in CHANGES:
            code = copy.VBProject.VBComponents(module).CodeModule
            lines = code.Lines(1, code.CountOfLines).split("\r\n")
            found = [n for n, line in enumerate(lines, 1) if line.strip().lower().startswith(start.lower())]
            case.same(len(found), 1, f"lines like {start}")
            code.ReplaceLine(found[0], new)

        copy.VBProject.VBComponents.Add(1).CodeModule.AddFromString(PROBE)

        def run(procedure, *arguments):
            return case.app.Run(f"'{copy.Name}'!{procedure}", *arguments)

        case.ws.Parent.Activate()

        try:
            yield run

        finally:
            run("CloseForms")

    finally:
        copy.Close(False)


def link(run, line, source, filled="Replace"):
    run("Choose", line)
    run("Fill", "cboTakes", source)
    run("Fill", "cboFilled", filled)


def open_with_key(case, run):
    """The window, with Name as the key on both sides and nothing linked."""
    run("OpenWindow", case.ws.Range("A1"))
    run("Fill", "cboTargetKey", "Name")
    run("Fill", "cboSourceKey", "Name")


def tables(case):
    """Payments in A1:C3, the table People in H1:L3 with a formula column."""
    case.put("A1", [["Name", "Paid", "Total", "Memo"], ["Ali", 5, 1, "cash"], ["Sara", 7, 1, "card"]])
    case.put("H1", [["Id", "Name", "paid", "Total", "Note"], [1, "Ali", 1, None, "a"], [2, "Sara", 2, None, None]])
    table = case.ws.ListObjects.Add(SOURCE, case.ws.Range("H1:L3"), None, YES)
    table.Name = "People"
    table.ListColumns(4).DataBodyRange.Formula = "=[@paid]*2"

    return table


def starting_map(case):
    tables(case)

    with window(case) as run:
        case.same(run("OpenWindow", case.ws.Range("B2")), "", "opens")
        case.same([run("Shown", name) for name in ("cboSheet", "cboTable", "cboTargetKey", "cboSourceKey")],
                  [case.ws.Name, "People", "", ""], "the table, and no key")
        case.same(run("Map"), "Id<-:|Name<-:|paid<-:|Total<-:|Note<-:", "nothing is linked, same header or not")
        run("Fill", "cboTargetKey", "Name")
        case.same(run("Map"), "Id<-:|paid<-:|Total<-:|Note<-:", "the key leaves the map")
        case.same(run("Shown", "cboSourceKey"), "", "the source key is not guessed")
        case.same((run("Shown", "optCancel"), run("Shown", "txtJoin")), (True, ", "), "defaults")
        case.same([run("IsEnabled", name) for name in ("cboTakes", "cboFilled", "txtJoin")], [True, False, False],
                  "nothing chosen for Id")
        run("Choose", 1)
        run("Fill", "cboTakes", "Paid")
        case.same(run("Map"), "Id<-:|paid<Paid:Keep|Total<-:|Note<-:", "a filled cell is kept unless told otherwise")


def changing(case):
    table = tables(case)

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "Paid")
        link(run, 3, "Memo", "Join")
        run("Choose", 1)
        case.same((run("Shown", "cboTakes"), run("Shown", "cboFilled")), ("Paid", "Replace"), "the lists follow the line")
        run("Fill", "cboFilled", "Sum")
        case.same(run("Map"), "Id<-:|paid<Paid:Sum|Total<-:|Note<Memo:Join", "map")
        case.same(run("IsEnabled", "txtJoin"), True, "separator")
        run("Fill", "txtJoin", "\\n")
        case.same(run("ClickCopy_"), "4 cells written.", "message")
        case.same([(row[2], row[3], row[4]) for row in table.DataBodyRange.Value],
                  [(6, 12, "a\ncash"), (9, 18, "card")], "values")


def one_column(case):
    table = tables(case)

    with window(case) as run:
        open_with_key(case, run)
        link(run, 3, "Memo")
        case.same(run("ClickCopy_"), "2 cells written.", "message")
        case.same([(row[2], row[4]) for row in table.DataBodyRange.Value], [(1, "cash"), (2, "card")], "only Note")


def other_key(case):
    tables(case)

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "Paid")
        run("Fill", "cboTargetKey", "Id")
        case.same(run("Map"), "Name<-:|paid<Paid:Replace|Total<-:|Note<-:", "the links stay, the old key is back")


def cancelled_keeps_map(case):
    table = tables(case)
    case.ws.Range("A3").Value = "Omar"

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "Paid", "Sum")
        message = run("ClickCopy_")
        case.same("Nothing was copied" in message and '"Omar"' in message, True, message)
        case.same(run("Map"), "Id<-:|paid<Paid:Sum|Total<-:|Note<-:", "map")
        case.same(table.DataBodyRange.Cells(1, 3).Value, 1, "nothing written")
        run("Fill", "optSkip", True)
        case.same("1 cell written." in run("ClickCopy_"), True, "then the rest")
        case.same(table.DataBodyRange.Cells(1, 3).Value, 6, "written")


def refusals(case):
    case.put("A1", [["Name", "Paid"], ["Ali", 5]])

    with window(case) as run:
        case.ws.Range("A1").Select()
        case.same("no table" in run("ClickTransfer", False), True, "no table")
        table = tables(case)
        run("OpenWindow", case.ws.Range("A1"))
        case.same("key" in run("ClickCopy_"), True, "no key")
        run("Fill", "cboTargetKey", "Name")
        case.same("key" in run("ClickCopy_"), True, "no source key")
        run("Fill", "cboSourceKey", "Name")
        case.same("at least one" in run("ClickCopy_"), True, "nothing linked")
        link(run, 1, "Paid")
        run("Fill", "cboTakes", "(not copied)")
        case.same("at least one" in run("ClickCopy_"), True, "unlinked again")
        table.HeaderRowRange.Cells(1, 1).Select()
        case.same(run("OpenWindow", table.Range.Cells(1, 1)), "", "a table into itself, when it is the only one")


def from_the_toolbox(case):
    table = tables(case)

    with window(case) as run:
        case.ws.Range("A2").Select()
        case.same(run("ClickTransfer", True), "shown2 cells written.", "messages")
        case.same([row[2] for row in table.DataBodyRange.Value], [5, 7], "values")
        case.same(run("coreUndo.HasSnapshot"), True, "Ctrl+Z")
        run("UndoLastTool")
        case.same([row[2] for row in table.DataBodyRange.Value], [1, 2], "undone")
        case.same(run("ClickTransfer", False), "shown", "closed without a copy")
        case.same(run("coreUndo.HasSnapshot"), False, "nothing to undo")


def layout(case):
    project = case.app.Workbooks(case.addin_name).VBProject
    form = project.VBComponents("frmTransfer")
    controls = [(c.Name, c.Left, c.Top, c.Left + c.Width, c.Top + c.Height) for c in form.Designer.Controls]
    inside = form.Properties("InsideWidth").Value, form.Properties("InsideHeight").Value

    for index, (name, left, top, right, bottom) in enumerate(controls):
        case.same(right <= inside[0] and bottom <= inside[1], True, f"{name} inside {inside}")

        for other, left2, top2, right2, bottom2 in controls[index + 1 :]:
            overlap = min(right, right2) - max(left, left2) > 0.5 and min(bottom, bottom2) - max(top, top2) > 0.5
            case.same(overlap, False, f"{name} over {other}")


def own_row(case):
    tabs = case.app.Workbooks(case.addin_name).VBProject.VBComponents("frmAdvancedCopy").Designer.Controls("mpTabs")
    controls = {c.Name: (c.Top, c.Top + c.Height) for c in tabs.Pages("pgLookups").Controls}
    top, bottom = controls["btnTransfer"]
    beside = [name for name, (top2, bottom2) in controls.items()
              if name != "btnTransfer" and min(bottom, bottom2) > max(top, top2)]
    case.same(beside, [], "nothing beside the button")
    case.same(controls["txtTextSeparator"][1] <= controls["sepTransfer"][0] < top, True, "a line above it")
    case.same(bottom + 27 <= tabs.Height, True, "no scroll bars")


CASES = {f"copy_into_table_form/{function.__name__}": function for function in (
    starting_map, changing, one_column, other_key, cancelled_keeps_map, refusals, from_the_toolbox, layout, own_row)}
