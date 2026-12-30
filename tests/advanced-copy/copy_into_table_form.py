"""The window of Copy into a table (frmTransfer), filled but never shown, in a copy of the add-in."""

from contextlib import contextmanager

SOURCE = 1  # xlSrcRange
YES = 1  # xlYes

# what the window opens with for tables()
SAME_NAMES = "Name<Name:Keep|paid<Paid:Keep|Total<Total:Keep"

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

Public Sub Pick(ByVal name As String, ByVal index As Long)

    frmTransfer.Controls(name).ListIndex = index

End Sub

Public Sub AddRow()

    frmTransfer.btnAdd_Click

End Sub

Public Sub Remove(ByVal number As Long)

    frmTransfer.RemoveRow number

End Sub

Public Sub LeaveKey()

    frmTransfer.ApplyKey

End Sub

Public Sub ScrollTo(ByVal number As Long)

    frmTransfer.ScrollToRow number

End Sub

Public Function Shown(ByVal name As String) As Variant

    Shown = frmTransfer.Controls(name).Value

End Function

Public Function IsEnabled(ByVal name As String) As Boolean

    IsEnabled = frmTransfer.Controls(name).Enabled

End Function

' The rows on screen: column<source:when filled.
Public Function Map() As String

    Dim number As Long
    Dim item As Object

    For Each item In frmTransfer.Controls

        If item.Name Like "cboColumn#*" Then

            If item.Visible Then number = number + 1

        End If

    Next item

    Dim index As Long

    For index = 1 To number
        Map = Map & IIf(index = 1, "", "|") & frmTransfer.Controls("cboColumn" & index).Text & "<" & _
              frmTransfer.Controls("cboFrom" & index).Text & ":" & frmTransfer.Controls("cboRule" & index).Text
    Next index

End Function

Public Function Choices(ByVal name As String) As String

    Dim index As Long

    With frmTransfer.Controls(name)

        For index = 0 To .ListCount - 1
            Choices = Choices & IIf(index = 0, "", "|") & .List(index)
        Next index

    End With

End Function

Public Function RowInSight(ByVal number As Long) As Boolean

    With frmTransfer.Controls("cboColumn" & number)
        RowInSight = .Top >= frmTransfer.Controls("fraRows").ScrollTop And _
                     .Top + .Height <= frmTransfer.Controls("fraRows").ScrollTop + frmTransfer.Controls("fraRows").InsideHeight
    End With

End Function

Public Sub LinkPaid()

    Fill "cboTargetKey", "Name"
    Fill "cboSourceKey", "Name"
    LeaveKey
    Fill "cboRule1", "Replace"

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


def link(run, row, column, source, filled="Replace"):
    run("Fill", f"cboColumn{row}", column)
    run("Fill", f"cboFrom{row}", source)
    run("Fill", f"cboRule{row}", filled)


def clear_rows(run):
    while run("Map") != "<:Keep":
        run("Remove", 1)


def open_with_key(case, run):
    """The window, with Name as the key on both sides and one empty row."""
    run("OpenWindow", case.ws.Range("A1"))
    run("Fill", "cboTargetKey", "Name")
    run("Fill", "cboSourceKey", "Name")
    run("LeaveKey")
    clear_rows(run)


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
        case.same(run("Map"), SAME_NAMES, "a row for each column with the same name, in table order")
        run("Fill", "cboTargetKey", "Name")
        case.same(run("Map"), SAME_NAMES, "passing over a column removes nothing")
        run("LeaveKey")
        case.same(run("Map"), "paid<Paid:Keep|Total<Total:Keep", "the key's own row goes")
        case.same(run("Choices", "cboColumn1"), "Id|paid|Note", "the key is no choice")
        case.same(run("Choices", "cboFrom1"), "Name|Paid|Total|Memo", "every source column")
        case.same(run("Shown", "cboSourceKey"), "", "the source key is not guessed")
        case.same((run("Shown", "optCancel"), run("Shown", "txtJoin")), (True, ", "), "defaults")
        case.same([run("IsEnabled", name) for name in ("btnAdd", "txtJoin")], [True, False], "no Join yet")


def same_names_copied(case):
    """Straight from opening: the key, then Copy. Total has a formula, so Keep leaves it alone."""
    table = tables(case)
    table.DataBodyRange.Cells(2, 3).ClearContents()

    with window(case) as run:
        run("OpenWindow", case.ws.Range("A1"))
        run("Fill", "cboTargetKey", "Name")
        run("Fill", "cboSourceKey", "Name")
        case.same(run("ClickCopy_"), "1 cell written.", "message")
        case.same([(row[2], row[3]) for row in table.DataBodyRange.Value], [(1, 2), (7, 14)], "values")
        case.same(table.DataBodyRange.Cells(1, 4).HasFormula, True, "formula")


def changed_row_is_not_dropped(case):
    """A row the user changed is theirs: the key empties its column, and Copy then tells them."""
    tables(case)

    for name, value, left in (("cboRule1", "Sum", "<Name:Sum"), ("cboFrom1", "Memo", "<Memo:Keep")):

        with window(case) as run:
            run("OpenWindow", case.ws.Range("A1"))
            run("Fill", name, value)
            run("Fill", "cboTargetKey", "Name")
            run("Fill", "cboSourceKey", "Name")
            case.same(run("ClickCopy_"), "Row 1 is not complete: choose both columns, or remove it.", name)
            case.same(run("Map"), f"{left}|paid<Paid:Keep|Total<Total:Keep", name)

    with window(case) as run:
        run("OpenWindow", case.ws.Range("A1"))
        run("Fill", "cboRule2", "Sum")
        run("Remove", 1)
        run("Fill", "cboTargetKey", "paid")
        run("LeaveKey")
        case.same(run("Map"), "<Paid:Sum|Total<Total:Keep", "also after it moved up")
        run("Fill", "cboTargetKey", "Total")
        run("LeaveKey")
        run("Remove", 1)
        case.same(run("Map"), "<:Keep", "the last one leaves an empty row")


def only_the_key_matches(case):
    case.put("A1", [["Name", "Paid"], ["Ali", 5]])
    case.put("H1", [["Name", "Amount"], ["Ali", None]])
    case.ws.ListObjects.Add(SOURCE, case.ws.Range("H1:I2"), None, YES)

    with window(case) as run:
        run("OpenWindow", case.ws.Range("A1"))
        case.same(run("Map"), "Name<Name:Keep", "opens")
        run("Fill", "cboTargetKey", "Name")
        run("LeaveKey")
        case.same(run("Map"), "<:Keep", "an empty row in its place")


def same_name(case):
    tables(case)

    with window(case) as run:
        open_with_key(case, run)
        run("Fill", "cboColumn1", "paid")
        case.same(run("Map"), "paid<Paid:Keep", "filled in, capital or small letters alike")
        run("Fill", "cboColumn1", "Note")
        case.same(run("Map"), "Note<:Keep", "the guess does not stay")
        run("Fill", "cboFrom1", "Memo")
        run("Fill", "cboColumn1", "Total")
        case.same(run("Map"), "Total<Memo:Keep", "the user's choice stays")


def line_break_in_header(case):
    """The text of a list gives a line break as CR LF, its items as the cell has it."""
    case.put("A1", [["Name", "Net\nAmount"], ["Ali", 5]])
    case.put("H1", [["Name", "Net\nAmount"], ["Ali", None]])
    table = case.ws.ListObjects.Add(SOURCE, case.ws.Range("H1:I2"), None, YES)

    with window(case) as run:
        open_with_key(case, run)
        run("Pick", "cboColumn1", 0)
        case.same([run("Shown", name) for name in ("cboColumn1", "cboFrom1")], ["Net\r\nAmount"] * 2, "chosen, and its source")
        case.same(run("ClickCopy_"), "1 cell written.", "message")
        case.same(table.DataBodyRange.Cells(1, 2).Value, 5, "value")


def used_columns(case):
    tables(case)

    with window(case) as run:
        open_with_key(case, run)
        run("Fill", "cboColumn1", "paid")
        run("AddRow")
        case.same(run("Choices", "cboColumn2"), "Id|Total|Note", "a used column is no choice")
        case.same(run("Choices", "cboColumn1"), "Id|paid|Total|Note", "but in its own row")
        run("Fill", "cboColumn2", "Id")
        case.same(run("Choices", "cboColumn1"), "paid|Total|Note", "the first row follows")
        run("AddRow")
        case.same(run("IsEnabled", "btnAdd"), True, "one more fits")
        run("AddRow")
        case.same(run("IsEnabled", "btnAdd"), False, "a row for each column")
        case.same(run("Map"), "paid<Paid:Keep|Id<:Keep|<:Keep|<:Keep", "rows")


def removing(case):
    tables(case)

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "paid", "Paid", "Sum")
        run("AddRow")
        link(run, 2, "Total", "Total")
        run("AddRow")
        link(run, 3, "Note", "Memo", "Join")
        run("Remove", 2)
        case.same(run("Map"), "paid<Paid:Sum|Note<Memo:Join", "the others keep theirs")
        case.same(run("IsEnabled", "txtJoin"), True, "still a Join")
        case.same(run("Choices", "cboColumn1"), "Id|paid|Total", "Total is free again")
        run("Remove", 2)
        run("Remove", 1)
        case.same(run("Map"), "<:Keep", "the only row is emptied")
        case.same(run("IsEnabled", "txtJoin"), False, "no Join")
        run("AddRow")
        case.same(run("Map"), "<:Keep|<:Keep", "nothing left from before")


def half_filled(case):
    table = tables(case)
    message = "Row 2 is not complete: choose both columns, or remove it."

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "paid", "Paid")
        run("AddRow")
        run("Fill", "cboColumn2", "Note")
        case.same(run("ClickCopy_"), message, "no source")
        case.same([(row[2], row[4]) for row in table.DataBodyRange.Value], [(1, "a"), (2, None)], "nothing written")
        case.same(run("Map"), "paid<Paid:Replace|Note<:Keep", "rows kept")
        run("Remove", 2)
        run("AddRow")
        run("Fill", "cboFrom2", "Memo")
        case.same(run("ClickCopy_"), message, "no table column")
        run("Remove", 2)
        run("AddRow")
        case.same(run("ClickCopy_"), "2 cells written.", "an empty row is ignored")


def key_takes_column(case):
    table = tables(case)

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "paid", "Paid", "Keep")
        run("Fill", "cboTargetKey", "paid")
        run("Fill", "cboTargetKey", "Id")
        run("LeaveKey")
        case.same(run("Map"), "paid<Paid:Keep", "passing over a column empties nothing")
        case.same(run("Choices", "cboColumn1"), "Name|paid|Total|Note", "the old key is a choice")
        run("Fill", "cboTargetKey", "paid")
        case.same(run("ClickCopy_"), "Row 1 is not complete: choose both columns, or remove it.", "message")
        case.same(run("Map"), "<Paid:Keep", "the key's column leaves the row")
        case.same([row[2] for row in table.DataBodyRange.Value], [1, 2], "nothing written")


def other_table(case):
    tables(case)
    case.put("A10", [["City", "Paid"], ["Hama", 1]])
    case.ws.ListObjects.Add(SOURCE, case.ws.Range("A10:B11"), None, YES).Name = "Cities"

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "paid", "Paid", "Join")
        run("AddRow")
        run("Fill", "cboTable", "Cities")
        case.same(run("Map"), "Paid<Paid:Keep", "its own rows")
        case.same((run("Shown", "cboTargetKey"), run("Shown", "cboSourceKey")), ("", ""), "no key")
        case.same(run("Choices", "cboColumn1"), "City|Paid", "its columns")
        case.same(run("IsEnabled", "txtJoin"), False, "no Join")


def many_rows(case):
    case.put("A1", [["Key", "Value"], ["a", 1]])
    case.put("H1", [[f"C{number}" for number in range(1, 13)], [None] * 12])
    case.ws.ListObjects.Add(SOURCE, case.ws.Range("H1:S2"), None, YES)

    with window(case) as run:
        run("OpenWindow", case.ws.Range("A1"))
        case.same(run("Map"), "<:Keep", "no same name: one empty row")
        run("Fill", "cboTargetKey", "C1")
        run("LeaveKey")

        while run("IsEnabled", "btnAdd") and run("Map").count("|") < 20:
            run("AddRow")

        case.same(run("Map").count("|") + 1, 11, "a row for each column but the key")
        case.same((run("RowInSight", 1), run("RowInSight", 11)), (False, True), "Add shows the new row")
        run("ScrollTo", 1)
        case.same((run("RowInSight", 1), run("RowInSight", 11)), (True, False), "back up")
        run("ScrollTo", 8)
        case.same(run("RowInSight", 8), True, "down to a row")


def reopened(case):
    tables(case)

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "paid", "Paid")
        run("AddRow")
        run("OpenWindow", case.ws.Range("A1"))
        case.same(run("Map"), SAME_NAMES, "nothing from before")


def changing(case):
    table = tables(case)

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "paid", "Paid")
        run("AddRow")
        link(run, 2, "Note", "Memo", "Join")
        run("Fill", "cboRule1", "Sum")
        case.same(run("Map"), "paid<Paid:Sum|Note<Memo:Join", "map")
        case.same(run("IsEnabled", "txtJoin"), True, "separator")
        run("Fill", "txtJoin", "\\n")
        case.same(run("ClickCopy_"), "4 cells written.", "message")
        case.same([(row[2], row[3], row[4]) for row in table.DataBodyRange.Value],
                  [(6, 12, "a\ncash"), (9, 18, "card")], "values")


def one_column(case):
    table = tables(case)

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "Note", "Memo")
        case.same(run("ClickCopy_"), "2 cells written.", "message")
        case.same([(row[2], row[4]) for row in table.DataBodyRange.Value], [(1, "cash"), (2, "card")], "only Note")


def cancelled_keeps_map(case):
    table = tables(case)
    case.ws.Range("A3").Value = "Omar"

    with window(case) as run:
        open_with_key(case, run)
        link(run, 1, "paid", "Paid", "Sum")
        message = run("ClickCopy_")
        case.same("Nothing was copied" in message and '"Omar"' in message, True, message)
        case.same(run("Map"), "paid<Paid:Sum", "map")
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
        clear_rows(run)
        case.same(run("ClickCopy_"), "Add at least one column to copy.", "nothing linked")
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
    starting_map, same_names_copied, changed_row_is_not_dropped, only_the_key_matches,
    same_name, line_break_in_header, used_columns, removing, half_filled, key_takes_column, other_table, many_rows, reopened,
    changing, one_column, cancelled_keeps_map, refusals, from_the_toolbox, layout, own_row)}
