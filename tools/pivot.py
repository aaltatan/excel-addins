"""Put "Long list to table" into build/Advanced Copy.xlam, from addins/ and src/advanced-copy/.

pivot.py             builds it, for check.py advanced-copy
pivot.py --publish   moves the built (and checked) file to addins/

It can run again on its own result: the modules are replaced, and the button is added only once.
"""

import shutil
import sys
import tempfile
from pathlib import Path

from build import excel
from copy_into_table import SOURCE, import_module, remove_older
from form_grid import arrange, set_keys
from similar_names import PUBLISHED, TARGET, apply_changes, publish

MODULES = ("svcTransfer.bas", "svcPivot.bas")

# (module, text it holds exactly once, what comes in its place)
CHANGES = [
    (
        "frmAdvancedCopy",
        "'   * The size is remembered as GridWidth / GridHeight, so the window opens at the new size once.\n",
        "'   * The size is remembered as GridWidth / GridHeight, so the window opens at the new size once.\n"
        "'\n"
        "' CHANGED 2026-12-31 (asked by the user)\n"
        "'   * Long list to table: a long list as rows and columns, summed or joined (svcPivot).\n",
    ),
    (
        "frmAdvancedCopy",
        "Public Sub btnPasteVisible_Click()\n",
        '''\
Public Sub btnPivot_Click()

    Const TOOL_NAME As String = "Long list to table"

    Dim built As Variant
    Dim corner As Range

    On Error GoTo Failed

    If Not StartTool(True) Then Exit Sub

    built = svcPivot.TableOf(toolRange, chkPivotTitles.Value, optPivotSum.Value, _
                             Replace(txtPivotSeparator.Text, "\\n", vbLf))

    If built(0) <> "" Then
        MsgBox built(0), vbExclamation, TOOL_NAME

        Exit Sub
    End If

    If optPivotClipboard.Value Then
        FinishTool TOOL_NAME, CopyText(svcPivot.TextOf(built(1)))

        Exit Sub
    End If

    Me.Hide
    Set corner = AskRange("Click the top left cell for the new table", "Pivot")

    If corner Is Nothing Then
        Unload Me

        Exit Sub
    End If

    FinishTool TOOL_NAME, svcPivot.WriteTable(corner, built(1))

    Exit Sub

Failed:
    coreErrors.HandleFailure TOOL_NAME
    CloseAfterFailure

End Sub

Public Sub btnPasteVisible_Click()
''',
    ),
]

# (kind, name, caption or text, group, chosen at first, tip); form_grid.py gives them their places
CONTROLS = [
    ("CommandButton", "btnPivot", "Long list to table", "", None,
     "Turns a long list into rows and columns. The last column is the value, the one before it gives the titles "
     "across the top, and the others label the rows. Hidden rows are read too."),
    ("OptionButton", "optPivotCells", "Into cells", "PivotTo", True,
     "Asks for the top left cell and writes there, over empty cells only"),
    ("OptionButton", "optPivotClipboard", "Clipboard", "PivotTo", False,
     "Copies the table. Excel drops the zeros of codes such as 007 when you paste it: use Into cells for those"),
    ("CheckBox", "chkPivotTitles", "First row is titles", "", True,
     "The first row of the list holds the names of its columns"),
    ("OptionButton", "optPivotSum", "Sum", "PivotNumbers", True,
     "Several numbers for one cell are added. Texts and dates are always joined"),
    ("OptionButton", "optPivotJoin", "Join", "PivotNumbers", False,
     "Several numbers for one cell are written one after the other, with the separator"),
    ("Label", "lblPivotSeparator", "Separator", "", None, ""),
    ("TextBox", "txtPivotSeparator", ", ", "", None, "Between joined values; \\n is a line break"),
]


def add_controls(project):
    page = project.VBComponents("frmAdvancedCopy").Designer.Controls("mpTabs").Pages("pgCopy")
    like = page.Controls("btnUnpivot")

    for kind, name, text, group, chosen, tip in CONTROLS:
        control = page.Controls.Add(f"Forms.{kind}.1", name, True)
        control.Font.Name, control.Font.Size = like.Font.Name, like.Font.Size
        control.ControlTipText = tip

        if kind == "TextBox":
            control.Value = text

        else:
            control.Caption = text

        if group:
            control.GroupName = group

        if chosen is not None:
            control.Value = chosen


def main():
    if "--publish" in sys.argv[1:]:
        return publish()

    TARGET.parent.mkdir(exist_ok=True)

    # so that a failed run leaves no older one for check.py to pass
    TARGET.unlink(missing_ok=True)

    with excel() as app, tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / PUBLISHED.name
        shutil.copyfile(PUBLISHED, work)
        book = app.Workbooks.Open(str(work))

        try:
            project = book.VBProject
            remove_older(project, MODULES)

            for name in MODULES:
                import_module(project, SOURCE / name, tmp)

            code = project.VBComponents("frmAdvancedCopy").CodeModule

            if "btnPivot_Click" not in code.Lines(1, code.CountOfLines):
                apply_changes(project, CHANGES)
                add_controls(project)

            set_keys(project)
            arrange(project)
            book.Save()

        finally:
            book.Close(False)

        shutil.copyfile(work, TARGET)

    print(f"Built {TARGET}")


if __name__ == "__main__":
    main()
