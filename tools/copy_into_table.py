"""Put "Copy into a table" into build/Advanced Copy.xlam, from addins/ and src/advanced-copy/.

copy_into_table.py             builds it, for check.py advanced-copy
copy_into_table.py --publish   moves the built (and checked) file to addins/
"""

import shutil
import sys
import tempfile
from pathlib import Path

from build import ROOT, add_form, excel, system_text
from similar_names import PUBLISHED, TARGET, apply_changes, publish

SOURCE = ROOT / "src" / "advanced-copy"

# (module, text it holds exactly once, what comes in its place)
CHANGES = [
    ("svcLookup", "Private Function LiteralKey(", "Public Function LiteralKey("),
    (
        "frmAdvancedCopy",
        "'   * Similar names: the algorithm, the score and its separator, and a dropdown in one cell.\n",
        "'   * Similar names: the algorithm, the score and its separator, and a dropdown in one cell.\n"
        "'\n"
        "' CHANGED 2026-12-28 (asked by the user)\n"
        "'   * Copy into a table: several columns at once, by a key (frmTransfer, svcTransfer).\n",
    ),
    (
        "frmAdvancedCopy",
        "Private Sub cboTableSheet_Change()\n",
        """Public Sub btnTransfer_Click()

    Const TOOL_NAME As String = "Copy into a table"

    Dim problem As String

    On Error GoTo Failed

    If Not StartTool(True) Then Exit Sub

    problem = frmTransfer.Prepare(svcTransfer.SourceRange(toolRange))

    If problem <> "" Then
        Unload frmTransfer
        MsgBox problem, vbExclamation, TOOL_NAME

        Exit Sub
    End If

    Me.Hide
    frmTransfer.Show
    Unload frmTransfer
    FinishTool TOOL_NAME, ""

    Exit Sub

Failed:
    coreErrors.HandleFailure TOOL_NAME
    CloseAfterFailure

End Sub

Private Sub cboTableSheet_Change()
""",
    ),
]


def import_module(project, path, folder):
    file = Path(folder) / path.name
    file.write_bytes(system_text(path).encode("mbcs"))

    if project.VBComponents.Import(str(file)).Name != path.stem:
        sys.exit(f"{PUBLISHED.name} already holds {path.stem}")


def remove_older(project):
    """The parts of an earlier build of this tool. True when there was one."""
    if "svcTransfer" not in [component.Name for component in project.VBComponents]:
        return False

    for name in ("svcTransfer", "frmTransfer"):
        component = project.VBComponents(name)

        # the name stays taken until the file is saved
        component.Name = name + "Old"
        project.VBComponents.Remove(component)

    page = project.VBComponents("frmAdvancedCopy").Designer.Controls("mpTabs").Pages("pgLookups")

    for name in [control.Name for control in page.Controls]:
        if name in ("btnTransfer", "sepTransfer"):
            page.Controls.Remove(name)

    return True


def add_window(project):
    """The form, and its button in a row of its own at the end of the Lookups tab."""
    add_form(project, SOURCE / "frmTransfer.json")
    main_form = project.VBComponents("frmAdvancedCopy")
    tabs = main_form.Designer.Controls("mpTabs")
    page = tabs.Pages("pgLookups")
    like, like_line = page.Controls("btnFromTo"), page.Controls("sepFromTo")

    for control in project.VBComponents("frmTransfer").Designer.Controls:
        control.Font.Name, control.Font.Size = like.Font.Name, like.Font.Size

    end = max(control.Top + control.Height for control in page.Controls)
    last_tab = max(control.TabIndex for control in page.Controls)

    line = page.Controls.Add("Forms.Label.1", "sepTransfer", True)
    line.Left, line.Top, line.Width, line.Height = like_line.Left, end + 3, like_line.Width, like_line.Height
    line.Caption = ""
    line.BackColor, line.BackStyle = like_line.BackColor, like_line.BackStyle
    line.BorderStyle, line.SpecialEffect = like_line.BorderStyle, like_line.SpecialEffect
    line.TabIndex = last_tab + 1

    button = page.Controls.Add("Forms.CommandButton.1", "btnTransfer", True)
    button.Left, button.Top, button.Width, button.Height = like.Left, end + 7, like.Width, like.Height
    button.Font.Name, button.Font.Size = like.Font.Name, like.Font.Size
    button.Caption = "Copy into a table..."
    button.ControlTipText = (
        "Copies columns of the selected cells (with their header row) into a table, on the rows with the same key. "
        "Opens a window to link the columns."
    )
    button.TabIndex = last_tab + 2

    # 21 for the tab strip and the borders, 6 more or the tab shows scroll bars (MeasureDesign)
    grow = button.Top + button.Height + 27 - tabs.Height

    if grow > 0:
        below = [c for c in main_form.Designer.Controls if c.Parent.Name == "frmAdvancedCopy" and c.Top >= tabs.Top + tabs.Height - 1]

        for control in below:
            control.Top += grow

        tabs.Height += grow
        main_form.Properties("Height").Value += grow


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
            if not remove_older(book.VBProject):
                apply_changes(book.VBProject, CHANGES)

            import_module(book.VBProject, SOURCE / "svcTransfer.bas", tmp)
            add_window(book.VBProject)
            book.Save()

        finally:
            book.Close(False)

        shutil.copyfile(work, TARGET)

    print(f"Built {TARGET}")


if __name__ == "__main__":
    main()
