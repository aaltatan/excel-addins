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


def add_window(project):
    """The form, and its button in the free place under "From / to a table"."""
    add_form(project, SOURCE / "frmTransfer.json")
    page = project.VBComponents("frmAdvancedCopy").Designer.Controls("mpTabs").Pages("pgLookups")
    like = page.Controls("btnFromTo")

    for control in project.VBComponents("frmTransfer").Designer.Controls:
        control.Font.Name, control.Font.Size = like.Font.Name, like.Font.Size

    button = page.Controls.Add("Forms.CommandButton.1", "btnTransfer", True)
    button.Left, button.Top, button.Width, button.Height = like.Left, like.Top + 19, like.Width, like.Height
    button.Font.Name, button.Font.Size = like.Font.Name, like.Font.Size
    button.Caption = "Copy into a table..."
    button.ControlTipText = (
        "Copies columns of the selected cells (with their header row) into a table, on the rows with the same key. "
        "Opens a window to link the columns; the lists beside this button are not used."
    )
    button.TabIndex = like.TabIndex + 1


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
