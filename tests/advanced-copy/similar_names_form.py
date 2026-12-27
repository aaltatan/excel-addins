"""The similar names options of frmAdvancedCopy, loaded but never shown, in a copy of the add-in that opens no window."""

from contextlib import contextmanager

NEW = {"cboFuzzyAlgorithm", "chkFuzzyShowScore", "lblFuzzySeparator", "txtFuzzySeparator", "chkFuzzyDropdown"}

# (module, start of a line, what the copy has in its place)
CHANGES = [
    # the user's own window size and last tab are never touched
    ("coreMemory", "Private Const SECTION_NAME As String =", 'Private Const SECTION_NAME As String = "AdvancedCopyTests"'),
    ("frmAdvancedCopy", 'Set names = AskRange("Select the names to search in", "Fuzzy")', "Set names = nextRange"),
    ("frmAdvancedCopy", "MsgBox \"Type the minimum score in % and a whole number of names.\"", 'notes = "asked for numbers"'),
]

PROBE = """
Option Explicit

Public nextRange As Range
Public notes As String
Public handed As Variant

Public Function Recorded(ParamArray given() As Variant) As String

    Dim index As Long
    Dim plain(2 To 9) As Variant

    For index = 2 To 9
        plain(index) = given(index)
    Next index

    handed = plain

End Function

Public Function TakeHanded() As Variant

    TakeHanded = handed
    handed = Empty

End Function

Public Function TakeNotes() As String

    TakeNotes = notes
    notes = ""

End Function

Public Sub Click(ByVal names As Range)

    Set nextRange = names
    frmAdvancedCopy.btnFuzzy_Click

End Sub

Public Sub Fill(ByVal name As String, ByVal value As Variant)

    frmAdvancedCopy.Controls(name).Value = value

End Sub

Public Function Shown(ByVal name As String) As Variant

    Shown = frmAdvancedCopy.Controls(name).Value

End Function

Public Function IsEnabled(ByVal name As String) As Boolean

    IsEnabled = frmAdvancedCopy.Controls(name).Enabled

End Function

Public Function Tip(ByVal name As String) As String

    Tip = frmAdvancedCopy.Controls(name).ControlTipText

End Function

Public Function Listed(ByVal name As String) As String

    Dim index As Long

    For index = 0 To frmAdvancedCopy.Controls(name).ListCount - 1
        Listed = Listed & IIf(index = 0, "", "|") & frmAdvancedCopy.Controls(name).List(index)
    Next index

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
        for module, start, new in CHANGES:
            code = copy.VBProject.VBComponents(module).CodeModule
            lines = code.Lines(1, code.CountOfLines).split("\r\n")
            found = [n for n, line in enumerate(lines, 1) if line.strip().lower().startswith(start.lower())]
            case.same(len(found), 1, f"lines like {start}")
            code.ReplaceLine(found[0], new)

        code = copy.VBProject.VBComponents("frmAdvancedCopy").CodeModule
        text = code.Lines(1, code.CountOfLines)
        case.same(text.count("svcLookup.FuzzyMatch("), 1, "calls of FuzzyMatch")
        code.DeleteLines(1, code.CountOfLines)
        code.AddFromString(text.replace("svcLookup.FuzzyMatch(", "Recorded("))
        copy.VBProject.VBComponents.Add(1).CodeModule.AddFromString(PROBE)

        def run(procedure, *arguments):
            return case.app.Run(f"'{copy.Name}'!{procedure}", *arguments)

        case.ws.Parent.Activate()

        try:
            yield run

        finally:
            run("CloseForm")

    finally:
        copy.Close(False)


def defaults(case):
    with form(case) as run:
        case.same(run("Listed", "cboFuzzyAlgorithm"), "Similarity|Keywords|In order|Straight|Whole words|Fuzzy|Exact", "algorithms")
        got = [run("Shown", name) for name in ("cboFuzzyAlgorithm", "chkFuzzyShowScore", "txtFuzzySeparator", "chkFuzzyDropdown")]
        case.same(got, ["Similarity", True, ";", False], "defaults")


def disabled(case):
    names = ("txtFuzzyScore", "chkFuzzyEveryLetter", "txtFuzzySeparator")

    with form(case) as run:
        case.same([run("IsEnabled", name) for name in names], [True] * 3, "at first")
        run("Fill", "cboFuzzyAlgorithm", "Keywords")
        case.same([run("IsEnabled", name) for name in names], [False, False, True], "Keywords")
        case.same(run("Tip", "cboFuzzyAlgorithm").startswith("Every word, in any order, as part of a word."), True, "tip")
        run("Fill", "cboFuzzyAlgorithm", "Similarity")
        run("Fill", "chkFuzzyShowScore", False)
        case.same([run("IsEnabled", name) for name in names], [True, True, False], "Similarity, no score")


def dropdown(case):
    with form(case) as run:
        def state():
            return run("Shown", "txtFuzzySeparator"), run("Shown", "txtFuzzyBest")

        run("Fill", "chkFuzzyDropdown", True)
        case.same(state(), ("|", "5"), "on")
        run("Fill", "chkFuzzyDropdown", False)
        case.same(state(), (";", "5"), "off")
        run("Fill", "txtFuzzySeparator", " - ")
        run("Fill", "txtFuzzyBest", "3")
        run("Fill", "chkFuzzyDropdown", True)
        case.same(state(), (" - ", "3"), "the user's own stay")


def passes(case):
    case.put("A1", [["Ahmad"]])

    with form(case) as run:
        case.ws.Range("A1").Select()
        run("Click", case.ws.Range("A1"))
        case.same(run("TakeHanded"), (0.8, 1, True, False, -1, True, ";", False), "as it opens")

        for name, value in (("cboFuzzyAlgorithm", "Fuzzy"), ("chkFuzzyDropdown", True), ("chkFuzzyShowScore", False),
                            ("txtFuzzyScore", "")):
            run("Fill", name, value)

        run("Click", case.ws.Range("A1"))
        case.same(run("TakeHanded"), (0, 5, True, False, 4, False, "|", True), "all changed, the unused score empty")

        run("Fill", "txtFuzzyScore", "")
        run("Click", case.ws.Range("A1"))
        case.same((run("TakeNotes"), run("TakeHanded")), ("asked for numbers", None), "Similarity needs its score")


def layout(case):
    tabs = case.app.Workbooks(case.addin_name).VBProject.VBComponents("frmAdvancedCopy").Designer.Controls("mpTabs")
    controls = [(c.Name, c.Left, c.Top, c.Left + c.Width, c.Top + c.Height) for c in tabs.Pages("pgLookups").Controls]
    case.same(NEW - {name for name, *_ in controls}, set(), "the new controls")

    for index, (name, left, top, right, bottom) in enumerate(controls):
        case.same(right <= tabs.Width - 6 and bottom <= tabs.Height - 24, True, f"{name} inside the tab")

        for other, left2, top2, right2, bottom2 in controls[index + 1 :]:
            # rows are 17 high and may touch
            overlap = min(right, right2) - max(left, left2) > 0.5 and min(bottom, bottom2) - max(top, top2) > 0.5
            case.same(overlap, False, f"{name} over {other}")


CASES = {
    "form/defaults": defaults,
    "form/disabled": disabled,
    "form/dropdown": dropdown,
    "form/passes": passes,
    "form/layout": layout,
}
