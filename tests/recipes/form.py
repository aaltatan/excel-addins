"""The form, loaded and filled but never shown: what would open a window is replaced in a copy of the add-in."""

import hashlib
import runpy
import shutil
from contextlib import contextmanager
from pathlib import Path

import win32con
import win32gui
import win32process

FOLDERS = runpy.run_path(str(Path(__file__).with_name("folders.py")))
log_of, names = FOLDERS["log_of"], FOLDERS["names"]
keeps_clipboard = runpy.run_path(str(Path(__file__).with_name("files.py")))["keeps_clipboard"]

FIRST = "(first sheet)"
YES, NO = 6, 7
MANUAL, AUTOMATIC = -4135, -4105
UNSAVED = "The recipe has steps that are not saved. Go on without saving them?"
NOT_ADDED = "The step was not added.\r\n"
STAYS = "The sheet and the header row stay as they were.\r\n"

TOOLS = ["Clean text", "Remove characters", "Find and replace", "Regex replace", "Read text as dates", "Date parts",
         "Hijri / Gregorian", "Fill blanks down", "Delete blank rows", "Rename column", "Delete column"]

PICK_FILE = 'picked = Application.GetOpenFilename(FILE_FILTER, Title:="A file like those the recipe is for")'
PICK_FILES = 'picked = Application.GetOpenFilename(FILE_FILTER, Title:="Files to run the recipe on", MultiSelect:=True)'
RUN = "result = svcRecipeFolder.RunFiles(files, recipePath)"

# (module, line, what the copy has in its place)
CHANGES = [
    # the user's own recipes are neither read nor changed
    ("svcRecipeBuild", 'RecipeFolder = CreateObject("WScript.Shell").SpecialFolders("MyDocuments") & "\\" & FOLDER_NAME',
     "RecipeFolder = testFolder"),
    ("frmRecipes", 'If message <> "" Then MsgBox message, vbInformation, TITLE', 'If message <> "" Then Note message'),
    ("frmRecipes", "Confirmed = (MsgBox(question, vbYesNo + vbQuestion + vbDefaultButton2, TITLE) = vbYes)",
     "Confirmed = (Answered(question) = vbYes)"),
    ("frmRecipes", PICK_FILE, "picked = nextPick"),
    ("frmRecipes", PICK_FILES, "picked = nextPick"),
    ("frmRecipes", "If .Show Then PickedFolder = .SelectedItems(1)", "PickedFolder = nextPick"),
    ("uiAddin", "frmRecipes.Show", 'Note "form"'),
    ("coreErrors", 'MsgBox toolName & " stopped:" & vbCrLf & errorText & " (" & errorNumber & ")", vbExclamation, toolName',
     'Note "error: " & errorText'),
]

STATUS = 'Application.StatusBar = "Recipe: file " & fileIndex & " of " & fileCount'

PROBE = """
Option Explicit

Public testFolder As String
Public nextPick As Variant
Private answer As Long
Private notes As String
Private stopAtFile As Long
Private stopByBox As Boolean

Public Sub SetUp(ByVal folder As String)

    testFolder = folder

End Sub

Public Sub PickNext(ByVal picked As Variant, ByVal newAnswer As Long)

    nextPick = picked
    answer = newAnswer

End Sub

Public Sub Note(ByVal text As String)

    notes = notes & IIf(notes = "", "", "||") & text

End Sub

Public Function TakeNotes() As String

    TakeNotes = notes
    notes = ""

End Function

Public Function Answered(ByVal question As String) As Long

    Note question
    Answered = answer

End Function

Public Sub Click(ByVal name As String)

    frmRecipes.Controls(name).Value = True

End Sub

Public Sub Fill(ByVal name As String, ByVal value As Variant)

    frmRecipes.Controls(name).Value = value

End Sub

Public Sub Choose(ByVal name As String, ByVal index As Long)

    If name = "lstOption1" Then
        frmRecipes.Controls(name).Selected(index) = True
    Else
        frmRecipes.Controls(name).ListIndex = index
    End If

End Sub

Public Function ListedIn(ByVal name As String) As String

    Dim index As Long

    For index = 0 To frmRecipes.Controls(name).ListCount - 1
        ListedIn = ListedIn & IIf(index = 0, "", "||") & frmRecipes.Controls(name).List(index)
    Next index

End Function

Public Function Shown(ByVal name As String) As Variant

    Shown = frmRecipes.Controls(name).Value

End Function

Public Function CaptionOf(ByVal name As String) As String

    CaptionOf = frmRecipes.Controls(name).Caption

End Function

' The visible controls, with what the labels and buttons say.
Public Function VisibleOnes() As String

    Dim control As Object

    For Each control In frmRecipes.Controls

        If control.Visible Then VisibleOnes = VisibleOnes & "||" & control.Name
    Next control

    VisibleOnes = VisibleOnes & "||"

End Function

Public Function EnabledOnes() As String

    Dim control As Object

    For Each control In frmRecipes.Controls

        If control.Enabled And Not TypeOf control Is MSForms.Label Then
            EnabledOnes = EnabledOnes & IIf(EnabledOnes = "", "", " ") & control.Name
        End If

    Next control

End Function

Public Sub CloseForm()

    Unload frmRecipes

End Sub

Public Function OpenForms() As Long

    OpenForms = VBA.UserForms.Count

End Function

Public Sub StopAt(ByVal fileIndex As Long, ByVal byBox As Boolean)

    stopAtFile = fileIndex
    stopByBox = byBox

End Sub

' What clicks do that the run lets through.
Public Sub DuringRun(ByVal fileIndex As Long)

    If fileIndex <> stopAtFile Then Exit Sub

    Note "enabled: " & EnabledOnes()
    Note frmRecipes.lblRun.Caption
    frmRecipes.Controls("btnRunFiles").Value = True
    frmRecipes.Controls("btnSample").Value = True

    If stopByBox Then
        Unload frmRecipes
    Else
        frmRecipes.Controls("btnCancel").Value = True
    End If

    Note "forms: " & VBA.UserForms.Count

End Sub

Public Function StateOf() As Variant

    StateOf = Array(Application.ScreenUpdating, Application.EnableEvents, Application.Calculation, _
                    UCase$(Application.StatusBar), Application.EnableCancelKey, Application.DisplayAlerts, _
                    Application.CalculationInterruptKey, Application.AutomationSecurity)

End Function
"""


class Form:
    """The form in the copy of the add-in; the names are those of its controls."""

    def __init__(self, t, copy):
        self.t = t
        self.copy = copy
        self.folder = t.tmp / "Excel Recipes"

    def run(self, procedure, *arguments):
        return self.t.app.Run(f"'{self.copy.Name}'!{procedure}", *arguments)

    def click(self, name, picked=False, answer=NO):
        """The messages that a click gives. picked: the file, or the name to save under."""
        if name == "btnSave" and picked is not False:
            self.run("Fill", "txtName", picked)

        self.run("PickNext", picked, answer)
        self.run("Click", name)

        return self.run("TakeNotes")

    def listed(self, name):
        text = self.run("ListedIn", name)

        return text.split("||") if text else []

    def tool(self, name):
        self.run("Choose", "cboTool", TOOLS.index(name))

    def column(self, name):
        self.run("Choose", "cboColumn", self.listed("cboColumn").index(name))

    def sample(self, path, answer=NO):
        return self.click("btnSample", str(path), answer)

    def add(self, tool, column=None, option=None, target=None):
        """Chooses the tool and more, and clicks Add. option: a text, or numbers in the list."""
        self.tool(tool)

        if column is not None:
            self.column(column)

        if isinstance(option, str):
            self.run("Fill", "txtOption1", option)
        elif option is not None:
            for index in option:
                self.run("Choose", "lstOption1" if tool in ("Clean text", "Remove characters", "Date parts")
                         else "cboOption1", index)

        if target is not None:
            self.run("Fill", "txtTarget", target)

        return self.click("btnAdd")

    def books(self):
        """The temporary copies that are open."""
        return [book for book in self.t.app.Workbooks if book.Name not in self.others]

    def cells(self):
        """The rows of the one temporary copy."""
        copies = self.books()
        self.t.same(len(copies), 1, "temporary copies")
        self.t.same(copies[0].Worksheets.Count, 1, "sheets of the copy")
        rows = copies[0].Worksheets(1).UsedRange.Value2

        return [list(row) for row in rows]


@contextmanager
def form(t, *changes):
    path = t.tmp / "Form.xlam"

    # some cases before leave it on, and SaveCopyAs then asks about personal information
    t.app.DisplayAlerts = False
    t.app.Workbooks(t.addin_name).SaveCopyAs(str(path))
    copy = t.app.Workbooks.Open(str(path))

    try:
        for module, old, new in [*CHANGES, *changes]:
            lines = copy.VBProject.VBComponents(module).CodeModule
            # the VBA editor gives a name one spelling, upper and lower case, in the whole project
            numbers = [
                n for n in range(1, lines.CountOfLines + 1) if lines.Lines(n, 1).strip().lower() == old.lower()
            ]
            t.same(len(numbers), 1, f"lines like {old}")
            lines.ReplaceLine(numbers[0], new)

        copy.VBProject.VBComponents.Add(1).CodeModule.AddFromString(PROBE)
        f = Form(t, copy)
        f.others = [book.Name for book in t.app.Workbooks] + [copy.Name]
        f.run("SetUp", str(f.folder))
        state = f.run("StateOf")

        try:
            yield f

        finally:
            f.run("TakeNotes")
            f.run("PickNext", False, YES)
            f.run("CloseForm")

        t.same(f.run("OpenForms"), 0, "forms at the end")
        t.same([book.Name for book in f.books()], [], "copies at the end")
        t.same(f.run("StateOf"), state, "state of Excel")

    finally:
        copy.Close(False)


def make(t, name, *sheets):
    """A workbook with these sheets: (name, rows). Texts stay texts."""
    path = t.tmp / name
    path.parent.mkdir(exist_ok=True)
    book = t.app.Workbooks.Add(-4167)

    for index, (sheet_name, rows) in enumerate(sheets):
        sheet = book.Worksheets(1) if index == 0 else book.Worksheets.Add(None, book.Worksheets(index))
        sheet.Name = sheet_name
        sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(rows), len(rows[0]))).Value = [
            ["'" + item if isinstance(item, str) else item for item in row] for row in rows
        ]

    book.SaveAs(str(path), FileFormat=51)
    book.Close(False)

    return path


def people(t, name="people.xlsx"):
    """Two sheets with the same columns, the second under a title."""
    rows = [["Name", "Code", "Date"], [" Ali ", "A-1", "1/2/2026"], ["Sara", "B-2", "soon"]]

    return make(t, name, ("Main", rows), ("Other", [["Title", None, None], *rows[:2]]))


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def compiles(t):
    """Debug > Compile. An error opens a dialog: then check.py ends Excel."""
    project = t.app.Workbooks(t.addin_name).VBProject
    t.app.VBE.ActiveVBProject = project
    button = t.app.VBE.CommandBars.FindControl(1, 578)

    if button.Enabled:
        button.Execute()

    t.same(t.app.VBE.ActiveVBProject.Name, project.Name, "project")
    t.same(button.Enabled, False, "still to compile")


def tabs(t):
    with form(t) as f:
        t.same(f.run("Shown", "tabMain"), 1, "Build first, without recipes")
        t.same("No recipes yet" in f.run("CaptionOf", "lblFolder"), True, "says so")
        t.same(f.folder.exists(), False, "no folder made")

        f.run("Fill", "tabMain", 0)
        t.same(sorted(f.run("VisibleOnes").strip("|").split("||")),
               sorted(["tabMain", "lblRecipes", "lstRecipes", "lblFolder", "btnRunFiles", "btnRunFolder", "lblRun",
                       "btnCancel"]), "Run")
        t.same(f.click("btnRunFiles"), "Choose a recipe first.", "no recipe")
        t.same(f.click("btnRunFolder"), "Choose a recipe first.", "no recipe for a folder")

        f.tool("Regex replace")
        f.run("Fill", "txtOption1", "x+")
        f.run("Fill", "tabMain", 1)
        t.same("||lstRecipes||" in f.run("VisibleOnes"), False, "Build")
        t.same(f.run("Shown", "txtOption1"), "x+", "typed text survives a change of tab")

        for button, message in (("btnAdd", "Open a sample first."), ("btnSave", "Open a sample first."),
                                ("btnRemoveLast", "There are no steps to remove.")):
            t.same(f.click(button), message, button)


# tool: (column shown, target label, option 1 label and box, option 2 label and box, option 3)
BOXES = {
    "Clean text": (True, None, ("Clean", "lstOption1"), ("Letter case", "cboOption2"), False),
    "Remove characters": (True, None, ("Remove", "lstOption1"), ("Also these characters", "txtOption2"), False),
    "Find and replace": (True, None, ("Find (one per line)", "txtOption1"), ("Replace with", "txtOption2"), False),
    "Regex replace": (True, "New column (optional)", ("Pattern", "txtOption1"), ("Replace with", "txtOption2"), True),
    "Read text as dates": (True, "New column (optional)", ("Order", "cboOption1"), None, False),
    "Date parts": (True, "New columns start with", ("Parts", "lstOption1"), None, False),
    "Hijri / Gregorian": (True, "New column (optional)", ("Direction", "cboOption1"), None, False),
    "Fill blanks down": (True, None, None, None, False),
    "Delete blank rows": (False, None, None, None, False),
    "Rename column": (True, "New name", None, None, False),
    "Delete column": (True, None, None, None, False),
}


def options(t):
    """The boxes of each tool, and that the recipe checks take every word the lists offer."""
    choosers = ["cboColumn", "txtTarget", "lstOption1", "cboOption1", "txtOption1", "cboOption2", "txtOption2",
                "chkOption3"]
    headers = (("Name",),)

    with form(t) as f:
        f.run("Fill", "tabMain", 1)
        t.same(f.listed("cboTool"), TOOLS, "tools")

        for tool, (column, target, first, second, third) in BOXES.items():
            f.tool(tool)
            seen = f.run("VisibleOnes")
            expected = [name for name, wanted in (("cboColumn", column), ("txtTarget", target), ("chkOption3", third))
                        if wanted]
            expected += [box[1] for box in (first, second) if box]
            t.same([name for name in choosers if f"||{name}||" in seen], [n for n in choosers if n in expected], tool)

            for label, text in (("lblTarget", target), ("lblOption1", first and first[0]),
                                ("lblOption2", second and second[0])):
                t.same(f.run("CaptionOf", label) if f"||{label}||" in seen else None, text, f"{tool}, {label}")

            for box in ("lstOption1", "cboOption1"):
                for item in f.listed(box):
                    step = (tool, "Name", "New" if tool == "Date parts" else "", item.split(" (")[0], "", "", "", "")
                    t.same(t.run("CheckRecipe", (step,), headers), "", f"{tool}: {item}")


def columns(t):
    path = make(t, "a.xlsx", ("S", [["Amount", None, "amount", "Two\nlines", " Net "], ["1", "2", "3", "4", "5"]]))
    no_header = NOT_ADDED + "This column has no header, and a recipe finds a column by its header. "

    with form(t) as f:
        t.same(f.sample(path), "", "sample")
        t.same(f.listed("cboColumn"),
               ["Amount (repeated, column A)", "(no header, column B)", "amount (repeated, column C)", "Two lines", "Net"],
               "headers")

        before = f.cells()
        t.same(f.add("Fill blanks down", "(no header, column B)").startswith(no_header), True, "blank")
        t.same(f.add("Delete column", "amount (repeated, column C)"),
               NOT_ADDED + 'The header "amount" is there 2 times, and a recipe finds a column by its header. '
               "Give each column its own header in the file.", "repeated")
        t.same((f.cells(), f.listed("lstSteps")), (before, []), "nothing done")

        t.same(f.add("Rename column", "Two lines", target="Both"), "", "a header of two lines")
        t.same(f.listed("cboColumn")[3:], ["Both", "Net"], "refreshed")
        t.same(f.add("Delete column", "Both"), "", "the new name")
        t.same(f.listed("cboColumn")[3:], ["Net"], "refreshed again")

        f.run("Fill", "txtHeaderRow", "9")
        t.same("was not found" in f.click("btnAdd"), True, "no such header in row 9")


def missing(t):
    """What the form asks for before it tries a step."""
    with form(t) as f:
        f.sample(people(t))
        t.same(f.click("btnAdd"), NOT_ADDED + "Choose a column.", "column")

        for tool, option, target, message in (
            ("Clean text", None, None, "Choose what to clean, or a letter case."),
            ("Remove characters", None, None, "Choose what to remove."),
            ("Find and replace", "\r\n", None, "Type the text to find."),
            ("Regex replace", "", None, "Type a pattern."),
            ("Regex replace", "[", None, 'Step 1: "[" is not a valid pattern.'),
            ("Read text as dates", None, None, "Order: choose one first."),
            ("Hijri / Gregorian", None, None, "Direction: choose one first."),
            ("Date parts", None, "D", "Parts: choose one first."),
            ("Date parts", [0], "", "Type how the names of the new columns start."),
            ("Rename column", None, None, "Type the new name."),
            ("Rename column", None, "code", 'Step 1: a column named "code" already exists.'),
        ):
            t.same(f.add(tool, "Name", option, target), NOT_ADDED + message, f"{tool} {option!r} {target!r}")

        t.same(f.listed("lstSteps"), [], "no steps")


def adding(t):
    path = people(t)
    before = digest(path)

    with form(t) as f:
        t.same(f.sample(path), "", "sample")
        t.same(f.run("CaptionOf", "lblSample"), "people.xlsx", "its name")
        t.same("Temporary copy of people.xlsx" in f.books()[0].Windows(1).Caption, True, "title of the copy")

        t.same(f.add("Clean text", "Name", [0, 1]), "", "good")
        t.same(f.cells()[1], ["Ali", "A-1", "1/2/2026"], "cleaned")
        t.same(f.run("CaptionOf", "lblResult"), "Step 1 was added.", "result")
        t.same(f.run("Shown", "cboColumn"), "Name", "column stays chosen")

        # the new columns are made before the tool finds that there is nothing to read
        kept = f.cells()
        t.same(f.add("Date parts", "Name", [0, 1], "Part").startswith(NOT_ADDED + "Nothing in"), True, "bad")
        t.same((f.cells(), len(f.listed("lstSteps"))), (kept, 1), "as before")

        t.same(f.add("Read text as dates", "Date", [0]), "", "lost value")
        t.same(f.run("CaptionOf", "lblResult").startswith("Step 2 was added. Values lost: 1."), True, "number shown")
        t.same(f.listed("lstSteps"), ["1. Clean text: Name | spaces, trim | keep",
                                      "2. Read text as dates: Date | dmy (values lost: 1)"], "steps")
        t.same(f.cells()[1:], [["Ali", "A-1", 46054], ["Sara", "B-2", None]], "dates")

        t.same(f.add("Find and replace", "Code", "A\r\nB"), "", "two texts to find")
        t.same([row[1] for row in f.cells()], ["Code", "-1", "-2"], "both gone")
        t.same(f.listed("lstSteps")[2], "3. Find and replace: Code | A / B", "on one line")
        t.same(f.books()[0].Worksheets(1).Name, "Main", "sheet name")

    t.same(digest(path), before, "sample")


def failing_step(t):
    """A step that fails after it has changed the sheet."""
    path = make(t, "a.xlsx", ("S", [["A", "B"], ["x", None], ["y", None]]))
    half_done = ("svcRecipeRun", 'WriteHeader header, fields(TARGET)', 'WriteHeader header, "half": Err.Raise 5, , "broken"')

    with form(t, half_done) as f:
        f.sample(path)
        before = f.cells()
        path.unlink()

        t.same(f.add("Rename column", "A", target="C"), NOT_ADDED + "The recipe stopped: broken", "in the middle")
        t.same((f.cells(), f.listed("cboColumn"), f.listed("lstSteps")), (before, ["A", "B"], []), "as before")

        t.same(f.add("Read text as dates", "B", [0]).startswith(NOT_ADDED), True, "blank column")
        t.same((f.cells(), f.listed("lstSteps")), (before, []), "as before again")

        t.same(f.add("Delete column", "B"), "", "the next one works")


def removing(t):
    path = people(t)

    with form(t) as f:
        f.sample(path)
        f.add("Clean text", "Name", [1])
        one = f.cells()
        f.add("Read text as dates", "Date", [0])
        f.add("Delete column", "Code")
        three = f.cells()

        path.rename(t.tmp / "moved.xlsx")
        t.same(f.click("btnRemoveLast"),
               "The step was not removed: the sample could not be opened again.\r\nThe file was not found.", "moved")
        t.same((f.cells(), len(f.listed("lstSteps"))), (three, 3), "copy and list stay")

        make(t, "people.xlsx", ("Main", [["Name", "Code"], ["x", "y"]]))
        t.same('Step 2: column "Date" was not found.' in f.click("btnRemoveLast"), True, "changed")
        t.same((f.cells(), len(f.listed("lstSteps"))), (three, 3), "copy and list stay again")

        path.unlink()
        (t.tmp / "moved.xlsx").rename(path)
        t.same(f.click("btnRemoveLast"), "", "third")
        t.same("Values lost: 1." in f.run("CaptionOf", "lblResult"), True, "lost values of the others")
        t.same(f.listed("cboColumn"), ["Name", "Code", "Date"], "columns")

        t.same(f.click("btnRemoveLast"), "", "second")
        t.same((f.cells(), f.listed("lstSteps")), (one, ["1. Clean text: Name | trim | keep"]), "one left")

        t.same(f.click("btnRemoveLast"), "", "first")
        t.same((f.cells()[1][0], f.listed("lstSteps")), (" Ali ", []), "none left")


def sheet_and_header(t):
    path = people(t)

    with form(t) as f:
        f.sample(path)
        t.same((f.listed("cboSheet"), f.run("Shown", "cboSheet"), f.run("Shown", "txtHeaderRow")),
               ([FIRST, "Main", "Other"], FIRST, "1"), "at first")

        # the title row is no header: without steps the sheet is just shown
        f.run("Choose", "cboSheet", 2)
        t.same(f.listed("cboColumn"), ["Title", "(no header, column B)", "(no header, column C)"], "title")
        f.run("Fill", "txtHeaderRow", "2")
        t.same(f.add("Clean text", "Title", [1]), NOT_ADDED + "Choose a column.", "the header row is read first")
        t.same(f.listed("cboColumn"), ["Name", "Code", "Date"], "header row 2")

        t.same(f.add("Clean text", "Name", [1]), "", "step")
        kept = f.cells()

        for typed in ("", "0", "x", "1.5", "-1", "1048576", "99999999999"):
            f.run("Fill", "txtHeaderRow", typed)
            t.same(f.click("btnSave"), STAYS + "Header row must be a whole number from 1 to 1048575.", repr(typed))
            t.same((f.run("Shown", "txtHeaderRow"), f.cells()), ("2", kept), f"{typed!r}, put back")

        f.run("Choose", "cboSheet", 0)
        t.same(f.run("TakeNotes"), STAYS + 'Step 1: column "Name" was not found.', "steps do not fit")
        t.same((f.run("Shown", "cboSheet"), f.cells()), ("Other", kept), "sheet put back")

        # row 1 of the first sheet: the sheet and row are changed one after the other
        f.click("btnRemoveLast")
        f.run("Choose", "cboSheet", 0)
        f.run("Fill", "txtHeaderRow", "1")
        t.same(f.click("btnAdd"), NOT_ADDED + "Choose a column.", "first sheet")
        f.add("Clean text", "Name", [1])
        f.run("Choose", "cboSheet", 1)
        t.same((f.run("TakeNotes"), f.cells()[1][0], len(f.listed("lstSteps"))), ("", "Ali", 1), "replayed")
        t.same(f.run("CaptionOf", "lblResult"), "The steps were run again on a new copy.", "said")


def samples(t):
    """Another sample, refusals, and a first sheet that cannot be copied."""
    first, second = people(t), people(t, "next.xlsx")
    text = t.tmp / "text.xls"
    text.write_text("a\tb\n1\t2\n")
    odd = people(t, "odd.xlsx")
    book = t.app.Workbooks.Open(str(odd))
    book.Worksheets(1).Range("A1:C3").AutoFilter(1, "Sara")
    book.Worksheets(1).Protect()
    book.Close(True)

    with form(t) as f:
        t.same(f.sample(text), "This is not a real Excel workbook: open it in Excel, save it as .xlsx, and try again.",
               "refused")
        t.same(f.books(), [], "no copy")

        t.same(f.sample(odd), "The sheet is protected, so its filter could not be cleared.\r\n\r\n"
               'The sheet "Other" was opened instead.', "first sheet")
        t.same((f.run("Shown", "cboSheet"), f.cells()[0][0]), ("Other", "Title"), "the other sheet")

        t.same(f.sample(first), "", "nothing to lose")
        f.add("Clean text", "Name", [1])
        kept = f.cells()

        t.same(f.click("btnSample"), "", "cancelled")
        t.same(f.sample(second, NO), UNSAVED, "stay")
        t.same((f.cells(), f.run("CaptionOf", "lblSample")), (kept, "people.xlsx"), "stayed")

        t.same(f.sample(text, YES).startswith(UNSAVED + "||This is not a real"), True, "refused after Yes")
        t.same((f.cells(), len(f.listed("lstSteps"))), (kept, 1), "the first sample stays")
        t.same(f.sample(second, NO), UNSAVED, "and is still unsaved")

        t.same(f.sample(second, YES), UNSAVED, "go on")
        t.same((f.cells()[1][0], f.listed("lstSteps"), f.run("CaptionOf", "lblSample")), (" Ali ", [], "next.xlsx"),
               "the second sample")

        mine = t.app.Workbooks.Open(str(first))
        t.same("already open" in f.sample(first), True, "the user has it open")
        t.same(mine.Name in [book.Name for book in t.app.Workbooks], True, "and keeps it")
        mine.Close(False)


def saving(t):
    path = people(t)
    bad = 'A recipe name cannot hold any of \\ / : * ? " < > | [ ]'

    with form(t) as f:
        f.sample(path)
        t.same(f.click("btnSave", "x"), "Add a step first.", "no steps")
        f.add("Clean text", "Name", [1])

        for name in ("a/b", "a\\b", "a:b", "a*", "a?", 'a"', "<a", "a>", "a|b", "a[1]", "..\\up"):
            t.same(f.click("btnSave", name), bad, name)

        t.same(f.click("btnSave", " "), "Type a name for the recipe.", "blank")
        t.same(f.click("btnSave", "~$a"), "Type a name for the recipe.", "a name that is not listed")
        t.same(f.click("btnSave", "a\tb"), "A recipe name must be on one line, without tabs.", "tab")
        t.same("too long" in f.click("btnSave", "x" * 250), True, "long")
        t.same(f.folder.exists(), False, "nothing written")

        arabic = "\u0634\u0647\u0631\u064a"
        t.same(f.click("btnSave", f" {arabic}.xlsx "), "", "saved")
        t.same(names(f.folder), [f"{arabic}.xlsx"], "one file, and the folder is made")
        saved = f.folder / f"{arabic}.xlsx"
        expected = (("Clean text", "Name", "", "trim", "keep", "", "", ""),)
        t.same(t.run("LoadRecipe", str(saved)), ("", "", 1, expected), "holds")
        t.same(f.listed("lstRecipes"), [arabic], "listed")
        t.same(f.run("Shown", "lstRecipes"), arabic, "chosen")

        old = digest(saved)
        f.run("Choose", "cboSheet", 1)
        f.add("Delete column", "Code")
        question = f'There is already a file named "{arabic}.xlsx" in the recipe folder. Replace it?'
        t.same(f.click("btnSave", arabic, NO), question, "asked")
        t.same(digest(saved), old, "kept")
        t.same(f.click("btnSave", arabic, YES), question, "asked again")
        t.same(t.run("LoadRecipe", str(saved))[1:3] + (len(t.run("LoadRecipe", str(saved))[3]),), ("Main", 1, 2), "replaced")
        t.same(names(f.folder), [f"{arabic}.xlsx"], "nothing left over")

        # an older recipe that is in use elsewhere stays whole
        f.click("btnRemoveLast")
        old = digest(saved)
        with open(saved, "rb"):
            t.same("was not saved" in f.click("btnSave", arabic, YES), True, "in use")
        t.same((names(f.folder), digest(saved)), ([f"{arabic}.xlsx"], old), "still the older one")
        t.same(f.sample(path, NO), UNSAVED, "still unsaved")


def not_valid(t):
    refused = ("svcRecipeBuild", "RunAlone = Array(message, result(2))", 'RunAlone = Array("", 0)')

    with form(t, refused) as f:
        f.sample(people(t))
        t.same(f.add("Regex replace", "Name", "["), "", "a step let through")
        t.same(f.click("btnSave", "bad"), 'Step 1: "[" is not a valid pattern.', "not saved")
        t.same(f.folder.exists(), False, "nothing written")


def lost_place(t):
    """The older recipe is deleted, and then the new one cannot take its name."""
    move = "disk.MoveFile newPath, RecipePath(recipeName)"

    with form(t, ("svcRecipeBuild", move, 'Err.Raise 5, , "broken"')) as f:
        f.sample(people(t))
        f.add("Clean text", "Name", [1])
        t.same("broken" in f.click("btnSave", "new"), True, "a new one")
        t.same(names(f.folder), [], "nothing left over")

        (f.folder / "old.xlsx").write_bytes(b"x")
        message = f.click("btnSave", "old", YES)
        left = names(f.folder)
        t.same(len(left), 1, "one file")
        t.same(f"It is in {f.folder / left[0]}." in message, True, f"named in {message!r}")
        t.same(t.run("LoadRecipe", str(f.folder / left[0]))[0], "", "and it is a recipe")


def closing(t):
    path = people(t)
    mine = t.ws.Parent.Name

    with form(t) as f:
        f.sample(path)
        t.same(f.click("btnCancel"), "", "no steps: not asked")
        t.same((f.run("OpenForms"), f.books()), (0, []), "closed, with its copy")

        f.sample(path)
        f.add("Clean text", "Name", [1])

        t.same(f.click("btnCancel", answer=NO), UNSAVED, "Close, no")
        t.same((f.run("OpenForms"), f.cells()[1][0]), (1, "Ali"), "still there")

        f.run("PickNext", False, NO)
        f.run("CloseForm")
        t.same((f.run("TakeNotes"), f.run("OpenForms")), (UNSAVED, 1), "close box, no")

        t.same(f.click("btnCancel", answer=YES), UNSAVED, "Close, yes")
        t.same((f.run("OpenForms"), f.books()), (0, []), "closed without saving")
        t.same(f.folder.exists(), False, "nothing written")

        f.sample(path)
        f.add("Clean text", "Name", [1])
        f.click("btnSave", "a")
        t.same(f.click("btnCancel"), "", "saved: not asked")
        t.same(mine in [book.Name for book in t.app.Workbooks], True, "the user's workbook stays")

        # the copy is gone, whoever closed it
        f.sample(path)
        f.books()[0].Close(False)
        t.same(f.add("Clean text", None, [1]) != "", True, "a message, no crash")
        t.same(f.click("btnCancel"), "", "closes")


def ready(t, f):
    """A saved recipe, and a folder of files: OK, Check, Failed."""
    f.sample(people(t))
    f.add("Read text as dates", "Date", [0])
    f.click("btnSave", "monthly", YES)

    good = [["Date"], ["1/2/2026"]]

    return [make(t, "in/a.xlsx", ("S", good)), make(t, "in/b.xlsx", ("S", [*good, ["soon"]])),
            make(t, "in/c.xlsx", ("S", [["Other"], ["x"]]))]


def output_of(folder):
    made = [item for item in folder.iterdir() if item.is_dir()]

    return made[0] if len(made) == 1 else made


def whole_run(t):
    with form(t) as f:
        paths = ready(t, f)
        before = [digest(path) for path in paths]
        folder = paths[0].parent

        # the form opens again on the Run tab, now that there is a recipe
        f.click("btnCancel")
        t.same((f.run("Shown", "tabMain"), f.listed("lstRecipes")), (0, ["monthly"]), "Run first")

        f.run("Choose", "lstRecipes", 0)
        t.same(f.click("btnRunFiles"), "", "no files picked")
        t.same(f.click("btnRunFolder", ""), "", "no folder picked")

        (t.tmp / "empty").mkdir()
        t.same(f.click("btnRunFolder", str(t.tmp / "empty")),
               f"There are no Excel workbooks in this folder:\r\n{t.tmp / 'empty'}", "empty folder")
        t.same(f.click("btnRunFolder", str(t.tmp / "none")), "The folder could not be read: Path not found.", "no folder")
        t.same(f.run("OpenForms"), 1, "still open")

        message = f.click("btnRunFolder", str(folder))
        output = output_of(folder)
        t.same(message, "OK: 1\r\nCheck: 1 (values were lost, see Log.xlsx)\r\nFailed: 1 (no result, see Log.xlsx)\r\n"
               f"\r\nOutput folder:\r\n{output}", "message")
        t.same(names(output), ["Log.xlsx", "a.xlsx", "b.xlsx"], "results")
        t.same([row[1] for row in log_of(t, output)], ["OK", "Check", "Failed"], "log")
        t.same((f.run("OpenForms"), f.books()), (0, []), "closed, nothing left open")
        t.same([digest(path) for path in paths], before, "inputs")

        # picked files, and a recipe that cannot be used
        f.run("Choose", "lstRecipes", 0)
        other = make(t, "one/a.xlsx", ("S", [["Date"], ["1/2/2026"]]))
        t.same(f.click("btnRunFiles", [str(other)]).startswith("OK: 1\r\nCheck: 0\r\nFailed: 0\r\n\r\nOutput"), True, "one file")

        (f.folder / "bad.xlsx").write_bytes((t.tmp / "people.xlsx").read_bytes())
        f.run("Choose", "lstRecipes", 0)
        t.same(f.click("btnRunFiles", [str(other)]), "This file is not a recipe.", "as RunFiles says it")


def run_while_building(t):
    with form(t) as f:
        paths = ready(t, f)
        f.add("Clean text", "Name", [1])
        kept = f.cells()

        t.same(f.click("btnRunFolder", str(paths[0].parent), NO), UNSAVED, "asked")
        t.same((f.cells(), f.run("OpenForms")), (kept, 1), "stayed")

        message = f.click("btnRunFolder", str(paths[0].parent), YES)
        t.same(message.startswith(UNSAVED + "||OK: 1"), True, message)
        t.same(f.books(), [], "the copy is closed")


def stopping(t):
    with form(t, ("svcRecipeFolder", STATUS, f"{STATUS}: DuringRun fileIndex")) as f:
        for by_box in (False, True):
            label = "close box" if by_box else "Stop"
            paths = ready(t, f)
            f.run("StopAt", 2, by_box)
            notes = f.click("btnRunFolder", str(paths[0].parent)).split("||")
            output = output_of(paths[0].parent)

            t.same(notes[0], "enabled: btnCancel", f"{label}, enabled")
            t.same("current file is finished first" in notes[1], True, f"{label}, said on the form")
            t.same(notes[2], "forms: 1", f"{label}, still open")
            t.same(notes[3:], ["Stopped: 1 of 3 files were not run.\r\n\r\nOK: 1\r\n"
                               "Check: 1 (values were lost, see Log.xlsx)\r\nFailed: 0\r\nNot run: 1\r\n\r\n"
                               f"Output folder:\r\n{output}"], f"{label}, message")
            t.same([row[1] for row in log_of(t, output)], ["OK", "Check", "Not run"], f"{label}, log")
            t.same((f.run("OpenForms"), f.books()), (0, []), f"{label}, closed")
            shutil.rmtree(output)


def errors(t):
    """An error of the form's own code: told once, and nothing is left behind."""
    with form(t, ("frmRecipes", RUN, 'Err.Raise 5, , "broken"')) as f:
        paths = ready(t, f)
        t.same(f.click("btnRunFolder", str(paths[0].parent)), "error: broken", "in a run")
        t.same((f.run("OpenForms"), f.books()), (0, []), "closed")

    with form(t, ("frmRecipes", "fields = StepOnForm()", 'Err.Raise 5, , "broken"')) as f:
        f.sample(people(t))
        t.same(f.click("btnAdd"), "error: broken", "in Add")
        t.same((f.run("OpenForms"), len(f.cells())), (1, 3), "the form and the copy stay")


def user_workbook(t):
    """The user's calculation mode, and a workbook without changes that recalculates each time."""
    path = people(t)
    book = t.app.Workbooks.Open(str(make(t, "mine.xlsx", ("S", [["a"], ["b"]]))))
    book.Worksheets(1).Range("C1").Formula = "=NOW()"

    try:
        for mode in (MANUAL, AUTOMATIC):
            t.app.Calculation = mode

            with form(t) as f:
                for label, action in (
                    ("the sample", lambda: f.sample(path)),
                    ("a step", lambda: f.add("Clean text", "Name", [1])),
                    ("a refused step", lambda: f.add("Read text as dates", "Name", [0])),
                    ("Remove last", lambda: f.click("btnRemoveLast")),
                ):
                    book.Saved = True
                    action()
                    t.same((t.app.Calculation, book.Saved), (mode, True), f"after {label}")

    finally:
        t.app.Calculation = AUTOMATIC


def clipboard(t):
    with form(t) as f:
        f.sample(people(t))
        f.add("Clean text", "Name", [1])

        def add_and_remove():
            t.same(f.add("Read text as dates", "Date", [0]), "", "added")
            f.click("btnRemoveLast")

        keeps_clipboard(t, add_and_remove, "building")


def shortcut(t):
    with form(t) as f:
        f.run("show_rp")
        t.same(f.run("TakeNotes"), "form", "opens the form")


def log_kept(t):
    """The last log is deleted, and then the new one cannot take its name."""
    move = "disk.MoveFile newPath, logPath"

    with form(t, ("svcRecipeFolder", move, 'Err.Raise 5, , "broken"')) as f:
        paths = ready(t, f)
        message = f.click("btnRunFiles", [str(paths[0])])
        output = output_of(paths[0].parent)
        kept = [name for name in names(output) if name.endswith("Log.xlsx")]
        t.same(any(f"It is in {output / name}." in message for name in kept), True, f"{kept} in {message!r}")


def copy_behind(t):
    """Windows keeps the owner of a form right behind it: the copy while there is one, else the user's window."""
    path = people(t)

    def form_window():
        process = win32process.GetWindowThreadProcessId(t.app.Hwnd)[1]
        found = []

        def take(window, _):
            if win32gui.GetClassName(window) == "ThunderDFrame" and win32gui.GetWindowText(window) == "Recipes" \
                    and win32process.GetWindowThreadProcessId(window)[1] == process:
                found.append(window)

        win32gui.EnumWindows(take, None)
        t.same(len(found), 1, "forms of this Excel")

        return found[0]

    def owner():
        return win32gui.GetWindow(form_window(), win32con.GW_OWNER)

    with form(t) as f:
        f.run("CaptionOf", "lblSample")
        window, first = form_window(), owner()

        for label in ("first copy", "copy in its place"):
            t.same(f.sample(path), "", label)
            t.same(owner(), f.books()[0].Windows(1).Hwnd, label)

        f.add("Clean text", "Name", [0, 1])
        f.click("btnRemoveLast")
        t.same((form_window(), owner()), (window, f.books()[0].Windows(1).Hwnd), "after Remove last")

        f.sample(t.tmp / "missing.xlsx", YES)
        t.same(owner(), f.books()[0].Windows(1).Hwnd, "after a file that does not open")

        t.same(win32gui.IsWindow(first), 1, "the window before")

    # with no workbook open, Excel shows the first copy in the window that owns the form
    with form(t) as f:
        f.run("CaptionOf", "lblSample")

        for book in [book for book in t.app.Workbooks if not book.IsAddin]:
            t.same(book.Path, "", "only new books are open")
            book.Close(False)

        t.same(f.sample(path), "", "sample with no workbook open")
        window = form_window()

        for name in ("Name", "Code"):
            f.add("Clean text", name, [0, 1])

        for count in (1, 0):
            t.same(f.click("btnRemoveLast"), "", "removed")
            t.same(form_window(), window, "the same form")
            t.same(len(f.listed("lstSteps")), count, "steps left")

        # the state of Excel cannot be read without one
        f.others.append(t.app.Workbooks.Add().Name)


CASES = {
    "form/compiles": compiles,
    "form/tabs": tabs,
    "form/options": options,
    "form/columns": columns,
    "form/missing": missing,
    "form/adding": adding,
    "form/copy behind": copy_behind,
    "form/failing step": failing_step,
    "form/removing": removing,
    "form/sheet and header": sheet_and_header,
    "form/samples": samples,
    "form/saving": saving,
    "form/not valid": not_valid,
    "form/lost place": lost_place,
    "form/closing": closing,
    "form/whole run": whole_run,
    "form/run while building": run_while_building,
    "form/stopping": stopping,
    "form/errors": errors,
    "form/user workbook": user_workbook,
    "form/clipboard": clipboard,
    "form/shortcut": shortcut,
    "form/log kept": log_kept,
}
