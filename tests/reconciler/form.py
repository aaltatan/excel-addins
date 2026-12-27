"""The form, loaded and filled but never shown: what would open a window is replaced in a copy of the add-in."""

import runpy
from contextlib import contextmanager
from pathlib import Path

REPORT = runpy.run_path(str(Path(__file__).with_name("report.py")))
DAY, SHEETS = REPORT["DAY"], REPORT["SHEETS"]
fill, reconcile, row, rows_of = (REPORT[name] for name in ("fill", "reconcile", "row", "rows_of"))

FIELDS = ["Amount", "Debit", "Credit", "Date", "Reference", "Description"]
REPORT_CALL = (
    'message = svcReconcileReport.ReconcileRanges(rangeA, ColumnsOf("A"), rangeB, ColumnsOf("B"), SettingsOf())'
)

SECTION = 'Private Const SECTION_NAME As String = "Reconciler"'

# (module, line, what the copy has in its place)
CHANGES = [
    # the user's own choices are never touched, not even when check.py has to end Excel
    ("frmReconciler", SECTION, SECTION.replace("Reconciler", "ReconcilerTests")),
    ("coreMemory", SECTION, SECTION.replace("Reconciler", "ReconcilerTests")),
    ("frmReconciler", 'If message <> "" Then MsgBox message, vbInformation, TITLE', 'If message <> "" Then Note message'),
    ("frmReconciler", "Set picked = Application.InputBox(prompt, TITLE, Type:=8)", "Set picked = nextRange"),
    ("frmReconciler", "Me.Show", 'Note "shown"'),
    ("uiAddin", 'If message <> "" Then MsgBox message, vbInformation, TITLE', 'If message <> "" Then Note message'),
    ("uiAddin", "frmReconciler.Show", 'Note "form"'),
    ("uiAddin", "ElseIf MsgBox(QUESTION, vbOKCancel + vbQuestion, TITLE) = vbOK Then",
     "ElseIf Answered(QUESTION) = vbOK Then"),
    ("coreErrors", 'MsgBox toolName & " stopped:" & vbCrLf & errorText & " (" & errorNumber & ")", vbExclamation, toolName',
     'Note "error: " & errorText'),
]
STATUS_LINES = ["Application.StatusBar = False", "Application.StatusBar = statusText"]
RECORDER = (
    "frmReconciler", REPORT_CALL,
    'message = Recorded(rangeA, ColumnsOf("A"), rangeB, ColumnsOf("B"), SettingsOf())',
)

PROBE = """
Option Explicit

Public nextRange As Range
Private answer As Long
Private stopStage As String
Private stopByBox As Boolean
Private clickNext As Boolean
Private notes As String
Private handed As Variant

Public Sub Note(ByVal text As String)

    notes = notes & IIf(notes = "", "", "|") & text

    If clickNext Then
        clickNext = False
        frmReconciler.btnReconcile_Click
    End If

End Sub

Public Function TakeNotes() As String

    TakeNotes = notes
    notes = ""

End Function

Public Sub SetAnswer(ByVal newAnswer As Long)

    answer = newAnswer

End Sub

Public Function Answered(ByVal question As String) As Long

    Note question
    Answered = answer

End Function

Public Function Recorded(ByVal rangeA As Range, ByVal columnsA As Variant, ByVal rangeB As Range, _
                         ByVal columnsB As Variant, ByVal settings As Variant) As String

    handed = Array(rangeA.Address, Join(columnsA, ","), rangeB.Address, Join(columnsB, ","), settings)
    Recorded = "recorded"

End Function

Public Function TakeHanded() As Variant

    TakeHanded = handed
    handed = Empty

End Function

Public Function Take(ByVal side As String, ByVal picked As Range) As String

    Take = frmReconciler.TakeRange(side, picked)

End Function

Public Sub Pick(ByVal side As String, Optional ByVal picked As Range)

    Set nextRange = picked

    If side = "A" Then
        frmReconciler.btnPickA_Click
    Else
        frmReconciler.btnPickB_Click
    End If

End Sub

Public Function ListedIn(ByVal name As String) As String

    Dim index As Long

    For index = 0 To frmReconciler.Controls(name).ListCount - 1
        ListedIn = ListedIn & IIf(index = 0, "", "|") & frmReconciler.Controls(name).List(index)
    Next index

End Function

Public Sub Choose(ByVal name As String, ByVal index As Long)

    frmReconciler.Controls(name).ListIndex = index

End Sub

Public Function Chosen(ByVal name As String) As Long

    Chosen = frmReconciler.Controls(name).ListIndex

End Function

Public Sub Fill(ByVal name As String, ByVal value As Variant)

    frmReconciler.Controls(name).Value = value

End Sub

Public Function Shown(ByVal name As String) As Variant

    Shown = frmReconciler.Controls(name).Value

End Function

Public Function CaptionOf(ByVal name As String) As String

    CaptionOf = frmReconciler.Controls(name).Caption

End Function

Public Function IsEnabled(ByVal name As String) As Boolean

    IsEnabled = frmReconciler.Controls(name).Enabled

End Function

Public Sub ClickReconcile()

    frmReconciler.btnReconcile_Click

End Sub

Public Sub CloseForm()

    Unload frmReconciler

End Sub

Public Function OpenForms() As Long

    OpenForms = VBA.UserForms.Count

End Function

Public Function DecimalSeparator() As String

    DecimalSeparator = Mid$(CStr(1.5), 2, 1)

End Function

Public Sub ForgetChoices()

    If Not IsEmpty(GetAllSettings("ExcelAddins", "ReconcilerTests")) Then DeleteSetting "ExcelAddins", "ReconcilerTests"

End Sub

Public Sub ClickAtNextNote()

    clickNext = True

End Sub

Public Sub StopAt(ByVal stage As String, ByVal byBox As Boolean)

    stopStage = stage
    stopByBox = byBox

End Sub

' What a click does while the engine lets Excel breathe.
Public Sub Interrupt(ByVal stage As String)

    If stage <> stopStage Then Exit Sub

    If stopByBox Then
        Unload frmReconciler
    Else
        frmReconciler.Controls("btnCancel").Value = True
    End If

End Sub

' Excel's own status bar reads "FALSE" once it has been set, just as that text would, so what is written is noted.
Public Sub WriteBar(ByVal text As Variant)

    Note "bar " & TypeName(text) & " " & UCase$(text)
    Application.StatusBar = text

End Sub

Public Sub ShowInBar(ByVal text As String)

    Application.StatusBar = text

End Sub

Public Function StateOf() As Variant

    StateOf = Array(Application.ScreenUpdating, Application.EnableEvents, Application.Calculation, _
                    UCase$(Application.StatusBar), Application.EnableCancelKey)

End Function
"""


@contextmanager
def form(t, *changes):
    """run(procedure, *arguments) of PROBE, in a copy of the add-in that opens no window."""
    path = t.tmp / "Form.xlam"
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

        def run(procedure, *arguments):
            return t.app.Run(f"'{copy.Name}'!{procedure}", *arguments)

        run("ForgetChoices")

        try:
            yield run

        finally:
            run("CloseForm")
            run("ForgetChoices")

    finally:
        copy.Close(False)


def place(t, address):
    """The label under the button."""
    return f"{address} on {t.ws.Name}\r\n{t.ws.Parent.Name}"


def filled(t, run, rows_a=None, rows_b=None):
    """Two tables, taken by the form, with Amount to Description chosen on both sides."""
    t.ws.Parent.Activate()
    ranges = fill(t, rows_a or [row(100, DAY, "R1")], rows_b or [row(100, DAY, "R1")])

    for side, cells in zip("AB", ranges):
        t.same(run("Take", side, cells), "", f"range {side}")

        for name in ("Amount", "Date", "Reference", "Description"):
            run("Choose", f"cbo{name}{side}", FIELDS.index(name) + 1)

    return ranges


def lists(t):
    with form(t) as run:
        def listed(address, expected, label):
            t.same(run("Take", "A", t.ws.Range(address)), "", label)
            t.same([run("ListedIn", f"cbo{name}A") for name in FIELDS], [expected] * 6, label)
            t.same([run("Chosen", f"cbo{name}A") for name in FIELDS], [0] * 6, f"{label}, chosen")

        t.put("B3", [["Amount", "Date", "amount", None, "=NA()", " Two\nlines "], [1, 2, 3, 4, 5, 6]])

        listed("B3:G4", "(none)|Amount (B)|Date|amount (D)|(blank, column E)|Error 2042|Two lines", "headers")
        t.same(run("CaptionOf", "lblRangeA"), place(t, "B3:G4"), "address")
        t.same(run("ListedIn", "cboAmountB"), "", "the other side")

        listed("C3:C4", "(none)|Date", "one column")
        listed("C:D", "(none)|Date|amount", "whole columns: the first used row")
        listed("B1:C4", "(none)|(blank, column B)|(blank, column C)", "blank first row")
        listed("B4:C4", "(none)|1|2", "picked without the header row")
        listed("F3:K4", "(none)|Error 2042|Two lines", "past the last used column")
        listed("K9:L12", "(none)|(blank, column K)", "outside the used cells")

        t.same(run("Take", "A", t.app.Union(t.ws.Range("B3:C4"), t.ws.Range("E3:E4"))), "Choose one block of cells, not several.", "two blocks")
        t.same(run("CaptionOf", "lblRangeA"), place(t, "K9:L12"), "the range before stays")


def amount_or_debit_credit(t):
    with form(t) as run:
        def enabled():
            return [run("IsEnabled", f"cbo{name}{side}") for side in "AB" for name in ("Debit", "Credit")]

        for side, cells in zip("AB", fill(t, [row(1)], [row(1)])):
            run("Take", side, cells)

        t.same(enabled(), [True] * 4, "at first")

        run("Choose", "cboDebitA", 2)
        run("Choose", "cboAmountA", 1)
        t.same(enabled(), [False, False, True, True], "amount on A")

        run("Choose", "cboAmountA", 0)
        t.same(enabled(), [True] * 4, "none again")
        t.same(run("Chosen", "cboDebitA"), 2, "debit kept")

        run("Choose", "cboAmountB", 1)
        t.same(enabled(), [True, True, False, False], "amount on B")


def picking(t):
    with form(t) as run:
        range_a, range_b = fill(t, [row(1)], [row(1)])

        run("Pick", "A", range_a)
        t.same((run("TakeNotes"), run("CaptionOf", "lblRangeA")), ("shown", place(t, "A1:F2")), "A")

        run("Pick", "B", range_b)
        t.same((run("TakeNotes"), run("CaptionOf", "lblRangeB")), ("shown", place(t, "H1:M2")), "B")

        run("Pick", "A")
        t.same((run("TakeNotes"), run("CaptionOf", "lblRangeA")), ("shown", place(t, "A1:F2")), "cancel")

        run("Pick", "A", t.app.Union(t.ws.Range("A1:B2"), t.ws.Range("D1:D2")))
        t.same(run("TakeNotes"), "Choose one block of cells, not several.|shown", "two blocks")


def picking_again(t):
    with form(t, RECORDER) as run:
        def chosen():
            return [run("Chosen", f"cbo{name}A") for name in FIELDS]

        # a first pick takes what is remembered
        filled(t, run)
        run("ClickReconcile")
        t.put("A1", [[*FIELDS, "Net"], [1, 2, 3, DAY, "R", "D", 9], [1, 2, 3, DAY, "R", "D", 9]])
        run("Take", "A", t.ws.Range("A1:G2"))
        t.same(chosen(), [1, 0, 0, 4, 5, 6], "first pick")

        run("Choose", "cboAmountA", 7)
        run("Choose", "cboDebitA", 2)  # behind Amount
        run("Choose", "cboReferenceA", 0)
        run("Take", "A", t.ws.Range("A1:G3"))
        t.same(chosen(), [7, 2, 0, 4, 0, 6], "kept, (none) too")
        t.same(run("IsEnabled", "cboDebitA"), False, "Debit stays behind Amount")

        run("Take", "A", t.ws.Range("B1:G3"))
        t.same(chosen(), [6, 1, 0, 3, 0, 5], "kept by name, not by place")

        run("Take", "A", t.ws.Range("A1:F3"))
        t.same(chosen(), [0, 2, 0, 4, 0, 6], "gone, though Amount is remembered")
        t.same(run("IsEnabled", "cboDebitA"), True, "Debit back")

        t.put("A1", [["Net", "Debit", "Net", None, None, "D", "x"]])
        run("Take", "A", t.ws.Range("A1:G2"))
        run("Choose", "cboAmountA", 3)
        run("Choose", "cboDateA", 5)
        run("Take", "A", t.ws.Range("A1:G3"))
        t.same((chosen()[0], chosen()[3]), (3, 5), "repeated and blank, by letter")

        run("Take", "A", t.ws.Range("B1:G3"))
        t.same((chosen()[0], chosen()[3]), (0, 4), "Net (C) is not Net")

        t.same(run("Chosen", "cboAmountB"), -1, "B has no range yet")


def refuses(t):
    with form(t, RECORDER) as run:
        def refused(expected, label):
            books = t.app.Workbooks.Count
            run("ClickReconcile")
            t.same((run("TakeNotes"), run("OpenForms"), run("TakeHanded")), (expected, 1, None), label)
            t.same(t.app.Workbooks.Count, books, f"{label}, workbooks")

        run("Fill", "txtDateTolerance", "7")
        refused("Table A: pick a range first.", "no range")

        range_a, range_b = fill(t, [row(1)], [row(1)])
        run("Take", "A", range_a)
        run("Choose", "cboAmountA", 1)
        refused("Table B: pick a range first.", "no range B")

        run("Take", "B", range_b)
        refused("Table B: choose an Amount column, or a Debit or Credit column.", "no amount")

        run("Choose", "cboDebitB", 2)
        run("Choose", "cboCreditB", 2)
        refused("Table B: Debit and Credit are the same column.", "same column")

        run("Choose", "cboCreditB", 0)

        mark = run("DecimalSeparator")
        other = "," if mark == "." else "."
        amount = "Amount tolerance must be a number from 0 to 1000000000, without thousands separators."
        days = "Date tolerance must be a whole number of days from 0 to 99999."
        group = "Largest group must be a whole number of rows from 0 to 1000."

        for name, good, bad, message in (
            ("txtAmountTolerance", "0", ["", " ", "abc", "-1", f"0{other}5", mark, f"1{mark}2{mark}3", "1e3", "2000000000"],
             amount),
            ("txtDateTolerance", "7", ["", "x", "-1", f"1{mark}5", "100000"], days),
            ("txtLargestGroup", "5", ["", "x", "-2", f"2{mark}5", "1001", "99999999999"], group),
        ):
            for typed in bad:
                run("Fill", name, typed)
                refused(message, f"{name} {typed!r}")
                t.same(run("Shown", name), typed, f"{name} {typed!r} stays")

            run("Fill", name, good)

        t.same((run("Shown", "txtDateTolerance"), run("Chosen", "cboDebitB")), ("7", 2), "the rest stays")

        run("ClickReconcile")
        t.same(run("TakeNotes"), "recorded", "put right")


def handed_over(t):
    with form(t, RECORDER) as run:
        def handed():
            run("ClickReconcile")
            t.same((run("TakeNotes"), run("OpenForms")), ("recorded", 0), "ran and closed")
            range_a, columns_a, range_b, columns_b, settings = run("TakeHanded")

            return range_a, columns_a, range_b, columns_b, [float(settings[0]), *settings[1:]]

        filled(t, run)
        t.same(
            handed(),
            ("$A$1:$F$2", "1,0,0,4,5,6", "$H$1:$M$2", "1,0,0,4,5,6", [0, 3, 5, False, 20000, 20000000]), "defaults",
        )

        range_a, range_b = filled(t, run)
        run("Choose", "cboAmountB", 0)
        run("Choose", "cboDebitB", 2)
        run("Choose", "cboCreditB", 3)
        run("Choose", "cboDateB", 0)
        run("Choose", "cboDebitA", 2)  # behind Amount, so not handed over
        run("Fill", "txtAmountTolerance", f" 0{run('DecimalSeparator')}50004 ")
        run("Fill", "txtDateTolerance", "0")
        run("Fill", "txtLargestGroup", "2")
        run("Fill", "optOpposite", True)
        t.same(
            handed(),
            ("$A$1:$F$2", "1,0,0,4,5,6", "$H$1:$M$2", "0,2,3,0,5,6", [0.5, 0, 2, True, 20000, 20000000]), "chosen",
        )

        # the form opens again
        t.same(
            [run("Shown", name) for name in ("txtAmountTolerance", "txtDateTolerance", "txtLargestGroup", "optOpposite")],
            [f"0{run('DecimalSeparator')}5", "0", "2", True], "remembered settings",
        )
        t.same((run("CaptionOf", "lblRangeA"), run("ListedIn", "cboAmountA")), ("No range picked yet", ""), "no range")

        run("Take", "B", range_b)
        t.same([run("Chosen", f"cbo{name}B") for name in FIELDS], [0, 2, 3, 0, 5, 6], "remembered columns")

        t.put("H1", [["Reference", "Credit", "Other", "Date", "Debit", "Debit"]])
        run("Take", "B", range_b)
        t.same([run("Chosen", f"cbo{name}B") for name in FIELDS], [0, 0, 2, 0, 1, 0], "by name; a repeated one is not")


def blank_not_remembered(t):
    with form(t, RECORDER) as run:
        filled(t, run)
        t.put("A1", [[None, "Debit"]])
        run("Take", "A", t.ws.Range("A1:F2"))
        run("Choose", "cboAmountA", 1)
        run("ClickReconcile")
        t.same(run("TakeNotes"), "recorded", "ran")

        run("Take", "A", t.ws.Range("A1:F2"))
        t.same(run("Chosen", "cboAmountA"), 0, "blank header")


def whole_run(t):
    with form(t) as run:
        filled(t, run, [row(100, DAY, "R1"), row(50), row(7), row(None)], [row(100, DAY, "R1"), row(30), row(20)])
        books, state = t.app.Workbooks.Count, run("StateOf")

        run("ClickReconcile")

        report = t.app.ActiveWorkbook
        t.same((run("TakeNotes"), run("OpenForms")), ("", 0), "no message, closed")
        t.same((t.app.Workbooks.Count, report.Path), (books + 1, ""), "a new unsaved workbook")
        t.same([sheet.Name for sheet in report.Worksheets], SHEETS, "sheets")
        t.same([tuple(cells[1:3]) for cells in rows_of(report, "Summary")[1:6]], [(1, 1), (1, 2), (1, 0), (3, 3), (1, 0)], "counts")
        t.same(run("StateOf"), state, "state of Excel")

        report.Worksheets("Suggested").Range("A2").Value = "Yes"
        t.same(run("StateOf"), state, "state after typing")


def messages_of_a_run(t):
    def stopped(expected, label, *changes, rows=1):
        with form(t, *changes) as run:
            filled(t, run, [row(100)] * rows, [row(100)] * rows)

            if not rows:
                t.ws.Range("A2:M2").ClearContents()

            books, state = t.app.Workbooks.Count, run("StateOf")

            run("ClickReconcile")
            t.same((run("TakeNotes"), run("OpenForms")), (expected, 0), label)
            t.same((t.app.Workbooks.Count, t.app.ActiveWorkbook.Name), (books, t.ws.Parent.Name), f"{label}, workbooks")
            t.same(run("StateOf"), state, f"{label}, state of Excel")

            run("Take", "A", t.ws.Range("A1:F2"))
            t.same(run("Chosen", "cboAmountA"), 1, f"{label}, choices kept")

    stopped("Table A: The table holds no rows under its header.", "no rows", rows=0)
    stopped(
        "Stopped with Esc.", "esc",
        ("svcReconcile", "MatchReferences tableA, tableB, CCur(settings(0)), results, lastId", "Err.Raise 18"),
    )
    stopped("error: broken", "error in the form", ("frmReconciler", REPORT_CALL, 'Err.Raise 5, , "broken"'))


def stopped_by_the_form(t):
    """Esc can reach the form instead of VBA: then Cancel is clicked. The close box does the same."""
    every_row = (
        "svcReconcile", "Private Const PROGRESS_EVERY As Double = 0.2     ' seconds",
        "Private Const PROGRESS_EVERY As Double = -1",
    )

    with form(t, every_row, ("svcReconcile", "DoEvents", "DoEvents: Interrupt stage")) as run:
        rows_a, rows_b = [row(n) for n in range(1, 151)], [row(n) for n in range(1001, 1151)]
        books, state = t.app.Workbooks.Count, None

        for stage in ("amounts and dates", "one to many", "many to one"):
            for by_box in (False, True):
                label = f"{stage}, {'close box' if by_box else 'Cancel'}"

                filled(t, run, rows_a, rows_b)
                state = state or run("StateOf")
                run("StopAt", stage, by_box)
                run("ClickReconcile")
                t.same((run("TakeNotes"), run("OpenForms")), ("Stopped with Esc.", 0), label)
                t.same((t.app.Workbooks.Count, run("StateOf")), (books, state), f"{label}, state")

        filled(t, run, rows_a, rows_b)
        run("StopAt", "", False)
        run("ClickReconcile")
        t.same((run("TakeNotes"), t.app.Workbooks.Count), ("", books + 1), "the next run is not stopped")


def status_bar(t):
    written = [
        ("svcReconcileReport", line, line.replace("Application.StatusBar =", "WriteBar"))
        for line in STATUS_LINES
    ]

    with form(t, *written) as run:
        for label in ("first run", "second run"):
            filled(t, run)
            run("ClickReconcile")
            notes = run("TakeNotes").split("|")
            t.same([note for note in notes if note != "bar Boolean FALSE"], [], label)

        filled(t, run)
        run("ShowInBar", "mine")
        run("ClickReconcile")
        t.same((run("TakeNotes").split("|")[-1], t.app.StatusBar), ("bar String MINE", "mine"), "a real text")
        t.app.StatusBar = False


def one_run_at_a_time(t):
    """What the engine's DoEvents lets through: a second click, another range, the close box."""
    during = (
        "frmReconciler", REPORT_CALL,
        'message = "recorded": btnReconcile_Click: btnPickA_Click: Unload Me: '
        'Note "still open: " & Me.Controls("lblRangeA").Caption',
    )

    with form(t, during) as run:
        filled(t, run)
        run("ClickReconcile")
        t.same(run("TakeNotes"), f"still open: {place(t, 'A1:F2')}|recorded", "notes")
        t.same(run("OpenForms"), 0, "closed at the end")

    with form(t, RECORDER) as run:
        filled(t, run)
        run("ClickAtNextNote")
        run("ClickReconcile")
        t.same(run("TakeNotes"), "recorded", "a click while the message shows")


def shortcut(t):
    question = "Apply the accepted suggestions?\r\nNotes typed beside a suggestion go away with it."
    ok, cancel = 1, 2

    with form(t) as run:
        def press(expected, label, answer=cancel):
            run("SetAnswer", answer)
            run("show_rc")
            t.same(run("TakeNotes"), expected, label)

        t.ws.Parent.Activate()
        press("form", "an ordinary workbook")

        report = reconcile(t, [row(30)], [row(30, DAY + 1), row(30, DAY + 2)])
        press(question, "cancelled")
        press(f"{question}|Type Yes in the Accept column first.", "nothing accepted", ok)

        report.Worksheets("Suggested").Range("A2").Value = "Yes"
        press(question, "cancelled with a Yes")
        t.same(len(rows_of(report, "Matched")), 1, "nothing applied")

        press(question, "applied", ok)
        t.same([cells[1] for cells in rows_of(report, "Matched")[1:]], ["Accepted by user"] * 2, "matched")


CASES = {
    "form/lists": lists,
    "form/amount or debit and credit": amount_or_debit_credit,
    "form/picking": picking,
    "form/picking again": picking_again,
    "form/refuses": refuses,
    "form/handed over": handed_over,
    "form/blank not remembered": blank_not_remembered,
    "form/whole run": whole_run,
    "form/messages of a run": messages_of_a_run,
    "form/stopped by the form": stopped_by_the_form,
    "form/status bar": status_bar,
    "form/one run at a time": one_run_at_a_time,
    "form/shortcut": shortcut,
}
