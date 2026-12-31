"""The grid of frmAdvancedCopy: places, notes and keys (tools/form_grid.py)."""

import re

from form_grid import FIELD, HALVES, NOTE_SIZE, PAGES, RIGHT, TOOLS, TRACKS

# the keys of HandleKey that are not for a button
OTHER_KEYS = {"S", "Shift+S", "Shift+R", "B", "Shift+A", "R", "F"}

PROBE = """
Option Explicit

Public notes As String

' What a key runs, pressed on a button, or in a box when typing.
Public Function Press(ByVal keyCode As Long, ByVal shift As Integer, ByVal typing As Boolean) As String

    notes = ""
    frmAdvancedCopy.HandleKey keyCode, shift, typing
    Press = notes

End Function

Public Sub CloseForm()

    Unload frmAdvancedCopy

    If Not IsEmpty(GetAllSettings("ExcelAddins", "AdvancedCopyTests")) Then DeleteSetting "ExcelAddins", "AdvancedCopyTests"

End Sub
"""


def designer(case):
    return case.app.Workbooks(case.addin_name).VBProject.VBComponents("frmAdvancedCopy").Designer


def pages(case):
    tabs = designer(case).Controls("mpTabs")

    return {name: list(tabs.Pages(name).Controls) for name in PAGES}


def grid(case):
    lefts = {*TRACKS, *HALVES, *(track + FIELD for track in TRACKS)}
    tabs = designer(case).Controls("mpTabs")

    for page, controls in pages(case).items():
        boxes = [(c.Name, c.Left, c.Top, c.Left + c.Width, c.Top + c.Height) for c in controls]

        for index, (name, left, top, right, bottom) in enumerate(boxes):
            # the three switches of the pattern share one track
            if name not in ("chkRegexM", "chkRegexI"):
                case.same(any(abs(left - x) < 0.5 for x in lefts), True, f"{name} on a column of the grid")

            case.same(right <= RIGHT + 0.5 and bottom + 27 <= tabs.Height + 0.5, True, f"{page}: {name} inside")

            for other, left2, top2, right2, bottom2 in boxes[index + 1:]:
                overlap = min(right, right2) - max(left, left2) > 0.5 and min(bottom, bottom2) - max(top, top2) > 0.5
                case.same(overlap, False, f"{name} over {other}")


def notes(case):
    found = {}

    for controls in pages(case).values():
        found.update({control.Name: control for control in controls})

    case.same({name for name in found if name.startswith("btn")}, set(TOOLS), "every button has a key")
    keys = [key for key, _ in TOOLS.values()]
    case.same(len(set(keys) | OTHER_KEYS), len(keys) + len(OTHER_KEYS), "no key twice")

    for name, (key, text) in TOOLS.items():
        button, note = found[name], found["note" + name[3:]]
        case.same(note.Caption, f"[{key}]  {text}", f"{name}: note")
        case.same((round(note.Left), 0 <= note.Top - button.Top - button.Height < 3), (round(button.Left), True),
                  f"{name}: note under it")
        case.same(re.findall(r"Key (\S+)\.", button.ControlTipText), [key], f"{name}: key in the tooltip")

        # what the note needs, against what it has
        note.AutoSize = True
        case.same(float(note.Font.Size), float(NOTE_SIZE), f"{name}: size")
        case.same(note.Width <= button.Width, True, f"{name}: the note fits ({note.Width})")


def regex(case):
    found = {c.Name: c for c in pages(case)["pgText"]}
    buttons = [found[name] for name in ("btnRegexMatches", "btnRegexTest", "btnRegexReplace")]
    case.same(len({round(button.Top) for button in buttons}), 1, "the three buttons in one row")
    case.same(found["txtRegexPattern"].Top < buttons[0].Top, True, "the pattern above them")
    case.same(found["txtRegexWith"].Top > buttons[2].Top and found["lblRegexWith"].Left >= buttons[2].Left - 0.5, True,
              "With under Regex: replace")


def keys(case):
    path = case.tmp / "Form.xlam"
    case.app.Workbooks(case.addin_name).SaveCopyAs(str(path))
    copy = case.app.Workbooks.Open(str(path))

    try:
        memory = copy.VBProject.VBComponents("coreMemory").CodeModule
        form = copy.VBProject.VBComponents("frmAdvancedCopy").CodeModule

        # each tool only says its name, and nothing touches the user's own window size
        for code, pattern, new in (
            (memory, r'(?m)^(Private Const SECTION_NAME As String = )"[^"]*"', r'\1"AdvancedCopyTests"'),
            (form, r"(?m)^(Public Sub (btn\w+)_Click\(\)\n)", r'\1notes = notes & "\2": Exit Sub' + "\n"),
            # VBA can't make a ReturnInteger, so the copy takes a plain number
            (form, r"(Sub HandleKey\(ByVal KeyCode As )MSForms\.ReturnInteger", r"\1Variant"),
        ):
            text, count = re.subn(pattern, new, code.Lines(1, code.CountOfLines).replace("\r\n", "\n"))
            case.same(count, len(TOOLS) if "btn" in pattern else 1, "lines changed")
            code.DeleteLines(1, code.CountOfLines)
            code.AddFromString(text.replace("\n", "\r\n"))

        copy.VBProject.VBComponents.Add(1).CodeModule.AddFromString(PROBE)
        case.ws.Parent.Activate()

        def press(code, shift=0, typing=False):
            return case.app.Run(f"'{copy.Name}'!Press", code, shift, typing)

        try:
            for name, (key, _) in TOOLS.items():
                shift = int(key.startswith("Shift+"))
                case.same(press(ord(key[-1]), shift), name, key)
                case.same(press(ord(key[-1]), shift, True), "", f"{key} in a box is typing")

                if key.isdigit():
                    case.same(press(96 + int(key)), name, f"{key} of the number pad")

            case.same(press(ord("Z")), "", "a key without a tool")

        finally:
            case.app.Run(f"'{copy.Name}'!CloseForm")

    finally:
        copy.Close(False)


CASES = {f"form_grid/{function.__name__}": function for function in (grid, notes, regex, keys)}
