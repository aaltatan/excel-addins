"""What frmDatePicker starts on and writes, for what the active cell holds (tools/date_picker_year.py)."""

from datetime import date

PROBE = """
Option Explicit

' The date in the boxes when the form opens on the active cell.
Public Function StartDate() As String

    frmDatePicker.Show vbModeless
    frmDatePicker.StartNow
    StartDate = frmDatePicker.ComboYear.Text & "-" & frmDatePicker.ComboMonth.Text & "-" & frmDatePicker.ComboDays.Text
    Unload frmDatePicker

End Function

' Enter pressed as soon as the form opens.
Public Sub EnterDate()

    frmDatePicker.Show vbModeless
    frmDatePicker.StartNow
    frmDatePicker.WriteNow

End Sub
"""

# run directly: a DoEvents for the Activate event also lets in keys typed meanwhile (Down = a day less)
START_NOW = """
Public Sub StartNow()

    UserForm_Activate

End Sub

Public Sub WriteNow()

    WriteDate

End Sub
"""

TODAY = None

# value (dates as serials: pywin32 shifts a datetime by the time zone), number format, the date shown
STARTS = [
    (2025, "General", "2025-01-01"),
    (2012, "0", "2012-01-01"),
    ("2025", "@", "2025-01-01"),
    (" 2012 ", "@", "2012-01-01"),
    (1900, "General", "1900-01-01"),
    (1899, "General", TODAY),
    (2025.5, "General", TODAY),
    (20255, "General", TODAY),
    (None, "General", TODAY),
    ("abc", "@", TODAY),
    ("=NA()", "General", TODAY),
    (45351, "yyyy-mm-dd", "2024-02-29"),
    # a real date shown as its year only stays that date
    (45429, "yyyy", "2024-05-17"),
    ("2024-05-17", "@", "2024-05-17"),
]

# number format, the format after Enter (None: any that shows a date)
WRITES = [
    ("General", None),
    ("0", "yyyy-mm-dd"),
    ("#,##0.00", "yyyy-mm-dd"),
    ("$#,##0.00", "yyyy-mm-dd"),
    ("0%", "yyyy-mm-dd"),
    ("dd/mm/yyyy", "dd/mm/yyyy"),
    ("yyyy", "yyyy"),
    ("@", "@"),
]


def on_copy(case, check):
    path = case.tmp / "Form.xlam"
    case.app.Workbooks(case.addin_name).SaveCopyAs(str(path))
    copy = case.app.Workbooks.Open(str(path))

    try:
        copy.VBProject.VBComponents("frmDatePicker").CodeModule.AddFromString(START_NOW)
        copy.VBProject.VBComponents.Add(1).CodeModule.AddFromString(PROBE)
        case.ws.Parent.Activate()
        cell = case.ws.Range("A1")
        cell.Select()

        check(cell, lambda macro: case.app.Run(f"'{copy.Name}'!{macro}"))

    finally:
        copy.Close(False)


def fill(cell, value, number_format):
    cell.Clear()
    cell.NumberFormat = number_format
    cell.Value = value


def start(case):
    def check(cell, run):
        for value, number_format, expected in STARTS:
            fill(cell, value, number_format)
            case.same(run("StartDate"), expected or date.today().isoformat(), f"{value!r} as {number_format}")

    on_copy(case, check)


def write(case):
    def check(cell, run):
        for number_format, expected in WRITES:
            # in a date format 2025 would be a day in 1905
            fill(cell, 45658 if "y" in number_format else 2025, number_format)
            run("EnterDate")

            if number_format == "@":
                case.same(isinstance(cell.Value2, str), True, "a text cell stays text")

            else:
                case.same(cell.Value2, 45658.0, f"{number_format}: the date")

            if expected:
                case.same(cell.NumberFormat, expected, f"{number_format}: the format")

            else:
                case.same(isinstance(cell.Value, float), False, f"{number_format}: shown as a date")

        # an open cell of a protected sheet: written, though its format can't change
        fill(cell, 2025, "0")
        cell.Locked = False
        case.ws.Protect()
        run("EnterDate")
        case.same((cell.Value2, cell.NumberFormat), (45658.0, "0"), "protected sheet")
        case.ws.Unprotect()

    on_copy(case, check)


CASES = {"start": start, "write": write}
