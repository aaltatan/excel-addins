"""Start the date picker on 1 January when the cell holds only a year (2025), and give the cell
it writes to a date format.

date_picker_year.py             builds build/Date Picker.xlam from addins/, for check.py date-picker
date_picker_year.py --publish   moves the built (and checked) file to addins/
"""

import shutil
import sys
import tempfile
from pathlib import Path

from build import ROOT, excel
from similar_names import apply_changes, publish

PUBLISHED = ROOT / "addins" / "Date Picker.xlam"
TARGET = ROOT / "build" / PUBLISHED.name

FORM = "frmDatePicker"

CHANGES = [
    (
        FORM,
        "' words. It starts on the active cell's date, or today.\n",
        "' words. It starts on the active cell's date, on 1 January when the cell holds\n"
        "' only a year (2025, as a number or text), or today.\n",
    ),
    (
        FORM,
        "' KNOWN ISSUES\n",
        "' CHANGED 2026-12-30 (asked by the user)\n"
        "'   * A cell holding only a year starts the form on 1 January of that year (it\n"
        "'     started on today).\n"
        "'   * A cell with a number, text or time format gets yyyy-mm-dd with the date (it\n"
        "'     showed 45658, a text or 0:00). A format that shows a date stays.\n"
        "'\n"
        "' KNOWN ISSUES\n",
    ),
    (
        FORM,
        "        If Len(cellValue) > 0 And IsDate(cellValue) Then shownDate = CDate(cellValue)\n",
        "\n"
        "        If Trim$(cellValue) Like \"####\" Then\n"
        "\n"
        "            If CLng(cellValue) >= MIN_YEAR Then shownDate = DateSerial(CLng(cellValue), 1, 1)\n"
        "\n"
        "        ElseIf Len(cellValue) > 0 And IsDate(cellValue) Then\n"
        "            shownDate = CDate(cellValue)\n"
        "        End If\n"
        "\n",
    ),
    (
        FORM,
        "    On Error GoTo Failed\n"
        "\n"
        "    ActiveCell.Value = CurrentDate()\n"
        "    Unload Me\n",
        "    ' a protected sheet can refuse the format: the date is written all the same\n"
        "    On Error Resume Next\n"
        "\n"
        "    ' before writing, or the cell keeps the date as text\n"
        '    If ActiveCell.NumberFormat = "@" Then ActiveCell.NumberFormat = "yyyy-mm-dd"\n'
        "\n"
        "    On Error GoTo Failed\n"
        "\n"
        "    ActiveCell.Value = CurrentDate()\n"
        "\n"
        "    On Error Resume Next\n"
        "\n"
        "    ' a number here means that the cell's format does not show a date (a time format too)\n"
        '    If IsNumeric(ActiveCell.Value) Then ActiveCell.NumberFormat = "yyyy-mm-dd"\n'
        "\n"
        "    On Error GoTo Failed\n"
        "\n"
        "    Unload Me\n",
    ),
]


def main():
    if "--publish" in sys.argv[1:]:
        return publish(PUBLISHED, TARGET)

    TARGET.parent.mkdir(exist_ok=True)

    # so that a failed run leaves no older one for check.py to pass
    TARGET.unlink(missing_ok=True)

    with excel() as app, tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / PUBLISHED.name
        shutil.copyfile(PUBLISHED, work)
        book = app.Workbooks.Open(str(work))

        try:
            apply_changes(book.VBProject, CHANGES)
            book.Save()

        finally:
            book.Close(False)

        shutil.copyfile(work, TARGET)

    print(f"Built {TARGET}")


if __name__ == "__main__":
    main()
