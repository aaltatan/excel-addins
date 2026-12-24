import hashlib
import re
import zipfile

MANUAL, AUTOMATIC = -4135, -4105
RENAME = ("Rename column", "A", "New", "", "", "", "", "")
NO_RESULT = ("Failed", 0, 0, 0)


def step(tool, column="", new="", *options):
    return (tool, column, new, *options, *[""] * (5 - len(options)))


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def make(t, name, rows, change=None, file_format=51, **options):
    """A workbook holding rows (texts stay texts), after change(sheet)."""
    path = t.tmp / name
    book = t.app.Workbooks.Add()
    sheet = book.Worksheets(1)
    cells = sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(rows), len(rows[0])))
    cells.Value = [["'" + item if isinstance(item, str) else item for item in row] for row in rows]

    if change:
        change(sheet)

    book.SaveAs(str(path), FileFormat=file_format, **options)
    book.Close(False)

    return path


def run_file(t, path, recipe, output):
    """RunFile, called from VBA: Excel takes no array holding an array from outside."""
    shim = t.app.Workbooks.Add()

    try:
        shim.VBProject.VBComponents.Add(1).CodeModule.AddFromString(
            "Function Go(addin, path, sheet, headerRow, steps, output)\r\n"
            """Go = Application.Run("'" & addin & "'!RunFile", path, Array("", sheet, headerRow, steps), output)\r\n"""
            "End Function\r\n"
        )

        # an add-in is not counted as an open workbook
        shim.IsAddin = True

        return tuple(t.app.Run(f"'{shim.Name}'!Go", t.addin_name, str(path), *recipe, str(output)))

    finally:
        shim.Close(False)


def run(t, path, *steps, sheet="", header_row=1, output="out.xlsx"):
    """RunFile's result. The input must keep every byte, and only the output may be new."""
    before = digest(path)
    files = {file.name for file in t.tmp.iterdir()}
    books = t.app.Workbooks.Count

    got = run_file(t, path, (sheet, header_row, steps or (RENAME,)), t.tmp / output)

    expected = files if got[1] == "Failed" else files | {output}
    t.same(digest(path), before, f"{path.name}: input")
    t.same({file.name for file in t.tmp.iterdir()}, expected, f"{path.name}: files")
    t.same(t.app.Workbooks.Count, books, f"{path.name}: open workbooks")
    t.same(t.app.CutCopyMode, False, f"{path.name}: copy mode")
    t.same(got[0], path.name, f"{path.name}: name")

    return got


def fails(t, path, message, **options):
    got = run(t, path, **options)

    t.same((got[1], got[2], got[3], got[6]), NO_RESULT, f"{path.name}: result")
    t.same(got[5].startswith(message), True, f"{path.name}: message {got[5]!r}")


def saved(t, address, read=lambda cells: [list(row) for row in cells.Value2], output="out.xlsx"):
    if not (t.tmp / output).exists():
        return "no output"

    book = t.app.Workbooks.Open(str(t.tmp / output), 0, True)

    try:
        return read(book.Worksheets(1).Range(address))

    finally:
        book.Close(False)
        (t.tmp / output).unlink()


def ok(path, before, after):
    return (path.name, "OK", before, after, 0, "", 0)


def formulas(t):
    def change(sheet):
        sheet.Range("B2:B3").Formula = "=A2*2"
        sheet.Range("C2").Formula = '=""'
        sheet.Range("C3").Formula = "=NA()"

    path = make(t, "a.xlsx", [["A", "B", "C"], [2, None, None], [3, None, None]], change)

    t.same(run(t, path), ok(path, 2, 2), "result")
    t.same(saved(t, "A1:C3", lambda cells: [list(row) for row in cells.Formula]),
           [["New", "B", "C"], ["2", "4", ""], ["3", "6", "#N/A"]], "cells")


def not_calculated(t):
    """A file from another program holds formulas without results, which Excel in manual mode leaves empty."""
    made = make(t, "made.xlsx", [["A", "B"], [2, None]], lambda sheet: setattr(sheet.Range("B2"), "Formula", "=A2*2"))
    path = t.tmp / "a.xlsx"

    with zipfile.ZipFile(made) as source, zipfile.ZipFile(path, "w") as target:
        for name in source.namelist():
            target.writestr(name, re.sub(rb"(</f>)<v>[^<]*</v>", rb"\1", source.read(name)))

    t.app.Calculation = MANUAL

    try:
        t.same(run(t, path), ok(path, 1, 1), "result")
        t.same(saved(t, "B2:B3"), [[4], [None]], "cells")
        t.same(t.app.Calculation, MANUAL, "calculation")

    finally:
        t.app.Calculation = AUTOMATIC


def filtered(t):
    rows = [["A", "B"], ["x", 1], ["y", 2], ["x", 3], ["y", 4]]

    def auto(sheet):
        sheet.Range("A1:B5").AutoFilter(1, "x")

    def table(sheet):
        sheet.ListObjects.Add(1, sheet.Range("A1:B5"), None, 1).Range.AutoFilter(1, "x")

    def both(sheet):
        sheet.Range("D1:E5").Value = [["P", "Q"], *rows[1:]]
        table(sheet)
        sheet.Range("D1:E5").AutoFilter(1, "y")

    def advanced(sheet):
        sheet.Range("D1:D2").Value = (("A",), ("x",))
        sheet.Range("A1:B5").AdvancedFilter(1, sheet.Range("D1:D2"))

    def by_hand(sheet):
        sheet.Rows(3).Hidden = True
        sheet.Columns(2).Hidden = True

    for change in (auto, table, both, advanced, by_hand):
        path = make(t, change.__name__ + ".xlsx", rows, change)

        t.same(run(t, path, step("Rename column", "B", "New")), ok(path, 4, 4), change.__name__)
        got = saved(t, "A1:E5")
        t.same([row[:2] for row in got], [["A", "New"], *rows[1:]], change.__name__)

        if change is both:
            t.same([row[3:] for row in got], [["P", "Q"], *rows[1:]], "second filter")


def protected(t):
    rows = [["A", "B"], ["x", 1], ["y", 2]]

    def lock(sheet):
        sheet.Protect("secret")

    def filter_and_lock(sheet):
        sheet.Range("A1:B3").AutoFilter(1, "x")
        lock(sheet)

    path = make(t, "plain.xlsx", rows, lock)

    t.same(run(t, path), ok(path, 2, 2), "no filter")
    t.same(saved(t, "A1:B3"), [["New", "B"], *rows[1:]], "no filter")

    fails(t, make(t, "filter.xlsx", rows, filter_and_lock), "The sheet is protected, so its filter")


def formats(t):
    def change(sheet):
        sheet.Range("A2").NumberFormat = "yyyy-mm-dd"
        sheet.Range("C2").NumberFormat = "0.0%"
        sheet.Range("D2").Style = "Currency"

    path = make(t, "a.xlsx", [["Day", "A", "Rate", "Price"], [46379, "007", 0.1234567, 1.23456789]], change)
    source = t.app.Workbooks.Open(str(path), 0, True)
    price_format = source.Worksheets(1).Range("D2").NumberFormat
    source.Close(False)

    t.same(run(t, path), ok(path, 1, 1), "result")

    got = saved(t, "A2:D2", lambda cells: [(cells(1, column).Value2, cells(1, column).NumberFormat) for column in range(1, 5)])
    t.same(got, [(46379, "yyyy-mm-dd"), ("007", "General"), (0.1234567, "0.0%"), (1.23456789, price_format)], "cells")


def header_row(t):
    rows = [["Report", None], ["December", None], ["A", "B"], ["x", 1], [None, None], ["y", 2]]

    def change(sheet):
        sheet.Range("A1:B1").Merge()

        # formatted cells are no rows
        sheet.Range("A7:B9").NumberFormat = "0.00"

    path = make(t, "a.xlsx", rows, change)

    t.same(run(t, path, step("Delete blank rows"), header_row=3), ok(path, 3, 2), "result")
    t.same(saved(t, "A1:B6"), [*rows[:4], ["y", 2], [None, None]], "cells")


def sheets(t):
    def change(sheet):
        hidden = sheet.Parent.Worksheets.Add()
        sheet.Move(hidden)
        hidden.Name = "Data"
        hidden.Range("C4:C5").Value = (("A",), ("x",))
        hidden.Visible = 2

    path = make(t, "a.xlsx", [["A"], ["first"]], change)

    t.same(run(t, path), ok(path, 1, 1), "first")
    t.same(saved(t, "A1:A2"), [["New"], ["first"]], "first")

    t.same(run(t, path, sheet="data", header_row=4), ok(path, 1, 1), "hidden")
    t.same(saved(t, "C4:C5"), [["New"], ["x"]], "hidden")

    fails(t, path, 'The file has no sheet named "Sales".', sheet="Sales")


def password(t):
    fails(t, make(t, "a.xlsx", [["A"], ["x"]], Password="secret"), "The file could not be opened")


def macro_off(t):
    marker = t.tmp / "ran.txt"

    def change(sheet):
        book = sheet.Parent
        code = book.VBProject.VBComponents(book.CodeName or "ThisWorkbook").CodeModule
        code.AddFromString(
            f'Private Sub Workbook_Open()\r\n    Open "{marker}" For Output As #1\r\n    Close #1\r\nEnd Sub\r\n'
        )

    path = make(t, "a.xlsm", [["A"], ["x"]], change, file_format=52)
    t.app.AutomationSecurity = 1
    t.app.EnableEvents = True

    try:
        t.same(run(t, path), ok(path, 1, 1), "result")
        t.same(marker.exists(), False, "macro ran")

    finally:
        t.app.EnableEvents = False


def settings_back(t):
    path = make(t, "a.xlsx", [["A"], ["x"]])

    def settings():
        return (t.app.AutomationSecurity, t.app.DisplayAlerts, t.app.EnableEvents, t.app.ScreenUpdating,
                t.app.Calculation)

    try:
        for alerts, calculation in ((True, MANUAL), (False, AUTOMATIC)):
            t.app.AutomationSecurity = 1
            t.app.EnableEvents = True
            t.app.DisplayAlerts = alerts
            t.app.Calculation = calculation
            before = settings()

            t.same(run(t, path)[1], "OK", "success")
            t.same(settings(), before, "after success")
            (t.tmp / "out.xlsx").unlink()

            t.same(run(t, path, sheet="none")[1], "Failed", "no sheet")
            t.same(settings(), before, "after a missing sheet")

            t.same(run(t, path, step("Delete column", "none"))[1], "Failed", "no column")
            t.same(settings(), before, "after a failed step")

    finally:
        t.app.DisplayAlerts = False
        t.app.EnableEvents = False
        t.app.Calculation = AUTOMATIC


def check(t):
    path = make(t, "a.xlsx", [["Day", "A"], ["1/2/2026", "x"], ["abc", "y"]])

    got = run(t, path, step("Read text as dates", "Day", "", "dmy"))
    t.same(got, (path.name, "Check", 2, 2, 0, "", 1), "result")
    t.same(saved(t, "A1:B3"), [["Day", "A"], [46054, "x"], [None, "y"]], "cells")


def step_fails(t):
    path = make(t, "a.xlsx", [["A"], ["x"]])

    got = run(t, path, RENAME, step("Read text as dates", "New", "", "dmy"))
    t.same(got, (path.name, "Failed", 1, 0, 2, "Nothing in column 1 could be read as a date.", 0), "result")


def output_exists(t):
    path = make(t, "a.xlsx", [["A"], ["x"]])
    (t.tmp / "out.xlsx").write_bytes(b"mine")

    fails(t, path, "The output file already exists")
    t.same((t.tmp / "out.xlsx").read_bytes(), b"mine", "file")

    # found only when the finished file is put in its place, as a file that appears during the run is
    (t.tmp / "taken.xlsx").mkdir()
    got = run(t, path, output="taken.xlsx")
    t.same((got[1], got[3]), ("Failed", 0), f"taken {got}")

    fails(t, path, "An output file name must end in .xlsx.", output="out.xls")


def already_open(t):
    path = make(t, "a.xlsx", [["A"], ["x"]])
    book = t.app.Workbooks.Open(str(path))
    book.Worksheets(1).Range("A2").Value = "changed"

    fails(t, path, "A workbook named a.xlsx is already open in Excel.")
    t.same(book.Worksheets(1).Range("A2").Value, "changed", "still open and changed")


def nothing_open(t):
    """Excel has no calculation mode while no workbook is open."""
    path = make(t, "a.xlsx", [["A"], ["x"]])
    t.ws.Parent.Close(False)

    t.same(run(t, path), ok(path, 1, 1), "result")
    t.same(saved(t, "A1:A2"), [["New"], ["x"]], "cells")


def dates_1904(t):
    def change(sheet):
        sheet.Parent.Date1904 = True
        sheet.Range("A2").NumberFormat = "yyyy-mm-dd"
        sheet.Range("A2").Value2 = 46379 - 1462

    path = make(t, "a.xlsx", [["Day", "Text", "Hijri"], [None, "23/12/2026", "12/07/1447"]], change)
    steps = (
        step("Date parts", "Day", "P", "YMD"),
        step("Read text as dates", "Text", "", "dmy"),
        step("Hijri / Gregorian", "Hijri", "", "to gregorian"),
        step("Hijri / Gregorian", "Day", "H", "to hijri"),
    )

    def read(cells):
        dates = [str(cells(1, column).Value)[:10] for column in (1, 6, 7)]

        return (cells.Worksheet.Parent.Date1904, dates, [cells(1, column).Value2 for column in (1, 2, 3, 4, 5)])

    t.same(run(t, path, *steps), ok(path, 1, 1), "result")
    t.same(saved(t, "A2:G2", read),
           (True, ["2026-12-23", "2026-12-23", "2026-01-01"], [44917, "14/07/1448", 2026, 12, 23]), "cells")


def old_formats(t):
    for name, file_format in (("a.xls", 56), ("a.xlsb", 50)):
        path = make(t, name, [["A", "B"], ["007", 1.5]], file_format=file_format)

        t.same(run(t, path), ok(path, 1, 1), name)
        t.same(saved(t, "A1:B2"), [["New", "B"], ["007", 1.5]], name)


def copy_of_sheet(t):
    path = make(t, "a.xlsx", [["A"], ["x"]])

    message, book = t.run("CopyOfSheet", str(path), "")
    t.same((message, book.Path, book.Worksheets(1).Range("A2").Value), ("", "", "x"), "copy")
    t.same([other.Name for other in t.app.Workbooks if other.Name == "a.xlsx"], [], "source closed")

    count = t.app.Workbooks.Count
    t.same(tuple(t.run("CopyOfSheet", str(path), "none")), ('The file has no sheet named "none".', None), "failure")
    t.same(t.app.Workbooks.Count, count, "open workbooks")


# "file/" names are taken in recipe.py
CASES = {
    "run/formulas": formulas,
    "run/not calculated": not_calculated,
    "run/filtered": filtered,
    "run/protected": protected,
    "run/formats": formats,
    "run/header row 3": header_row,
    "run/sheets": sheets,
    "run/password": password,
    "run/macro off": macro_off,
    "run/settings back": settings_back,
    "run/check": check,
    "run/step fails": step_fails,
    "run/output exists": output_exists,
    "run/already open": already_open,
    "run/nothing open": nothing_open,
    "run/1904 dates": dates_1904,
    "run/old formats": old_formats,
    "run/copy of sheet": copy_of_sheet,
}
