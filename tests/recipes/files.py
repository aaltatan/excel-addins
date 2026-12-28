import hashlib
import re
import threading
import zipfile
from html import escape, unescape

import win32clipboard

MANUAL, AUTOMATIC = -4135, -4105
ESC_KEY = 1
STALE = ("The file has formulas without up-to-date results, and its macros are off. "
         "Open it in Excel, save it, and try again.")
NOT_A_WORKBOOK = "This is not a real Excel workbook: open it in Excel, save it as .xlsx, and try again."

# what openpyxl and XlsxWriter write
OTHER_PROGRAM = b'<calcPr calcId="124519" fullCalcOnLoad="1"/>'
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


def edited(t, made, calc=None, stored=None, results=rb"(</f>)<v>[^<]*</v>"):
    """A copy of a file with another calcPr element, and with stored in place of the formulas' results."""
    path = t.tmp / f"edited {made.name}"

    with zipfile.ZipFile(made) as source, zipfile.ZipFile(path, "w") as target:
        for name in source.namelist():
            data = source.read(name)

            if name == "xl/workbook.xml" and calc is not None:
                data = re.sub(rb"<calcPr[^>]*/>", calc, data)

            if name.startswith("xl/worksheets/sheet") and stored is not None:
                data = re.sub(results, rb"\1" + stored, data)

            target.writestr(name, data)

    return path


def add_function(sheet):
    code = sheet.Parent.VBProject.VBComponents.Add(1).CodeModule
    code.AddFromString("Function MyF(x)\r\n    MyF = x * 5\r\nEnd Function\r\n")


def both_modes(t, check):
    """check(mode) in Automatic and in Manual mode."""
    try:
        for mode in (AUTOMATIC, MANUAL):
            t.app.Calculation = mode
            check(mode)

    finally:
        t.app.Calculation = AUTOMATIC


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
    t.app.CalculationInterruptKey = ESC_KEY
    calculation = t.app.Calculation

    got = run_file(t, path, (sheet, header_row, steps or (RENAME,)), t.tmp / output)

    expected = files if got[1] == "Failed" else files | {output}
    t.same(digest(path), before, f"{path.name}: input")
    t.same({file.name for file in t.tmp.iterdir()}, expected, f"{path.name}: files")
    t.same(t.app.Workbooks.Count, books, f"{path.name}: open workbooks")
    t.same(t.app.CutCopyMode, False, f"{path.name}: copy mode")
    t.same(got[0], path.name, f"{path.name}: name")
    t.same(t.app.CalculationInterruptKey, ESC_KEY, f"{path.name}: interrupt key")

    if books:
        t.same(t.app.Calculation, calculation, f"{path.name}: calculation mode")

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


def keeps_clipboard(t, action, label):
    """Excel died of its own clipboard copy while closing a workbook. Tried twice: another program may copy too."""
    for _ in range(2):
        before = win32clipboard.GetClipboardSequenceNumber()
        action()
        is_kept = win32clipboard.GetClipboardSequenceNumber() == before

        if is_kept:
            break

    t.same(is_kept, True, f"{label}: clipboard kept")


def clipboard(t):
    rows = [["Day", "A"], ["1/2/2026", "x"], ["2/2/2026", 5]]
    path = make(t, "a.xlsx", rows)
    not_calculated = edited(t, make(t, "b.xlsx", rows, lambda sheet: setattr(sheet.Range("B3"), "Formula", "=1+1")),
                            OTHER_PROGRAM)
    steps = (step("Read text as dates", "Day", "", "dmy"), step("Regex replace", "A", "", "x", "y"),
             step("Date parts", "Day", "P", "Y"), step("Fill blanks down", "A"), step("Delete blank rows"),
             step("Delete column", "A"))

    for source in (path, not_calculated):

        def go():
            output = t.tmp / "out.xlsx"
            output.unlink(missing_ok=True)
            t.same(run_file(t, source, ("", 1, steps), output)[1], "OK", source.name)

        keeps_clipboard(t, go, source.name)


def text_kinds(t):
    """Texts that Excel would read as something else, in a column of texts and beside other kinds of cells."""
    texts = ["007", "1/2", "=A1", "TRUE", "5%", "#N/A", "'x", " 12 ", "a\nb"]
    long = "z" * 32767
    last = len(texts) + 1

    def change(sheet):
        for column in "ABC":
            sheet.Range(f"{column}{last + 1}").Formula = '=""'

        sheet.Range(f"B{last + 2}").Formula = "=NA()"
        sheet.Range(f"B{last + 3}").Formula = "=1=1"
        sheet.Range(f"B{last + 4}").Value2 = 46000.5
        sheet.Range(f"B{last + 4}").NumberFormat = "yyyy-mm-dd hh:mm"
        sheet.Range(f"B{last + 5}").Value2 = 1.23456789
        sheet.Range(f"B{last + 5}").Style = "Currency"
        sheet.Range(f"C2:C{last}").NumberFormat = "@"

        # the tools that change texts refuse a column with such a long one
        sheet.Range("E1:F2").Value = (("Long", "Long mixed"), (long, long))
        sheet.Range("F3").Value = 1

    path = make(t, "a.xlsx", [["Texts", "Mixed", "As text", "D"], *([text] * 3 + [1] for text in texts)], change)

    def read(cells):
        return [[(cells(row, column).Value2, cells(row, column).WrapText) for row in range(1, last + 5)]
                for column in range(1, 4)], cells(1, 5).Value2 == long, cells(1, 6).Value2 == long

    def cells(*steps):
        got = run(t, path, *steps)
        t.same(got[1], "OK", got[5])

        return saved(t, f"A2:C{last + 5}", read)

    kept = [*texts, ""]
    blank = [None] * 4
    others = [-2146826246, True, 46000.5, 1.23456789]

    def expected(texts_now):
        return [[(value, False) for value in texts_now + rest] for rest in (blank, others, blank)], True, True

    t.same(cells(step("Rename column", "D", "New")), expected(kept), "copied")

    # a later step neither sees nor loses the apostrophe that keeps a text
    find = [step("Find and replace", name, "", "7", "8") for name in ("Texts", "Mixed", "As text")]
    t.same(cells(*find), expected(["008", *kept[1:]]), "find and replace")


def long_texts(t):
    """Excel refuses to write a text over 8,192 characters that looks like a formula, even in a Text cell."""
    texts = [first + "z" * 9000 for first in "=+-@'z"]
    path = make(t, "a.xlsx", [["A", "B"], *([text, "x"] for text in texts)])

    t.same(run(t, path, step("Rename column", "B", "New")), ok(path, 6, 6), "result")
    t.same(saved(t, "A2:A7") == [[text] for text in texts], True, "texts")


def dates_in_place(t):
    def change(sheet):
        sheet.Range("A3").Value2 = 46000.5
        sheet.Range("A3").NumberFormat = "dd/mm/yyyy hh:mm"
        sheet.Range("A4").Formula = '=""'

    path = make(t, "a.xlsx", [["Day", "B"], ["1/2/2026", "x"], [None, "x"], [None, "x"], ["2/2/2026", "x"]], change)

    def read(cells):
        return [(cells(row, 1).Value2, cells(row, 1).NumberFormat) for row in range(1, 5)]

    t.same(run(t, path, step("Read text as dates", "Day", "", "dmy")), ok(path, 4, 4), "result")
    t.same(saved(t, "A2:A5", read),
           [(46054, "yyyy-mm-dd"), (46000.5, "yyyy-mm-dd hh:mm"), (None, "General"), (46055, "yyyy-mm-dd")], "cells")


US_FORMATS = {
    "Dollars": (164, '"$"#,##0.00'),
    "Accounting": (44, '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'),
    "Dollars id 7": (7, '"$"#,##0.00_);\\("$"#,##0.00\\)'),
    "Euro": (165, '[$\u20ac-2]\\ #,##0.00'),
    "Brackets": (166, "#,##0.00_);(#,##0.00)"),
    "Time": (167, "h:mm"),
    "Day": (168, "m/d/yyyy"),
    "ISO day": (169, "yyyy-mm-dd"),
    "Clock": (170, "hh:mm AM/PM"),
}


def us_file(t):
    """A file as Excel on an American computer writes it. Here Excel takes its "$" for the local currency in NumberFormat."""
    names = list(US_FORMATS)

    def change(sheet):
        for column in range(1, len(names) + 1):
            # one decimal more for each column: the format to be replaced in the file
            sheet.Range(sheet.Cells(2, column), sheet.Cells(4, column)).NumberFormat = "0.00000" + "0" * column

    made = make(t, "made.xlsx", [names, [46027.25] * 9, [-1234.5] * 5 + [0.75, 46028, 46028, 0.375], [None] * 9, ["x"] * 9], change)
    path = t.tmp / "us.xlsx"

    with zipfile.ZipFile(made) as source, zipfile.ZipFile(path, "w") as target:
        for name in source.namelist():
            data = source.read(name)

            if name == "xl/styles.xml":
                text = data.decode()

                for column, (number, code) in enumerate(US_FORMATS.values(), 1):
                    old = re.search(rf'<numFmt numFmtId="(\d+)" formatCode="0\.0{{{column + 5}}}"/>', text)
                    text = text.replace(old[0], f'<numFmt numFmtId="n{number}" formatCode="{escape(code)}"/>')
                    text = text.replace(f'numFmtId="{old[1]}"', f'numFmtId="n{number}"')

                data = text.replace('numFmtId="n', 'numFmtId="').encode()

            target.writestr(name, data)

    return path


def codes_in(path):
    """{cell: number format} as the file itself holds them, without the General and Text ones. Excel adds backslashes."""
    with zipfile.ZipFile(path) as file:
        styles, sheet = (file.read(f"xl/{name}.xml").decode() for name in ("styles", "worksheets/sheet1"))

    codes = {number: unescape(code).replace("\\", "") for number, code in re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles)}
    used = re.findall(r'<xf numFmtId="(\d+)"', re.search(r"<cellXfs.*?</cellXfs>", styles, re.S)[0])
    cells = {cell: used[int(style)] for cell, style in re.findall(r'<c r="(\w+)" s="(\d+)"', sheet)}

    return {cell: codes.get(number, number) for cell, number in cells.items() if number not in ("0", "49")}


def shown(t, sheet, rows=5):
    cells = sheet.Range(sheet.Cells(1, 1), sheet.Cells(rows, len(US_FORMATS)))
    cells.ColumnWidth = 60

    return [[cells(row, column).Text for column in range(1, len(US_FORMATS) + 1)] for row in range(1, rows + 1)]


def us_formats(t):
    path = us_file(t)
    book = t.app.Workbooks.Open(str(path), 0, True)
    expected = shown(t, book.Worksheets(1))
    book.Close(False)
    codes = codes_in(path)
    t.same("$" in expected[1][0], True, f"the source shows {expected[1]}")
    t.same(len(codes), 27, "formatted cells of the source")

    # none of these changes a number, but some tools write the whole column again
    for one_step in (
        step("Clean text", "Dollars", "", "trim", "keep"),
        step("Remove characters", "Accounting", "", "spaces"),
        step("Find and replace", "Dollars id 7", "", "q", "z"),
        step("Regex replace", "Dollars", "", "q", "z"),
        step("Regex replace", "Accounting", "", "q", "z"),
        step("Rename column", "Day", "Day"),
    ):
        label = f"{one_step[0]}, {one_step[1]}"
        t.same(run(t, path, one_step)[1], "OK", label)
        got = codes_in(t.tmp / "out.xlsx")
        t.same({cell: got.get(cell) for cell in codes if got.get(cell) != codes[cell]}, {}, f"{label}: formats in the file")
        t.same(saved(t, "A1", lambda cell: shown(t, cell.Worksheet)), expected, f"{label}: shown")

        message, book = t.run("CopyOfSheet", str(path), "")
        t.same(tuple(t.run("TryStep", book, 1, ("", *one_step), 1)), ("", 0), f"{label}: trial")
        t.same(shown(t, book.Worksheets(1)), expected, f"{label}: shown after the trial")
        book.Close(False)


def formulas(t):
    def change(sheet):
        sheet.Range("B2:B3").Formula = "=A2*2"
        sheet.Range("C2").Formula = '=""'
        sheet.Range("C3").Formula = "=NA()"

    path = make(t, "a.xlsx", [["A", "B", "C"], [2, None, None], [3, None, None]], change)

    t.same(run(t, path), ok(path, 2, 2), "result")
    t.same(saved(t, "A1:C3", lambda cells: [list(row) for row in cells.Formula]),
           [["New", "B", "C"], ["2", "4", ""], ["3", "6", "#N/A"]], "cells")


def stored_values(t):
    """Results that Excel stored are copied, not calculated again: macros are off and linked files closed."""
    other = make(t, "other.xlsx", [[77]])

    def change(sheet):
        add_function(sheet)
        sheet.Range("B2").Formula = "=MyF(A2)"
        sheet.Range("C2").Formula = "=IFERROR(MyF(A2),0)"
        sheet.Range("D2").Formula = "=SUM(C2,5)"

    def with_today(sheet):
        change(sheet)
        sheet.Range("E2").Formula = "=TODAY()-TODAY()+3"

    def indirect(sheet):
        # a real "" is no missing result
        sheet.Range("C2").Formula = '=IF(A2=2,"","x")'

        book = t.app.Workbooks.Open(str(other))
        sheet.Range("B2").Formula = f"""=INDIRECT("'[other.xlsx]"&"{book.Worksheets(1).Name}'!A1")"""
        book.Close(False)

    rows = [["A", "B", "C", "D", "E"], [2, None, None, None, None]]
    vba = make(t, "vba.xlsm", rows, change, 52)

    for path, expected in (
        (vba, [2, 10, 10, 15, None]),
        (make(t, "today.xlsm", rows, with_today, 52), [2, 10, 10, 15, 3]),
        (edited(t, vba, b'<calcPr calcId="145621"/>'), [2, 10, 10, 15, None]),
        (make(t, "indirect.xlsx", rows, indirect), [2, 77, "", None, None]),
    ):

        def check(mode):
            t.same(run(t, path), ok(path, 1, 1), f"{path.name} {mode}")
            t.same(saved(t, "A2:E2"), [expected], f"{path.name} {mode}")

        both_modes(t, check)


def blank_in_array(t):
    """An array formula over several cells, one of them blank: Excel calculates it whole or not at all."""
    rows = [["A", "B", "C", "D"], [1, None, None, None], [1, None, None, 7]]

    def array(sheet):
        # needs no list separator, which FormulaArray takes from the system
        sheet.Range("B2:B3").FormulaArray = '=D2:D3&""'

    def on_other_sheet(sheet):
        other = sheet.Parent.Worksheets.Add()
        sheet.Move(other)
        other.Range("D3").Value = 7
        array(other)
        sheet.Range("B2").Formula = '=IF(A2=1,"","x")'

    def with_code(sheet):
        add_function(sheet)
        array(sheet)
        sheet.Range("C2").Formula = "=MyF(A2)"

    for path, expected in (
        (make(t, "array.xlsx", rows, array), [["", None], ["7", None]]),
        (make(t, "other.xlsx", rows, on_other_sheet), [["", None], [None, None]]),
        (make(t, "code.xlsm", rows, with_code, 52), [["", 5], ["7", None]]),
    ):

        def check(mode):
            t.same(run(t, path), ok(path, 2, 2), f"{path.name} {mode}")
            t.same(saved(t, "B2:C3"), expected, f"{path.name} {mode}")

        both_modes(t, check)


def protected_array(t):
    """A protected sheet does not say how far an array formula goes."""
    rows = [["A", "B", "C", "D", "E"], [1, None, None, None, None], [1, None, None, 7, None]]
    linked = make(t, "linked.xlsx", [[77]])

    def linked_value(cell):
        book = t.app.Workbooks.Open(str(linked))
        cell.Formula = f"""=INDIRECT("'[linked.xlsx]"&"{book.Worksheets(1).Name}'!A1")"""
        book.Close(False)

    def one_cell(sheet):
        sheet.Range("B2").FormulaArray = '=D2&""'
        sheet.Protect("secret")

    def both_blank(sheet):
        sheet.Range("B2:B3").FormulaArray = '=E2:E3&""'
        sheet.Protect("secret")

    # calculated with the whole sheet, which loses the 77
    def partly_blank(sheet):
        sheet.Range("B2:B3").FormulaArray = '=D2:D3&""'
        linked_value(sheet.Range("C2"))
        sheet.Protect("secret")

    # the sheet after the protected one reads the 77 too
    def on_other_sheet(sheet):
        first = sheet.Parent.Worksheets.Add()
        sheet.Range("B2").Formula = f"=IF('{first.Name}'!C2=77,\"\",1)"
        first.Range("D3").Value = 7
        partly_blank(first)

    for change, sheet_number, expected in (
        (one_cell, 1, [["", None], [None, None]]),
        (both_blank, 1, [["", None], ["", None]]),
        (partly_blank, 1, [["", 77], ["7", None]]),
        (on_other_sheet, 2, [["", None], [None, None]]),
    ):
        path = make(t, change.__name__ + ".xlsx", rows, change)
        book = t.app.Workbooks.Open(str(path), 0, True)
        name = book.Worksheets(sheet_number).Name
        book.Close(False)

        def check(mode):
            t.same(run(t, path, sheet=name), ok(path, 2, 2), f"{path.name} {mode}")
            t.same(saved(t, "B2:C3"), expected, f"{path.name} {mode}")

        both_modes(t, check)


def protected_missing(t):
    """Results really missing from an array on a protected sheet are still noticed."""

    def change(sheet):
        sheet.Range("B2:B3").FormulaArray = '=D2:D3&""'
        sheet.Protect("secret")

    def with_code(sheet):
        add_function(sheet)
        change(sheet)

    # the first cell should show 5, the second is blank
    rows = [["A", "B", "C", "D"], [1, None, None, 5], [1, None, None, None]]
    path = edited(t, make(t, "plain.xlsx", rows, change), stored=b"")

    def check(mode):
        t.same(run(t, path), ok(path, 2, 2), f"result {mode}")
        t.same(saved(t, "B2:B3"), [["5"], [""]], f"cells {mode}")

    both_modes(t, check)

    path = edited(t, make(t, "code.xlsm", rows, with_code, 52), stored=b"")
    both_modes(t, lambda mode: fails(t, path, STALE))


def not_calculated(t):
    """Files from other programs hold formulas without results, or with 0 in their place."""

    def change(sheet):
        # against the order of the sheets
        other = sheet.Parent.Worksheets.Add()
        sheet.Move(other)
        other.Range("A1").Formula = f"='{sheet.Name}'!A2*2"
        sheet.Range("B2").Formula = f"='{other.Name}'!A1"

    made = make(t, "a.xlsx", [["A", "B"], [2, None]], change)

    for calc, stored in ((None, b""), (OTHER_PROGRAM, b""), (OTHER_PROGRAM, b"<v>0</v>"), (b"", b"<v>0</v>")):
        path = edited(t, made, calc, stored)

        def check(mode):
            t.same(run(t, path), ok(path, 1, 1), f"{calc} {stored} {mode}")
            t.same(saved(t, "A2:B2"), [[2, 4]], f"{calc} {stored} {mode}")

        both_modes(t, check)


def blank_results_vba(t):
    """With macros off, a "" that turns into an error proves nothing while another formula has its result."""

    def change(sheet):
        add_function(sheet)
        sheet.Range("B2").Formula = '=IF(MyF(A2)=10,"","x")'
        sheet.Range("C2").Formula = "=MyF(A2)"

    path = make(t, "a.xlsm", [["A", "B", "C"], [2, None, None]], change, 52)

    def check(mode):
        t.same(run(t, path), ok(path, 1, 1), f"result {mode}")
        t.same(saved(t, "A2:C2"), [[2, "", 10]], f"cells {mode}")

    both_modes(t, check)


def not_calculated_vba(t):
    def change(sheet):
        add_function(sheet)
        sheet.Range("B2").Formula = "=MyF(A2)"

    def through_sheet(sheet):
        other = sheet.Parent.Worksheets.Add()
        sheet.Move(other)
        change(other)
        sheet.Range("B2").Formula = f"='{other.Name}'!B2"

    def one_missing(sheet):
        change(sheet)
        sheet.Range("C2").Formula = "=A2*2"

    rows = [["A", "B", "C"], [2, None, None]]
    made = make(t, "a.xlsm", rows, change, 52)
    through = make(t, "through.xlsm", rows, through_sheet, 52)
    one = make(t, "one.xlsm", rows, one_missing, 52)

    for path in (
        edited(t, through, stored=b""),
        edited(t, made, stored=b""),
        edited(t, one, stored=b"", results=rb"(A2\*2</f>)<v>[^<]*</v>"),
    ):
        both_modes(t, lambda mode: fails(t, path, STALE))

    path = edited(t, made, OTHER_PROGRAM)
    both_modes(t, lambda mode: fails(t, path, STALE))

    # nothing to calculate
    path = edited(t, make(t, "plain.xlsm", [["A"], [2]], add_function, 52), OTHER_PROGRAM)
    t.same(run(t, path), ok(path, 1, 1), "no formulas")


def new_error(t):
    def change(sheet):
        book = t.app.Workbooks.Open(str(other))
        sheet.Range("B2").Formula = f"""=INDIRECT("'[other.xlsx]"&"{book.Worksheets(1).Name}'!A1")"""
        book.Close(False)

    other = make(t, "other.xlsx", [[77]])
    path = edited(t, make(t, "a.xlsx", [["A", "B"], [2, None]], change), OTHER_PROGRAM)

    both_modes(t, lambda mode: fails(t, path, "A formula gives an error when calculated here (cell B2)."))


def user_pending(t):
    """The state of Excel's calculation covers the user's workbooks too: theirs stays pending for good here."""
    mine = t.ws.Parent
    mine.ForceFullCalculation = True
    t.ws.Range("A1").Formula = "=B1+NOW()"
    path = edited(t, make(t, "a.xlsx", [["A", "B"], [2, None]],
                          lambda sheet: setattr(sheet.Range("B2"), "Formula", "=A2*2")), OTHER_PROGRAM, b"<v>0</v>")

    def check(mode):
        for is_saved in (True, False):
            t.ws.Range("B1").Value = 5
            mine.Saved = is_saved
            t.same(t.app.CalculationState != 0, True, "pending")

            t.same(run(t, path), ok(path, 1, 1), f"result {mode}")
            t.same(mine.Saved, is_saved, f"saved {mode}")
            t.same(saved(t, "B2:C2"), [[4, None]], f"cells {mode}")

    both_modes(t, check)


def not_a_workbook(t):
    page = t.tmp / "page.xls"
    page.write_text("<html><table><tr><td>A</td></tr><tr><td>007</td></tr><tr><td>1-2</td></tr></table></html>")
    text = t.tmp / "text.xls"
    text.write_text("A\tB\n007\t1-2\n")

    for path in (page, text):
        fails(t, path, NOT_A_WORKBOOK)
        t.same(tuple(t.run("CopyOfSheet", str(path), "")), (NOT_A_WORKBOOK, None), f"copy of {path.name}")


def kept_unfinished(t):
    """Another program (a virus scanner, a sync client) holds the new file, so it cannot be renamed or deleted."""
    path = make(t, "a.xlsx", [["A"], ["x"]])
    held = []
    is_done = threading.Event()

    def hold():
        while not held and not is_done.is_set():
            for file in t.tmp.glob("rad*.xlsx"):
                try:
                    held.append(file.open("rb"))

                except OSError:
                    pass

    holder = threading.Thread(target=hold)
    holder.start()

    try:
        got = run_file(t, path, ("", 1, (RENAME,)), t.tmp / "out.xlsx")
        left = [file.name for file in t.tmp.glob("rad*.xlsx")]

    finally:
        is_done.set()
        holder.join()

        for file in held:
            file.close()

    t.same((got[1], len(left)), ("Failed", 1), f"result {got}")
    t.same([name for name in left if name not in got[5]], [], f"named in {got[5]!r}")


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

    def hide_formula(sheet):
        sheet.Range("B3").Formula = "=1+1"
        sheet.Range("B3").FormulaHidden = True
        lock(sheet)

    path = make(t, "hidden.xlsx", rows, hide_formula)

    t.same(run(t, path), ok(path, 2, 2), "hidden formula")
    t.same(saved(t, "A1:B3"), [["New", "B"], *rows[1:]], "hidden formula")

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
    """Excel has no calculation mode while no workbook is open, and takes one from the next that opens."""
    path = make(t, "a.xlsx", [["A"], ["x"]])
    t.ws.Parent.Close(False)

    def new_mode(label):
        book = t.app.Workbooks.Add()
        t.same(t.app.Calculation, AUTOMATIC, f"mode of a new workbook {label}")
        book.Close(False)

    fails(t, path, "The file has no sheet", sheet="none")
    new_mode("after a failure")

    t.same(run(t, path), ok(path, 1, 1), "result")
    new_mode("after a success")

    with zipfile.ZipFile(t.tmp / "out.xlsx") as output:
        t.same(re.findall(rb'calcMode="[^"]*"', output.read("xl/workbook.xml")), [], "mode in the output")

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
    for name, file_format in (("a.xls", 56), ("old.xls", 39), ("a.xlsb", 50)):
        path = make(t, name, [["A", "B"], ["007", None]],
                    lambda sheet: setattr(sheet.Range("B2"), "Formula", "=3/2"), file_format)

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
    "run/clipboard": clipboard,
    "run/text kinds": text_kinds,
    "run/long texts": long_texts,
    "run/dates in place": dates_in_place,
    "run/us formats": us_formats,
    "run/formulas": formulas,
    "run/stored values": stored_values,
    "run/blank in array": blank_in_array,
    "run/protected array": protected_array,
    "run/protected missing": protected_missing,
    "run/not calculated": not_calculated,
    "run/blank results vba": blank_results_vba,
    "run/not calculated vba": not_calculated_vba,
    "run/new error": new_error,
    "run/user pending": user_pending,
    "run/not a workbook": not_a_workbook,
    "run/kept unfinished": kept_unfinished,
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
