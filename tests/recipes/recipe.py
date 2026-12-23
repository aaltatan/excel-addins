import hashlib

VERSION_PAIRS = [["Format version", "1"], ["Sheet", ""], ["Header row", "1"]]
TITLES = ["Tool", "Column", "New column"] + [f"Option {number}" for number in range(1, 6)]


def step(tool, column="", new="", *options):
    return (tool, column, new, *options, *[""] * (5 - len(options)))


def check(t, headers, *steps):
    return t.run("CheckRecipe", steps, (tuple(headers),))


def load(t, path):
    return t.run("LoadRecipe", str(path))


def save(t, path, *steps, sheet="", header_row=1):
    return t.run("SaveRecipe", str(path), sheet, header_row, steps)


def workbook(t, path, sheets, file_format=51, **options):
    """A workbook made by hand: {sheet name: rows of text}."""
    book = t.app.Workbooks.Add()

    while book.Worksheets.Count < len(sheets):
        book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))

    for number, (name, rows) in enumerate(sheets.items(), 1):
        sheet = book.Worksheets(number)
        sheet.Name = name
        cells = sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(rows), len(rows[0])))
        cells.NumberFormat = "@"
        cells.Value = rows

    book.SaveAs(str(path), FileFormat=file_format, **options)
    book.Close(False)


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def round_trip(t):
    path = t.tmp / "وصفة.xlsx"
    steps = (
        step("Regex replace", "Code", "", r"^=\d+", "007", "i"),
        step("Find and replace", "Name", "", "one\ntwo", "=1+1"),
        step("Remove characters", "Name", "", "digits", "'x "),
        step("Rename column", "Name", "TRUE"),
    )

    t.same(save(t, path, *steps, sheet="2024", header_row=3), "", "save")
    t.same(load(t, path), ("", "2024", 3, steps), "load")


def no_overwrite(t):
    path = t.tmp / "a.xlsx"
    path.write_bytes(b"mine")

    t.same(save(t, path, step("Delete blank rows")), "The file already exists: nothing was saved.", "message")
    t.same(path.read_bytes(), b"mine", "file")
    t.same(save(t, t.tmp / "a", step("Delete blank rows")), "A recipe file name must end in .xlsx.", "no extension")
    t.same(sorted(file.name for file in t.tmp.iterdir()), ["a.xlsx"], "nothing else written")


def newer_version(t):
    path = t.tmp / "a.xlsx"
    workbook(t, path, {"Recipe": [["Format version", "2"]], "Steps": [TITLES]})

    t.same(load(t, path)[0], "This recipe was made by a newer version.", "message")


def not_a_recipe(t):
    workbook(t, t.tmp / "plain.xlsx", {"Sheet1": [["a"]]})
    workbook(t, t.tmp / "columns.xlsx", {"Recipe": VERSION_PAIRS, "Steps": [["Column", "Tool"]]})
    (t.tmp / "text.xlsx").write_text("not a workbook")

    for name in ("plain.xlsx", "columns.xlsx"):
        t.same(load(t, t.tmp / name), ("This file is not a recipe.", "", 0, None), name)

    for name in ("text.xlsx", "missing.xlsx"):
        t.same(load(t, t.tmp / name)[0] != "", True, name)

    workbook(t, t.tmp / "row.xlsx", {"Recipe": VERSION_PAIRS[:2] + [["Header row", "1.5"]], "Steps": [TITLES]})
    workbook(t, t.tmp / "none.xlsx", {"Recipe": VERSION_PAIRS, "Steps": [TITLES]})

    t.same(load(t, t.tmp / "row.xlsx")[0], "The header row of this recipe is not a row number.", "header row")
    t.same(load(t, t.tmp / "none.xlsx")[0], "This recipe has no steps.", "no steps")


def by_hand(t):
    path = t.tmp / "a.xlsx"
    rows = [
        TITLES,
        list(step(" clean TEXT ", " Name ", "", "TRIM,spaces", "Upper")),
        [""] * 8,
        list(step("date PARTS", "Day", "Part", "qmy")),
        list(step("hijri / gregorian", "Day", "", "To Hijri")),
    ]
    workbook(t, path, {"Recipe": VERSION_PAIRS, "Steps": rows})
    before = digest(path)

    expected = (
        step("Clean text", "Name", "", "trim, spaces", "upper"),
        step("Date parts", "Day", "Part", "YMQ"),
        step("Hijri / Gregorian", "Day", "", "to hijri"),
    )

    t.same(load(t, path), ("", "", 1, expected), "load")
    t.same(digest(path), before, "file unchanged")


def safe_open(t):
    marker = t.tmp / "ran.txt"
    macro = t.tmp / "macro.xlsm"
    book = t.app.Workbooks.Add()
    code = book.VBProject.VBComponents(book.CodeName or "ThisWorkbook").CodeModule
    code.AddFromString(
        f'Private Sub Workbook_Open()\r\n    Open "{marker}" For Output As #1\r\n    Close #1\r\nEnd Sub\r\n'
    )
    book.SaveAs(str(macro), FileFormat=52)
    book.Close(False)
    workbook(t, t.tmp / "locked.xlsx", {"Sheet1": [["a"]]}, Password="secret")

    def settings():
        return (t.app.AutomationSecurity, t.app.EnableEvents, t.app.DisplayAlerts, t.app.ScreenUpdating)

    t.app.AutomationSecurity = 1
    t.app.EnableEvents = True
    before = settings()

    try:
        t.same(load(t, macro)[0], "This file is not a recipe.", "macro file")
        t.same(marker.exists(), False, "macro ran")
        t.same(settings(), before, "settings after success")
        t.same(load(t, t.tmp / "locked.xlsx")[0].startswith("The file could not be opened"), True, "password")
        t.same(settings(), before, "settings after failure")

    finally:
        t.app.EnableEvents = False


def already_open(t):
    path = t.tmp / "a.xlsx"
    workbook(t, path, {"Sheet1": [["a"]]})
    book = t.app.Workbooks.Open(str(path))
    book.Worksheets(1).Range("A1").Value = "changed"

    t.same(load(t, path)[0], "A workbook named a.xlsx is already open in Excel. Close it first.", "message")
    t.same(book.Worksheets(1).Range("A1").Value, "changed", "still open and changed")


def unknown_tool(t):
    t.same(check(t, ["a"], step("Run macro", "a")), 'Step 1: unknown tool "Run macro".', "message")


def missing_column(t):
    got = check(t, ["a"], step("Delete column", "Price"))

    t.same(got, 'Step 1: column "Price" was not found.', "missing")
    t.same(check(t, ["a"], step("Delete column")), "Step 1: Delete column needs a column.", "none given")


def duplicate_header(t):
    got = check(t, ["Price", " price "], step("Delete column", "Price"))

    t.same(got, 'Step 1: column "Price" appears more than once.', "duplicate")
    t.same(check(t, ["x", "x", "a"], step("Delete column", "a")), "", "unused duplicate")


def renamed(t):
    rename = step("Rename column", "A", "B")

    t.same(check(t, ["A"], rename, step("Fill blanks down", "b")), "", "new name")
    t.same(check(t, ["A"], rename, step("Fill blanks down", "A")), 'Step 2: column "A" was not found.', "old name")
    t.same(check(t, ["A"], step("Rename column", "A", "a")), "", "case only")


def deleted(t):
    got = check(t, ["a", "b"], step("Delete column", "a"), step("Fill blanks down", "a"))

    t.same(got, 'Step 2: column "a" was not found.', "message")


def added(t):
    headers = ["Day", "Text"]

    steps = (
        step("Date parts", "Day", "Part", "YM"),
        step("Fill blanks down", "Part Y"),
        step("Fill blanks down", "part m"),
        step("Regex replace", "Text", "Clean", "a"),
        step("Read text as dates", "Clean", "Date", "dmy"),
        step("Hijri / Gregorian", "Date", "", "to hijri"),
        step("Fill blanks down", "Date"),
        step("Delete blank rows"),
    )

    t.same(check(t, headers, *steps), "", "headers follow the steps")

    got = check(t, headers, step("Regex replace", "Text", "", "a"), step("Fill blanks down", "Text"))
    t.same(got, "", "in place keeps the header")


def new_name_taken(t):
    def taken(step_number, name):
        return f'Step {step_number}: a column named "{name}" already exists.'

    t.same(check(t, ["a", "b"], step("Regex replace", "a", "B", "x")), taken(1, "B"), "regex")
    t.same(check(t, ["a", "b"], step("Rename column", "a", "b")), taken(1, "b"), "rename")
    t.same(check(t, ["a", "P M"], step("Date parts", "a", "P", "YM")), taken(1, "P M"), "date parts")


def options(t):
    def bad(*one_step):
        got = check(t, ["a"], step(*one_step))
        t.same(got.startswith("Step 1: "), True, f"{one_step} gave {got!r}")

    bad("Clean text", "a", "", "spaces, shout")
    bad("Clean text", "a", "", "spaces", "loud")
    bad("Clean text", "a", "new", "spaces")
    bad("Remove characters", "a", "", "vowels")
    bad("Find and replace", "a", "", "\n")
    bad("Regex replace", "a", "", "(")
    bad("Regex replace", "a")
    bad("Regex replace", "a", "", "x", "", "g")
    bad("Read text as dates", "a", "", "ymd")
    bad("Date parts", "a", "p", "YX")
    bad("Date parts", "a", "p")
    bad("Date parts", "a", "", "Y")
    bad("Hijri / Gregorian", "a")
    bad("Fill blanks down", "a", "", "x")
    bad("Delete blank rows", "a")
    bad("Delete column", "a", "", "", "", "", "x")
    bad("Rename column", "a")

    # "|" separates the known words inside the module, so a value holding it must not pass as two of them
    for tool, texts, message in (
        ("Clean text", ["digits|numbers"], 'unknown option "digits|numbers".'),
        ("Clean text", ["spaces", "keep|upper"], "Option 2 must be keep, upper, lower or title."),
        ("Remove characters", ["digits|letters"], 'unknown option "digits|letters".'),
    ):
        t.same(check(t, ["a"], step(tool, "a", "", *texts)), "Step 1: " + message, f"{tool} {texts}")

    t.same(check(t, ["a"], step("Clean text", "a", "", "spaces, trim, digits, numbers, zeros, hidden")), "", "clean")
    t.same(check(t, ["a"], step("Remove characters", "a", "", "harakat, symbols", "-")), "", "remove")


CASES = {
    "file/round trip": round_trip,
    "file/no overwrite": no_overwrite,
    "file/version": newer_version,
    "file/not a recipe": not_a_recipe,
    "file/by hand": by_hand,
    "file/safe open": safe_open,
    "file/already open": already_open,
    "check/unknown tool": unknown_tool,
    "check/missing column": missing_column,
    "check/duplicate header": duplicate_header,
    "check/renamed": renamed,
    "check/deleted": deleted,
    "check/added": added,
    "check/new name taken": new_name_taken,
    "check/options": options,
}
