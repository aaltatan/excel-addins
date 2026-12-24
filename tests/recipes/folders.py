import hashlib
import re
import subprocess
import threading
import time
import zipfile

import win32con
import win32gui

MANUAL, AUTOMATIC = -4135, -4105
DISABLED = 0
TITLES = ["File", "Status", "Rows before", "Rows after", "Failed step", "Message", "Lost values"]
STEP = ("Rename column", "A", "New", "", "", "", "", "")
DATES = ("Read text as dates", "A", "", "dmy", "", "", "", "")
NOT_FOUND = 'Step 1: column "A" was not found.'


def make(t, name, rows=(("A",), ("x",)), file_format=None):
    path = t.tmp / name
    path.parent.mkdir(exist_ok=True)
    book = t.app.Workbooks.Add()
    sheet = book.Worksheets(1)
    sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(rows), len(rows[0]))).Value = [
        [item if item.startswith("=") else "'" + item for item in row] for row in rows
    ]
    book.SaveAs(str(path), FileFormat=file_format or {".xls": 56, ".xlsm": 52, ".xlsb": 50}.get(path.suffix.lower(), 51))
    book.Close(False)

    return path


def recipe(t, *steps):
    folder = t.tmp / "recipes"
    folder.mkdir(exist_ok=True)
    path = folder / f"r{len(list(folder.iterdir()))}.xlsx"
    t.same(t.run("SaveRecipe", str(path), "", 1, steps or (STEP,)), "", "recipe saved")

    return path


def outputs(folder):
    return [item for item in folder.iterdir() if item.is_dir() and item.name.startswith("Recipe output ")]


def digests(paths):
    return [hashlib.sha256(path.read_bytes()).hexdigest() if path.exists() else None for path in paths]


def log_of(t, folder):
    """The rows of Log.xlsx under its titles."""
    book = t.app.Workbooks.Open(str(folder / "Log.xlsx"), 0, True)

    try:
        rows = [list(row) for row in book.Worksheets(1).UsedRange.Value2]

    finally:
        book.Close(False)

    t.same(rows[0], TITLES, "log titles")

    return rows[1:]


def run(t, paths, recipe_path=None):
    """RunFiles, with what holds for every run that made a folder. (message, folder, counts, log rows)"""
    recipe_path = recipe_path or recipe(t)
    before = digests(paths)
    books = [book.Name for book in t.app.Workbooks]

    message, folder, *counts = t.run("RunFiles", [str(path) for path in paths], str(recipe_path))
    folder = paths[0].parent / folder
    rows = log_of(t, folder)

    t.same(digests(paths), before, "inputs")
    t.same([book.Name for book in t.app.Workbooks], books, "open workbooks")
    t.same(t.app.StatusBar in (False, "FALSE"), True, "status bar")
    t.same([row[0] for row in rows], [path.name for path in paths], "files in the log")
    t.same(counts, [sum(row[1] == status for row in rows) for status in ("OK", "Check", "Failed")], "counts")
    t.same(len(list(folder.iterdir())), 1 + counts[0] + counts[1], "files in the output folder")

    return message, folder, counts, rows


def when(condition, action):
    """action(), in a thread, as soon as condition() holds."""

    def wait():
        deadline = time.time() + 30

        while time.time() < deadline:
            if condition():
                action()

                return

            time.sleep(0.01)

    thread = threading.Thread(target=wait, daemon=True)
    thread.start()

    return thread


def names(folder):
    return sorted(item.name for item in folder.iterdir())


def refused(t, paths, recipe_path, start):
    """A run that ends before the first file."""
    before = {item.name for item in t.tmp.iterdir()}
    got = t.run("RunFiles", paths, str(recipe_path))

    t.same(got[0].startswith(start), True, f"message {got[0]!r}")
    t.same(tuple(got[1:]), ("", 0, 0, 0), "result")
    t.same({item.name for item in t.tmp.iterdir()}, before, "nothing made")


def mixed(t):
    paths = [make(t, "good.xlsx"), make(t, "bad.xlsx", (("B",), ("x",))), t.tmp / "gone.xlsx",
             make(t, "last.xlsx", (("A",), ("x",), ("y",)))]
    message, folder, counts, rows = run(t, paths)

    t.same(message, "", "message")
    t.same(counts, [2, 0, 2], "counts")
    t.same(bool(re.fullmatch(r"Recipe output \d{4}-\d\d-\d\d \d{6}", folder.name)), True, folder.name)
    t.same(names(folder), ["Log.xlsx", "good.xlsx", "last.xlsx"], "outputs")
    t.same(rows, [
        ["good.xlsx", "OK", 1, 1, None, None, 0],
        ["bad.xlsx", "Failed", 1, 0, 1, NOT_FOUND, 0],
        ["gone.xlsx", "Failed", 0, 0, None, "The file was not found.", 0],
        ["last.xlsx", "OK", 2, 2, None, None, 0],
    ], "log")


def log_columns(t):
    path = make(t, "a.xlsx", (("A",), ("abc",), ("1/2/2026",)))
    message, folder, counts, rows = run(t, [path], recipe(t, DATES))

    t.same((message, counts), ("", [0, 1, 0]), "result")
    t.same(rows, [["a.xlsx", "Check", 2, 2, None, None, 1]], "log")


def files_in(t):
    folder = t.tmp / "in"
    folder.mkdir()
    arabic = "\u0645\u0644\u0641.xlsx"

    for name in ("b.XLSX", "a.xlsm", "C.xls", "d.xlsb", "~$a.xlsx", "note.txt", "e.csv", "f.xlsx.bak", arabic):
        (folder / name).write_bytes(b"")

    for name in ("sub.xlsx", "Recipe output 2026-12-23 101010"):
        (folder / name).mkdir()
        (folder / name / "z.xlsx").write_bytes(b"")

    t.same(t.run("FilesIn", str(folder)),
           tuple(str(folder / name) for name in ("a.xlsm", "b.XLSX", "C.xls", "d.xlsb", arabic)), "files")
    t.same(t.run("FilesIn", str(folder / "Recipe output 2026-12-23 101010")),
           (str(folder / "Recipe output 2026-12-23 101010" / "z.xlsx"),), "one file")
    t.same(t.run("FilesIn", str(t.tmp / "none")), None, "missing folder")

    (t.tmp / "empty").mkdir()
    t.same(t.run("FilesIn", str(t.tmp / "empty")), None, "empty folder")


def same_name(t):
    paths = [make(t, "a.xls"), make(t, "a.xlsx"), make(t, "a (2).xlsx"), make(t, "Log.xlsx"),
             make(t, "other/A.XLSX")]
    message, folder, counts, rows = run(t, paths)

    t.same((message, counts), ("", [5, 0, 0]), "result")
    t.same(names(folder), ["A (4).xlsx", "Log (2).xlsx", "Log.xlsx", "a (2).xlsx", "a (3).xlsx", "a.xlsx"], "outputs")
    t.same([row[5] for row in rows], ["Saved as a.xlsx.", "Saved as a (3).xlsx.", None, "Saved as Log (2).xlsx.",
                                      "Saved as A (4).xlsx."], "messages")


def open_file(t):
    path = make(t, "a.xlsx")
    book = t.app.Workbooks.Open(str(path))
    book.Worksheets(1).Range("A2").Value = "changed"

    message, folder, counts, rows = run(t, [path, make(t, "b.xlsx")])

    t.same((message, counts), ("", [1, 0, 1]), "result")
    t.same(rows[0][5], "A workbook named a.xlsx is already open in Excel. Close it first.", "message")
    t.same((book.Worksheets(1).Range("A2").Value, book.Saved), ("changed", False), "still open and changed")


def twice(t):
    """The second run while the log of the first is open."""
    paths = [make(t, "a.xlsx"), make(t, "b.xlsx")]
    folder = run(t, paths)[1]
    first = [folder / name for name in ("a.xlsx", "b.xlsx", "Log.xlsx")]
    before = digests(first)
    t.app.Workbooks.Open(str(first[-1]), 0, True)

    message, second, *counts = t.run("RunFiles", [str(path) for path in paths], str(recipe(t)))

    t.same((message, counts), ("", [2, 0, 0]), "second run")
    t.same(sorted(str(item) for item in outputs(t.tmp)), sorted([str(folder), second]), "folders")
    t.same(names(t.tmp / second), ["Log.xlsx", "a.xlsx", "b.xlsx"], "second output")
    t.same(digests(first), before, "first output")


def folder_taken(t):
    """A folder and a file already have the names of the next seconds."""
    path = make(t, "a.xlsx")
    recipe_path = recipe(t)
    now = time.time()

    for second in range(30):
        name = time.strftime("Recipe output %Y-%m-%d %H%M%S", time.localtime(now + second))
        (t.tmp / name).mkdir()
        (t.tmp / f"{name} (2)").write_bytes(b"")

    folder = run(t, [path], recipe_path)[1]
    t.same(folder.name[-4:], " (3)", "folder")


def arabic(t):
    name = "\u062a\u0642\u0631\u064a\u0631 \u0634\u0647\u0631\u064a"
    path = make(t, f"\u0645\u062c\u0644\u062f/{name}.xlsx")
    listed = t.run("FilesIn", str(path.parent))
    message, folder, counts, rows = run(t, [path])

    t.same(listed, (str(path),), "listed")
    t.same((message, counts), ("", [1, 0, 0]), "result")
    t.same(names(folder), ["Log.xlsx", f"{name}.xlsx"], "outputs")


def odd_names(t):
    """Names that Excel would read as a formula, a number or a prefix."""
    paths = [make(t, name) for name in ("=1.xlsx", "007.xlsx", "'q.xlsx", "1-2.xlsx", "a#b %20;c.xlsx")]
    message, folder, counts, rows = run(t, paths)

    t.same((message, counts), ("", [5, 0, 0]), "result")
    t.same(names(folder), sorted(["Log.xlsx", *(path.name for path in paths)]), "outputs")

    book = t.app.Workbooks.Open(str(folder / "Log.xlsx"))
    sheet = book.Worksheets(1)
    t.same([sheet.Range(f"{column}2").NumberFormat for column in "ABCF"], ["@", "@", "General", "@"], "formats")
    book.Close(False)


def bad_recipe(t):
    path = make(t, "a.xlsx")
    refused(t, [str(path)], path, "This file is not a recipe.")
    refused(t, [str(path)], t.tmp / "none.xlsx", "The file was not found.")
    refused(t, [str(path)], recipe(t, STEP, ("Run macro", "A", "", "", "", "", "", "")),
            'Step 2: unknown tool "Run macro".')
    refused(t, [str(path)], recipe(t, STEP, STEP, ("Read text as dates", "B", "", "ymd", "", "", "", "")),
            "Step 3: Option 1 must be dmy or mdy.")


def no_files(t):
    refused(t, None, recipe(t), "There are no files to run.")


def no_folder(t):
    refused(t, [str(t.tmp / "none" / "a.xlsx")], recipe(t), "The output folder could not be made: ")


def no_delete(t):
    """Excel's SaveAs never returns in a folder that forbids deleting."""
    path = make(t, "in/a.xlsx")
    recipe_path = recipe(t)

    # S-1-1-0 is Everyone; DE and DC are delete and delete child
    subprocess.run(["icacls", str(path.parent), "/deny", "*S-1-1-0:(OI)(CI)(DE,DC)"], check=True, capture_output=True)

    try:
        got = t.run("RunFiles", [str(path)], str(recipe_path))
        left = outputs(path.parent)

    finally:
        subprocess.run(["icacls", str(path.parent), "/remove:d", "*S-1-1-0"], check=True, capture_output=True)

    t.same(tuple(got[1:]), ("", 0, 0, 0), "result")
    t.same(got[0].startswith("Files cannot be created and deleted in the output folder: "), True, got[0])
    t.same([str(folder) in got[0] for folder in left], [True], "the folder left is named")


def log_fails(t):
    """Something else takes the name Log.xlsx during the run."""
    paths = [make(t, name) for name in ("a.xlsx", "b.xlsx", "c.xlsx")]
    recipe_path = recipe(t)

    thread = when(lambda: outputs(t.tmp), lambda: (outputs(t.tmp)[0] / "Log.xlsx").write_bytes(b"mine"))
    message, folder, *counts = t.run("RunFiles", [str(path) for path in paths], str(recipe_path))
    thread.join(5)

    t.same(counts, [3, 0, 0], "counts")
    t.same(".." in message, False, f"message {message!r}")
    t.same(message.startswith("The log could not be saved: ") and folder in message, True, f"message {message!r}")
    t.same(names(outputs(t.tmp)[0]), ["Log.xlsx", "a.xlsx", "b.xlsx", "c.xlsx"], "files")
    t.same((outputs(t.tmp)[0] / "Log.xlsx").read_bytes(), b"mine", "the other file")


def press_escape(hwnd):
    # posted to this Excel alone: a real key would go to whatever window the user has in front
    win32gui.PostMessage(hwnd, win32con.WM_KEYDOWN, win32con.VK_ESCAPE, 0x00010001)
    win32gui.PostMessage(hwnd, win32con.WM_KEYUP, win32con.VK_ESCAPE, 0xC0010001)


def escape(t):
    paths = [make(t, f"{number}.xlsx") for number in range(10)]
    recipe_path = recipe(t)
    hwnd = t.app.Hwnd

    # during the second file or a later one
    thread = when(lambda: any((folder / "0.xlsx").exists() for folder in outputs(t.tmp)), lambda: press_escape(hwnd))
    message, folder, counts, rows = run(t, paths, recipe_path)
    thread.join(5)

    done = counts[0]
    t.same(1 <= done < 10, True, f"stopped after {done}")
    t.same(message, f"Stopped with Esc: {10 - done} of 10 files were not run.", "message")
    t.same([row[1] for row in rows], ["OK"] * done + ["Not run"] * (10 - done), "status")
    t.same(rows[-1], ["9.xlsx", "Not run", None, None, None, None, None], "last row")

    # one pressed before the run is not for it
    press_escape(hwnd)
    t.same(run(t, paths[:2], recipe_path)[2], [2, 0, 0], "next run")


def settings_back(t):
    path = make(t, "a.xlsx")
    recipe_path = recipe(t)
    empty = recipe(t, ("Run macro", "", "", "", "", "", "", ""))

    def settings():
        return (t.app.AutomationSecurity, t.app.DisplayAlerts, t.app.EnableEvents, t.app.ScreenUpdating,
                t.app.Calculation, t.app.CalculationInterruptKey, t.app.EnableCancelKey, t.app.StatusBar)

    user_book = t.app.Workbooks.Add()
    user_book.Worksheets(1).Range("A1").Formula = "=RAND()"

    try:
        for alerts, calculation, text in ((True, MANUAL, "mine"), (False, AUTOMATIC, "other")):
            t.app.AutomationSecurity = 1
            t.app.EnableEvents = True
            t.app.DisplayAlerts = alerts
            t.app.Calculation = calculation
            t.app.StatusBar = text
            user_book.Saved = True
            before = settings()

            for recipe_file, count in ((recipe_path, 1), (empty, 0)):
                t.same(t.run("RunFiles", [str(path)], str(recipe_file))[2], count, "ok count")
                t.same(settings(), before, f"settings after {count}")
                t.same(user_book.Saved, True, "user's workbook")

    finally:
        t.app.DisplayAlerts = False
        t.app.EnableEvents = False
        t.app.Calculation = AUTOMATIC
        t.app.StatusBar = False


def nothing_open(t):
    """The recipe is the first workbook Excel opens, and would hand it its Manual mode."""
    path = make(t, "a.xlsx")
    recipes = [recipe(t), recipe(t, ("Run macro", "", "", "", "", "", "", ""))]

    for recipe_path in recipes:
        book = t.app.Workbooks.Open(str(recipe_path))
        t.app.Calculation = MANUAL
        book.Save()
        book.Close(False)

        with zipfile.ZipFile(recipe_path) as saved:
            t.same(b'calcMode="manual"' in saved.read("xl/workbook.xml"), True, "recipe in Manual mode")

    t.app.Calculation = AUTOMATIC
    t.ws.Parent.Close(False)

    # the refused one first: a file that is run sets the mode by itself
    for recipe_path, count in ((recipes[1], 0), (recipes[0], 1)):
        got = t.run("RunFiles", [str(path)], str(recipe_path))
        t.same(got[2], count, f"ok count {got[0]}")
        t.same(t.app.Workbooks.Count, 0, "open workbooks")

        book = t.app.Workbooks.Add()
        t.same(t.app.Calculation, AUTOMATIC, "mode of a new workbook")
        book.Close(False)

    with zipfile.ZipFile(outputs(t.tmp)[0] / "Log.xlsx") as log:
        t.same(re.findall(rb'calcMode="[^"]*"', log.read("xl/workbook.xml")), [], "mode in the log")


def status_bar(t):
    """Seen by a formula of the user's: a file from another program has the open workbooks calculated."""
    paths = []

    for name in ("a.xlsx", "b.xlsx"):
        made = make(t, f"made/{name}", (("A", "B"), ("x", "=1+1")))
        paths.append(t.tmp / name)

        with zipfile.ZipFile(made) as source, zipfile.ZipFile(paths[-1], "w") as target:
            for part in source.namelist():
                data = re.sub(rb"<calcPr[^>]*/>", b'<calcPr calcId="124519"/>', source.read(part))
                target.writestr(part, data)

    recipe_path = recipe(t)
    spy = t.app.Workbooks.Add()
    spy.VBProject.VBComponents.Add(1).CodeModule.AddFromString(
        "Public seen As String\r\n"
        "Function Look()\r\n"
        "    Application.Volatile\r\n"
        '    seen = seen & Application.StatusBar & "/" & Application.EnableCancelKey & "|"\r\n'
        "End Function\r\n"
        "Function Told()\r\n    Told = seen\r\nEnd Function\r\n"
    )
    spy.Worksheets(1).Range("A1").Formula = "=Look()"
    t.app.StatusBar = False

    run(t, paths, recipe_path)
    seen = t.app.Run(f"'{spy.Name}'!Told").split("|")

    for number in (1, 2):
        t.same(f"Recipe: file {number} of 2. Esc stops after this file./{DISABLED}" in seen, True, f"{number} in {seen}")


CASES = {
    "folder/mixed": mixed,
    "folder/list": files_in,
    "folder/same name": same_name,
    "folder/open file": open_file,
    "folder/twice": twice,
    "folder/taken": folder_taken,
    "folder/arabic": arabic,
    "folder/odd names": odd_names,
    "folder/bad recipe": bad_recipe,
    "folder/no files": no_files,
    "folder/no folder": no_folder,
    "folder/no delete": no_delete,
    "folder/log columns": log_columns,
    "folder/log fails": log_fails,
    "folder/escape": escape,
    "folder/settings back": settings_back,
    "folder/nothing open": nothing_open,
    "folder/status bar": status_bar,
}
