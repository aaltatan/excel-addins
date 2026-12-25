import hashlib
import os
import re
import signal
import subprocess
import threading
import time
import zipfile

import pywintypes
import win32com.client
import win32con
import win32file
import win32process

from build import ROOT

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
    t.same(t.run("FilesIn", str(t.tmp / "none")), "The folder could not be read: Path not found.", "missing folder")
    refused(t, t.run("FilesIn", str(t.tmp / "none")), recipe(t), "The folder could not be read: Path not found.")

    (t.tmp / "empty").mkdir()
    t.same(t.run("FilesIn", str(t.tmp / "empty")), None, "empty folder")

    # RD: list folder
    subprocess.run(["icacls", str(folder), "/deny", "*S-1-1-0:(RD)"], check=True, capture_output=True)

    try:
        got = t.run("FilesIn", str(folder))

    finally:
        subprocess.run(["icacls", str(folder), "/remove:d", "*S-1-1-0"], check=True, capture_output=True)

    t.same(got, "The folder could not be read: Permission denied.", "closed folder")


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


def log_locked(t, until):
    """A run of six files with the log locked from the first result on, until(folder) holds."""
    paths = [make(t, f"{number}.xlsx") for number in range(6)]
    recipe_path = recipe(t)
    release = threading.Event()
    locked = []

    def lock():
        folder = outputs(t.tmp)[0]
        handle = None

        while not handle:
            try:
                handle = win32file.CreateFile(str(folder / "Log.xlsx"), win32con.GENERIC_READ, 0, None,
                                              win32con.OPEN_EXISTING, 0, None)

            except pywintypes.error:
                time.sleep(0.001)  # Excel is writing it

        locked.append(folder)

        while not release.is_set() and not until(folder):
            time.sleep(0.01)

        handle.Close()

    thread = when(lambda: any((folder / "0.xlsx").exists() for folder in outputs(t.tmp)), lock)
    got = t.run("RunFiles", [str(path) for path in paths], str(recipe_path))
    release.set()
    thread.join(5)
    t.same(len(locked), 1, "times locked")

    return got


def log_fails(t):
    message, folder, *counts = log_locked(t, lambda folder: False)

    t.same(counts, [6, 0, 0], "counts")
    t.same(".." in message, False, f"message {message!r}")
    t.same(message.startswith("The log could not be saved: ") and folder in message, True, f"message {message!r}")
    t.same(names(outputs(t.tmp)[0]), [*(f"{number}.xlsx" for number in range(6)), "Log.xlsx"], "files")


def log_locked_for_a_while(t):
    message, folder, *counts = log_locked(t, lambda folder: (folder / "2.xlsx").exists())

    t.same((message, counts), ("", [6, 0, 0]), "result")
    t.same([row[1] for row in log_of(t, t.tmp / folder)], ["OK"] * 6, "log")


def spy_on(t, body):
    """Runs body (VBA) whenever Excel calculates: with waiting_file that is while the file is opened."""
    book = t.app.Workbooks.Add()
    book.VBProject.VBComponents.Add(1).CodeModule.AddFromString(
        "Public seen As String\r\n"
        f"Function Look()\r\n    Application.Volatile\r\n    {body}\r\nEnd Function\r\n"
        "Function Told()\r\n    Told = seen\r\nEnd Function\r\n"
        "Function Go(addin, first, last, recipe)\r\n"
        """    Go = Application.Run("'" & addin & "'!RunFiles", """
        "Array(first, ThisWorkbook.Worksheets(1).Range(\"A1\"), last), recipe)\r\nEnd Function\r\n"
    )
    book.Worksheets(1).Range("A1").Formula = "=Look()"

    return book


def waiting_file(t, name):
    """As other programs write them: Excel has to calculate all open workbooks to read it."""
    made = make(t, f"made/{name}", (("A", "B"), ("x", "=1+1")))
    path = t.tmp / name

    with zipfile.ZipFile(made) as source, zipfile.ZipFile(path, "w") as target:
        for part in source.namelist():
            data = re.sub(rb"<calcPr[^>]*/>", b'<calcPr calcId="124519"/>', source.read(part))
            target.writestr(part, data)

    return path


def stop(t):
    """Asked for while the second file is opened: that file is finished."""
    paths = [make(t, "a.xlsx"), waiting_file(t, "b.xlsx"), make(t, "c.xlsx"), make(t, "d.xlsx")]
    recipe_path = recipe(t)
    spy_on(t, f"""If InStr(Application.StatusBar, "file 2 ") > 0 Then Application.Run "'{t.addin_name}'!StopRun\"""")

    message, folder, counts, rows = run(t, paths, recipe_path)

    t.same(message, "Stopped: 2 of 4 files were not run.", "message")
    t.same([row[1] for row in rows], ["OK", "OK", "Not run", "Not run"], "status")
    t.same(rows[-1], ["d.xlsx", "Not run", None, None, None, None, None], "last row")
    t.same(names(folder), ["Log.xlsx", "a.xlsx", "b.xlsx"], "outputs")


def old_stop(t):
    paths = [make(t, "a.xlsx"), make(t, "b.xlsx")]
    t.run("StopRun")
    message, folder, counts, rows = run(t, paths)

    t.same((message, counts), ("", [2, 0, 0]), "result")


def unexpected_error(t):
    """The second path is a cell that turns into an error during the first file."""
    paths = [waiting_file(t, "a.xlsx"), make(t, "b.xlsx"), make(t, "c.xlsx")]
    recipe_path = recipe(t)
    spy = spy_on(t, f'Look = IIf(InStr(Application.StatusBar, "file 1 ") > 0, CVErr(2042), "{paths[1]}")')

    message, folder, *counts = t.app.Run(f"'{spy.Name}'!Go", t.addin_name, str(paths[0]), str(paths[2]), str(recipe_path))
    rows = log_of(t, t.tmp / folder)

    t.same(counts, [1, 0, 0], "counts")
    t.same(message, "The run stopped (Type mismatch): 2 of 3 files were not run.", "message")
    t.same([row[:2] + [row[5]] for row in rows], [
        ["a.xlsx", "OK", None],
        ["b.xlsx", "Not run", "The run stopped (Type mismatch)"],
        ["c.xlsx", "Not run", None],
    ], "log")
    t.same(t.app.StatusBar in (False, "FALSE"), True, "status bar")


def killed(t):
    """An Excel of its own is ended while it runs, maybe while it saves the log."""
    paths = [make(t, f"{number}.xlsx") for number in range(10)]
    recipe_path = recipe(t)
    app = win32com.client.DispatchEx("Excel.Application")
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    app.EnableEvents = False
    addin = app.Workbooks.Open(str(ROOT / "build" / t.addin_name), ReadOnly=True)

    thread = when(lambda: any((folder / "2.xlsx").exists() for folder in outputs(t.tmp)),
                  lambda: os.kill(pid, signal.SIGTERM))

    try:
        app.Run(f"'{addin.Name}'!RunFiles", [str(path) for path in paths], str(recipe_path))
        t.same("finished", "killed", "run")

    except pywintypes.com_error:
        pass

    thread.join(5)
    folder = outputs(t.tmp)[0]

    # ended between the two steps that put the new log in place of the last
    if not (folder / "Log.xlsx").exists():
        next(folder.glob("*.tmp Log.xlsx")).rename(folder / "Log.xlsx")

    rows = log_of(t, folder)
    status = [row[1] for row in rows]
    done = status.count("OK")

    t.same([row[0] for row in rows], [path.name for path in paths], "files in the log")
    t.same(2 <= done < 10, True, f"{done} files logged as done")
    t.same(status, ["OK"] * done + ["Not run"] * (10 - done), "status")


def brackets(t):
    """Excel opens such a file, but cannot save one."""
    paths = [make(t, "plain.xlsx").rename(t.tmp / "a[1].xlsx"), make(t, "a(1).xlsx")]
    message, folder, counts, rows = run(t, paths)

    t.same((message, counts), ("", [2, 0, 0]), "result")
    t.same(names(folder), ["Log.xlsx", "a(1) (2).xlsx", "a(1).xlsx"], "outputs")
    t.same([row[5] for row in rows], ["Saved as a(1).xlsx.", "Saved as a(1) (2).xlsx."], "messages")


def deep_folder(t, length):
    """A folder in t.tmp whose path has this many characters."""
    path = t.tmp
    left = length - len(str(path))

    while left > 0:
        size = left if left <= 100 else 90
        path = path / ("d" * (size - 1))
        left -= size

    path.mkdir(parents=True)

    return path


def long_paths(t):
    """The output folder adds 32 characters; Excel takes 218."""
    folder = deep_folder(t, 157)
    paths = [make(t, folder / f"{'n' * 40}.xlsx"), make(t, folder / "a.xlsx")]
    message, output, counts, rows = run(t, paths)

    t.same((message, counts), ("", [1, 0, 1]), "result")
    t.same(rows[0][5], "The path of the output is too long for Excel: 235 characters, 218 at most. "
                       "Use a folder with a shorter path or a shorter file name.", "message")

    path = make(t, deep_folder(t, 180) / "a.xlsx")
    got = t.run("RunFiles", [str(path)], str(recipe(t)))
    t.same(tuple(got[1:]), ("", 0, 0, 0), "result without room for the log")
    t.same(got[0].startswith("The path of the output is too long for Excel: 221 "), True, got[0])
    t.same([item.name for item in path.parent.iterdir()], ["a.xlsx"], "no folder")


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
    """What a formula of the user's sees while the files are opened."""
    paths = [waiting_file(t, "a.xlsx"), waiting_file(t, "b.xlsx")]
    recipe_path = recipe(t)
    spy = spy_on(t, 'seen = seen & Application.StatusBar & "/" & Application.EnableCancelKey & "|"')
    t.app.StatusBar = False

    run(t, paths, recipe_path)
    seen = t.app.Run(f"'{spy.Name}'!Told").split("|")

    for number in (1, 2):
        t.same(f"Recipe: file {number} of 2/{DISABLED}" in seen, True, f"{number} in {seen}")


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
    "folder/log locked": log_locked_for_a_while,
    "folder/stop": stop,
    "folder/old stop": old_stop,
    "folder/unexpected error": unexpected_error,
    "folder/killed": killed,
    "folder/brackets": brackets,
    "folder/long paths": long_paths,
    "folder/settings back": settings_back,
    "folder/nothing open": nothing_open,
    "folder/status bar": status_bar,
}
