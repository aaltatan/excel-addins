"""Run the cases of tests/<name>/*.py against its add-in: check.py <name> [prefix ...]"""

import os
import runpy
import signal
import sys
import tempfile
import threading
import traceback
from pathlib import Path

import win32process

from build import ADDINS, ROOT, excel

# add-ins without a src folder: the copy in build/ when there is one, else the published file
PUBLISHED = {"advanced-copy": "Advanced Copy", "date-picker": "Date Picker"}

# A VBA dialog never returns, so Excel is ended when one case takes this long.
TIMEOUT = 180


class Case:
    def __init__(self, app, addin_name, sheet, tmp):
        self.app = app
        self.addin_name = addin_name
        self.ws = sheet
        self.tmp = tmp
        self.wrong = []

    def run(self, procedure, *args):
        return self.app.Run(f"'{self.addin_name}'!{procedure}", *args)

    def put(self, address, rows):
        first = self.ws.Range(address)

        # late-bound pywin32 reads Resize(r, c) as one cell, so the far corner is named
        self.ws.Range(first, first.Cells(len(rows), len(rows[0]))).Value = rows

    def same(self, got, expected, label):
        if got != expected:
            self.wrong.append(f"{label}: expected {expected!r}, got {got!r}")


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)

    name, prefixes = sys.argv[1], tuple(sys.argv[2:])
    title = PUBLISHED.get(name) or ADDINS[name]["title"]
    path = ROOT / "build" / f"{title}.xlam"

    if name in PUBLISHED and not path.exists():
        path = ROOT / "addins" / path.name

    if not path.exists():
        sys.exit(f"{path.relative_to(ROOT).as_posix()} does not exist: run tools/build.py {name} first")

    cases = {}

    for file in sorted((ROOT / "tests" / name).glob("*.py")):
        cases.update(runpy.run_path(str(file))["CASES"])

    if prefixes:
        cases = {key: case for key, case in cases.items() if key.startswith(prefixes)}

    if not cases:
        sys.exit("No cases to run")

    wrong = 0

    with excel() as app:
        addin = app.Workbooks.Open(str(path), ReadOnly=True)
        pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]

        for key, function in cases.items():
            timed_out = threading.Event()

            def end_excel():
                timed_out.set()
                os.kill(pid, signal.SIGTERM)

            watchdog = threading.Timer(TIMEOUT, end_excel)
            watchdog.start()

            try:
                with tempfile.TemporaryDirectory() as tmp:
                    book = app.Workbooks.Add()
                    case = Case(app, addin.Name, book.Worksheets(1), Path(tmp))

                    try:
                        function(case)

                    finally:
                        # closes what the case opened too, so the temporary folder can go
                        for other in list(app.Workbooks):
                            if other.Name != addin.Name:
                                other.Close(False)

                problems = case.wrong

            except Exception:
                problems = [traceback.format_exc().strip()]

            finally:
                watchdog.cancel()

            if timed_out.is_set():
                problems = [f"no answer in {TIMEOUT} s (a VBA dialog?): Excel ended, the rest not run"]

            for problem in problems:
                print(f"{key}: {problem}")

            wrong += bool(problems)

            if timed_out.is_set():
                break

    print(f"WRONG: {wrong}")
    sys.exit(1 if wrong else 0)


if __name__ == "__main__":
    main()
