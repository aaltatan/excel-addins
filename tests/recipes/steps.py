NO_DATE = "Nothing in column 1 could be read as a date."
DONE = ("", 0, 0)


def step(tool, column="", new="", *options):
    return (tool, column, new, *options, *[""] * (5 - len(options)))


def fill(t, rows, first="A1"):
    """Texts stay texts (Excel would read 007 and 1/2/2026); numbers and None go as they are."""
    t.put(first, [["'" + item if isinstance(item, str) else item for item in row] for row in rows])


def dates(t, address, number_format="yyyy-mm-dd"):
    t.ws.Range(address).NumberFormat = number_format


def values(t, address):
    return [list(row) for row in t.ws.Range(address).Value2]


def run(t, *steps, header_row=1):
    return tuple(t.run("RunSteps", t.ws, header_row, steps))


def converts(rows, one_step, expected, address="A1:A4", date_cells=None):
    """A case: the column rows, one step, the cells after it."""

    def case(t):
        fill(t, [[item] for item in rows])

        if date_cells:
            dates(t, date_cells)

        t.same(run(t, one_step), DONE, "result")
        t.same(values(t, address), expected, "cells")

    return case


def column(*items):
    return [[item] for item in items]


def delete_blank_rows(t):
    fill(t, [["Title", None], [None, None], ["A", "B"], ["x", 1], [None, None], [None, 2]])

    t.same(run(t, step("Delete blank rows"), header_row=3), DONE, "result")
    t.same(values(t, "A1:B6"), [["Title", None], [None, None], ["A", "B"], ["x", 1], [None, 2], [None, None]], "cells")


def rename_column(t):
    fill(t, [["A", "B"], ["x", 1]])

    # texts that Excel would read as something else, and an apostrophe it would take for its prefix
    t.same(run(t, step("Rename column", " a ", "1-2"), step("Rename column", "B", "'n")), DONE, "result")
    t.same(values(t, "A1:B2"), [["1-2", "'n"], ["x", 1]], "cells")


def delete_column(t):
    fill(t, [["A", "B", "C"], [1, 2, 3]])

    t.same(run(t, step("Delete column", "b")), DONE, "result")
    t.same(values(t, "A1:C2"), [["A", "C", None], [1, 3, None]], "cells")


def neighbour_kept(t):
    fill(t, [["Day", "Name"], ["1/2/2026", "a"], ["2/2/2026", "b"], ["3/2/2026", "c"]])

    t.same(run(t, step("Read text as dates", "Day", "", "dmy")), DONE, "in place")
    t.same(values(t, "A1:C3"), [["Day", "Name", None], [46054, "a", None], [46055, "b", None]], "in place")

    t.same(run(t, step("Date parts", "Day", "P", "QY")), DONE, "parts")
    t.same(values(t, "A1:D2"), [["Day", "P Y", "P Q", "Name"], [46054, 2026, 1, "a"]], "parts")


def new_column(t):
    fill(t, [["Title", None], ["Code", "Name"], ["a1", "x"], ["a2", "y"]])

    t.same(run(t, step("Regex replace", "Code", "007", r"\D", ""), header_row=2), DONE, "named")

    expected = [["Title", None, None], ["Code", "007", "Name"], ["a1", "1", "x"], ["a2", "2", "y"]]
    t.same(values(t, "A1:C4"), expected, "named")

    t.same(run(t, step("Regex replace", "Code", "", r"(\D)", "$1-"), header_row=2), DONE, "in place")

    # the row above the header belongs to no step
    expected = [["Title", None, None], ["Code", "007", "Name"], ["a-1", "1", "x"], ["a-2", "2", "y"]]
    t.same(values(t, "A1:C4"), expected, "in place")


def lost_dates(t):
    fill(t, column("Day", "1/2/2026", "abc", None, "  "))

    t.same(run(t, step("Read text as dates", "Day", "", "dmy")), ("", 0, 1), "result")
    t.same(values(t, "A1:A5"), column("Day", 46054, None, None, None), "cells")


def lost_time(t):
    # reading keeps a real date as it is, the Hijri text holds only the day
    for tool, option, lost, results in (
        ("Read text as dates", "dmy", 0, column("New", 46000.5, 46001)),
        ("Hijri / Gregorian", "to hijri", 1, column("New", "18/06/1447", "19/06/1447")),
    ):
        t.ws.Cells.Clear()
        fill(t, column("Day", 46000.5, 46001))
        dates(t, "A2:A3", "yyyy-mm-dd hh:mm")

        t.same(run(t, step(tool, "Day", "New", option)), ("", 0, lost), tool)
        t.same(values(t, "B1:B3"), results, tool)


def lost_errors(t):
    fill(t, column("A", "x1", None, "x3"))
    t.ws.Range("A3").Formula = "=NA()"

    t.same(run(t, step("Regex replace", "A", "B", "x", "")), ("", 0, 1), "named")
    t.same(values(t, "B1:B4"), column("B", "1", "", "3"), "named")

    t.same(run(t, step("Regex replace", "A", "", "x", "")), DONE, "in place")
    t.same([t.ws.Range(f"A{row}").Text for row in range(1, 5)], ["A", "1", "#N/A", "3"], "in place")


def lost_parts(t):
    fill(t, column("Day", 46379, "abc", None, "  ", 5))
    dates(t, "A2")

    t.same(run(t, step("Date parts", "Day", "P", "YM")), ("", 0, 2), "result")
    t.same(values(t, "B1:C3"), [["P Y", "P M"], [2026, 12], [None, None]], "cells")


def copied_column(t):
    for one_step, address, expected in (
        (step("Regex replace", "A", "New", "S", ""), "A1:C2", [["A", "New", "B"], ["S1", "1", "S2"]]),
        (step("Clean text", "A", "", "", "lower"), "A1:C2", [["A", "B", None], ["s1", "S2", None]]),
        (step("Delete column", "A"), "A1:C2", [["B", None, None], ["S2", None, None]]),
        (step("Fill blanks down", "B"), "A1:C2", [["A", "B", None], ["S1", "S2", None]]),
        (step("Delete blank rows"), "A1:C2", [["A", "B", None], ["S1", "S2", None]]),
    ):
        t.ws.Cells.Clear()
        fill(t, [["A", "B"], ["S1", "S2"], [None, None], [5, None]])
        t.ws.Columns(2).Copy()

        t.same(run(t, one_step), DONE, one_step[0])
        t.same(values(t, address), expected, one_step[0])


def cut_column(t):
    other = t.ws.Parent.Worksheets.Add()
    for one_step, expected in (
        (step("Regex replace", "A", "New", "S", ""), [["A", "New", "B"], ["S1", "1", "S2"]]),
        (step("Clean text", "A", "", "", "lower"), [["A", "B", None], ["s1", "S2", None]]),
        (step("Delete column", "A"), [["B", None, None], ["S2", None, None]]),
        (step("Delete blank rows"), [["A", "B", None], ["S1", "S2", None]]),
    ):
        t.ws.Cells.Clear()
        fill(t, [["A", "B"], ["S1", "S2"], [None, None], [5, None]])
        other.Range("A1:B1").Value = (("mine", "next"),)
        other.Columns(1).Cut()

        t.same(run(t, one_step), DONE, one_step[0])
        t.same(values(t, "A1:C2"), expected, one_step[0])
        t.same([list(row) for row in other.Range("A1:B1").Value2], [["mine", "next"]], f"{one_step[0]}: other sheet")


def mixed_cells(t):
    """A2 a text, then a Currency-style number, a date with a time, True, an error, a blank, a long number."""
    t.ws.Cells.Clear()
    fill(t, [["A", "B"], [" a1", "n"], [1.23456789, "n"], [46000.123456, "n"], [True, "n"], [None, "n"], [None, "n"],
             [1234567890123450, "n"]])
    t.ws.Range("A3").Style = "Currency"
    dates(t, "A4", "yyyy-mm-dd hh:mm")

    # a value, not a formula: beside a formula the tools write only the changed cells
    t.ws.Range("A6").Formula = "=NA()"
    t.ws.Range("A6").Copy()
    t.ws.Range("A6").PasteSpecial(-4163)
    t.app.CutCopyMode = False

    t.ws.Range("A8").NumberFormat = "0"


def exact(t, first=3, last=8):
    cells = [t.ws.Range(f"A{row}") for row in range(first, last + 1)]

    return [(cell.Value2, cell.NumberFormat) for cell in cells]


def others_exact(t):
    for one_step, expected in (
        (step("Clean text", "A", "", "trim, numbers", "keep"), "a1"),
        (step("Remove characters", "A", "", "digits"), " a"),
        (step("Find and replace", "A", "", "a", "b"), "b1"),
        (step("Regex replace", "A", "", "a", "b"), "b1"),
    ):
        mixed_cells(t)
        before = exact(t)

        t.same(run(t, one_step), DONE, one_step[0])
        t.same(t.ws.Range("A2").Value2, expected, one_step[0])
        t.same(exact(t), before, one_step[0])
        t.same(values(t, "B1:C2"), [["B", None], ["n", None]], one_step[0])
        t.same(t.ws.Range("A2").EntireRow.Hidden, False, one_step[0])


def matched_number(t):
    mixed_cells(t)
    fill(t, [[1500]], "A7")
    before = exact(t, 3, 6)

    t.same(run(t, step("Find and replace", "A", "", "150\nzz", "160")), DONE, "find")
    t.same(t.ws.Range("A7").Value2, 1600, "find")
    t.same(exact(t, 3, 6), before, "find")

    t.same(run(t, step("Regex replace", "A", "", "^16", "17")), DONE, "regex")
    t.same(t.ws.Range("A7").Value2, "1700", "regex")
    t.same(exact(t, 3, 6), before, "regex")


def apostrophe(t):
    for one_step in (
        step("Clean text", "A", "", "trim", "keep"),
        step("Remove characters", "A", "", "spaces"),
        step("Find and replace", "A", "", " ", ""),
    ):
        t.ws.Cells.Clear()
        t.ws.Range("A1:A3").NumberFormat = "@"
        fill(t, column("A", "'Ain", " b"))

        t.same(run(t, one_step), DONE, one_step[0])
        t.same(values(t, "A1:A3"), column("A", "'Ain", "b"), one_step[0])


def leading_zeros(t):
    for options in ("trim", "numbers, zeros"):
        t.ws.Cells.Clear()
        fill(t, column("Code", "007", " 12", "0"))

        t.same(run(t, step("Clean text", "Code", "", options, "keep")), DONE, options)
        t.same(t.ws.Range("A2").Value2, "007", options)

    t.same(run(t, step("Clean text", "Code", "", "numbers", "keep")), DONE, "numbers")
    t.same(t.ws.Range("A2").Value2, 7, "numbers")


def find_nothing(t):
    fill(t, column("A", "x", "y"))

    t.same(run(t, step("Find and replace", "A", "", "q", "z"), step("Rename column", "A", "B")), DONE, "result")
    t.same(values(t, "A1:A3"), column("B", "x", "y"), "cells")


def tool_message_stops(t):
    fill(t, column("A", "x", "y"))
    steps = (
        step("Clean text", "A", "", "", "upper"),
        step("Read text as dates", "A", "", "dmy"),
        step("Rename column", "A", "B"),
    )

    t.same(run(t, *steps)[:2], (NO_DATE, 2), "result")
    t.same("B" in values(t, "A1:B1")[0], False, "later step ran")


def checked_first(t):
    fill(t, column("A", "x"))

    got = run(t, step("Rename column", "A", "B"), step("Delete column", "A"))
    t.same(got, ('Step 2: column "A" was not found.', 2, 0), "result")
    t.same(values(t, "A1:A2"), column("A", "x"), "cells")


def no_rows(t):
    fill(t, [["A", "B"]])

    # formatted cells are no rows
    t.ws.Range("A2:B9").Interior.Color = 255

    t.same(run(t, step("Clean text", "A", "", "trim", "keep")),
           ("The sheet holds no rows under its header.", 0, 0), "result")


def emptied_cells(t):
    # a tool leaves "" where it took everything out, which Excel does not count as blank
    fill(t, [["A", "B"], ["a", "x"], ["1", "1"], ["b", "x"]])
    empty_both = [step("Regex replace", name, "", r"\d", "") for name in ("A", "B")]

    t.same(run(t, *empty_both, step("Fill blanks down", "A")), DONE, "fill")
    t.same(values(t, "A1:A4"), column("A", "a", "a", "b"), "fill")

    fill(t, [["A", "B"], ["a", "x"], ["1", "1"], ["b", "x"]])
    t.same(run(t, *empty_both, step("Delete blank rows")), DONE, "delete")
    t.same(values(t, "A1:B4"), [["A", "B"], ["a", "x"], ["b", "x"], [None, None]], "delete")


def loose_spelling(t):
    fill(t, column("Day", 46379))
    dates(t, "A2")

    # CheckRecipe accepts these, so they must run as it read them
    got = run(t, step("date PARTS", "day", "P", "dy"), step("clean text", "P y", "", "TRIM,Numbers"))
    t.same(got, DONE, "result")
    t.same(values(t, "A1:C2"), [["Day", "P Y", "P D"], [46379, 2026, 23]], "cells")


def settings_back(t):
    fill(t, column("A", " x"))
    t.app.Calculation = -4135
    t.app.EnableEvents = False

    try:
        for screen, tool in (
            (True, step("Clean text", "A", "", "trim")),
            (False, step("Read text as dates", "A", "", "dmy")),
        ):
            t.app.ScreenUpdating = screen
            run(t, tool)
            got = (t.app.Calculation, t.app.EnableEvents, t.app.ScreenUpdating)
            t.same(got, (-4135, False, screen), tool[0])

        # a raised error: there is no room for a new column
        t.ws.Cells(1, t.ws.Columns.Count).Value = "Last"
        got = run(t, step("Clean text", "A", "", "trim"), step("Regex replace", "A", "N", "x"))
        t.same((got[0].startswith("The recipe stopped: "), got[1]), (True, 2), f"error {got}")
        t.same((t.app.Calculation, t.app.EnableEvents, t.app.ScreenUpdating), (-4135, False, False), "after an error")

    finally:
        t.app.ScreenUpdating = True
        t.app.Calculation = -4105


CASES = {
    "steps/clean text": converts(
        ["A", " a  b ", "x", 5], step("Clean text", "A", "", "spaces, trim", "keep"), column("A", "a b", "x", 5)
    ),
    "steps/letter case": converts(
        ["A", "ab cd", "x", "y"], step("Clean text", "A", "", "", "title"), column("A", "Ab Cd", "X", "Y")
    ),
    "steps/remove characters": converts(
        ["A", "a1-b", "22", "c d"], step("Remove characters", "A", "", "digits, spaces", "-"), column("A", "ab", None, "cd")
    ),
    "steps/find and replace": converts(
        ["A", "a.b", "a", "b"], step("Find and replace", "A", "", "a\n.", "x"), column("A", "xxb", "x", "b")
    ),
    "steps/regex replace": converts(
        ["A", "A12", "b007", "c"], step("Regex replace", "A", "", "[a-b]", "", "i"), column("A", "12", "007", "c")
    ),
    "steps/read text as dates": converts(
        ["A", "1/2/2026", "13/2/2026", "2026-02-03"],
        step("Read text as dates", "A", "", "mdy"),
        column("A", 46024, 46066, 46056),
    ),
    "steps/date parts": converts(
        ["A", 46379, 46023, None],
        step("Date parts", "A", "P", "YMDWKQ"),
        [
            ["A", "P Y", "P M", "P D", "P W", "P K", "P Q"],
            [46379, 2026, 12, 23, 4, 52, 4],
            [46023, 2026, 1, 1, 5, 1, 1],
            [None] * 7,
        ],
        "A1:G4",
        "A2:A3",
    ),
    "steps/to hijri": converts(
        ["A", 46023, 46024, None],
        step("Hijri / Gregorian", "A", "", "to hijri"),
        column("A", "12/07/1447", "13/07/1447", None),
        date_cells="A2:A3",
    ),
    "steps/to gregorian": converts(
        ["A", "12/07/1447", "1447/07/13", None],
        step("Hijri / Gregorian", "A", "G", "to gregorian"),
        [["A", "G"], ["12/07/1447", 46023], ["1447/07/13", 46024], [None, None]],
        "A1:B4",
    ),
    # the first blank must not take the header
    "steps/fill blanks down": converts(
        ["A", None, "x", None, "007"],
        step("Fill blanks down", "A"),
        column("A", None, "x", "x", "007"),
        "A1:A5",
    ),
    "steps/delete blank rows": delete_blank_rows,
    "steps/rename column": rename_column,
    "steps/delete column": delete_column,
    "steps/neighbour kept": neighbour_kept,
    "steps/new column": new_column,
    "steps/lost dates": lost_dates,
    "steps/lost time": lost_time,
    "steps/lost errors": lost_errors,
    "steps/lost parts": lost_parts,
    "steps/copied column": copied_column,
    "steps/cut column": cut_column,
    "steps/others exact": others_exact,
    "steps/matched number": matched_number,
    "steps/apostrophe": apostrophe,
    "steps/leading zeros": leading_zeros,
    "steps/find nothing": find_nothing,
    "steps/tool message stops": tool_message_stops,
    "steps/checked first": checked_first,
    "steps/no rows": no_rows,
    "steps/emptied cells": emptied_cells,
    "steps/loose spelling": loose_spelling,
    "steps/settings back": settings_back,
}
