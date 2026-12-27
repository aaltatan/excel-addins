"""svcNumbers.WriteRounded: the last column of the selection, rounded into the column after it."""

REGULAR, CEIL, FLOOR = 0, 1, 2


def rounded(case, values, kind, decimals):
    case.put("A1", [[value] for value in values])
    selected = case.ws.Range(f"A1:A{len(values)}")
    message = case.run("svcNumbers.WriteRounded", selected, kind, decimals)

    return message, [case.ws.Cells(row, 2).Value for row in range(1, len(values) + 1)]


def kinds(case):
    values = [2.345, -2.345, 2.5, -2.5, 3]

    case.same(rounded(case, values, REGULAR, 2), ("", [2.35, -2.35, 2.5, -2.5, 3]), "regular, 2")
    case.same(rounded(case, values, CEIL, 2), ("", [2.35, -2.34, 2.5, -2.5, 3]), "ceil, 2")
    case.same(rounded(case, values, FLOOR, 2), ("", [2.34, -2.35, 2.5, -2.5, 3]), "floor, 2")
    case.same(rounded(case, values, REGULAR, 0), ("", [2, -2, 3, -3, 3]), "regular, 0")
    case.same(rounded(case, values, CEIL, 0), ("", [3, -2, 3, -2, 3]), "ceil, 0")
    case.same(rounded(case, values, FLOOR, 0), ("", [2, -3, 2, -3, 3]), "floor, 0")


def binary_noise(case):
    values = [0.1 + 0.2, 1.1 * 3, 4.35 * 100]

    case.same(rounded(case, values, CEIL, 1), ("", [0.3, 3.3, 435]), "ceil")
    case.same(rounded(case, values, FLOOR, 1), ("", [0.3, 3.3, 435]), "floor")


def other_cells(case):
    got = rounded(case, ["Amount", None, 1.26, "x"], REGULAR, 1)

    case.same(got, ("", [None, None, 1.3, None]), "text and blanks")
    case.same(case.ws.Range("A3").Value, 1.26, "the source stays")


def last_column(case):
    case.put("A1", [[1.11, "=1/3"], [2.22, "=2/3"]])
    message = case.run("svcNumbers.WriteRounded", case.ws.Range("A1:B2"), REGULAR, 2)

    case.same((message, case.ws.Range("C1:C2").Value), ("", ((0.33,), (0.67,))), "formulas of the last column")
    case.same(case.ws.Range("B1").Formula, "=1/3", "the formula stays")


def refused(case):
    case.put("A1", [["x", "keep"]])
    message = case.run("svcNumbers.WriteRounded", case.ws.Range("A1"), REGULAR, 2)

    case.same((message, case.ws.Range("B1").Value), ("The last column of the selection holds no numbers.", "keep"), "no numbers")
    case.same(rounded(case, [1.5], REGULAR, 16)[0], "Decimals must be 0 to 15.", "too many decimals")
    case.same(rounded(case, [1.5], 3, 0)[0], "Unknown rounding: 3", "unknown kind")


def undo(case):
    case.put("A1", [[1.26, "old"]])
    case.run("svcNumbers.WriteRounded", case.ws.Range("A1"), REGULAR, 1)
    case.same(case.ws.Range("B1").Value, 1.3, "written")
    case.run("UndoLastTool")
    case.same(case.ws.Range("B1").Value, "old", "undone")


CASES = {
    "round/kinds": kinds,
    "round/binary noise": binary_noise,
    "round/other cells": other_cells,
    "round/last column": last_column,
    "round/refused": refused,
    "round/undo": undo,
}
