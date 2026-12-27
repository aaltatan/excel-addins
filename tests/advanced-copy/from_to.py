"""From / to a table (svcLookup.TableFromTo): what "To" does with the table's cells."""

SOURCE = 1  # xlSrcRange
YES = 1  # xlYes


def table_after(case, old, rows, add=False, replace=False, skip=False, join=True, separator="\n"):
    """The table's Value column after "To" writes rows (name, value) into it; old = its values before."""
    names = [f"n{number}" for number in range(1, len(old) + 1)]
    case.put("A1", [["Name", "Value"], *zip(names, old)])
    table = case.ws.ListObjects.Add(SOURCE, case.ws.Range("A1").CurrentRegion, None, YES)
    case.put("E1", [[name, value, 2] for name, value in rows])
    selected = case.ws.Range("E1").CurrentRegion

    case.run("svcLookup.TableFromTo", selected, case.ws.Name, table.Name, 1, 2, False, True, add, replace,
             skip, join, separator)

    return [case.ws.Cells(row, 2).Value for row in range(2, len(old) + 2)]


def replace_all(case):
    got = table_after(case, ["old", 5, None], [("n1", "new"), ("n2", 7), ("n3", "x")], replace=True)
    case.same(got, ["new", 7, "x"], "values")


def skip_filled(case):
    got = table_after(case, ["old", 0, None, '=""'], [("n1", "new"), ("n2", 7), ("n3", "x"), ("n4", "y"), ("n3", "z")],
                      skip=True)
    case.same(got, ["old", 0, "x", ""], "values")
    case.same(case.ws.Range("B5").Formula, '=""', "formula kept")


def add_numbers(case):
    got = table_after(case, [5, None, "5"], [("n1", 7), ("n2", 3), ("n3", 2)], add=True)
    case.same(got, [12, 3, 7], "values")


def add_joins_text(case):
    rows = [("n1", "b"), ("n1", "c"), ("n2", "x"), ("n3", None), ("n4", "x"), ("n5", 7)]
    got = table_after(case, ["a", None, "keep", 5, "a"], rows, add=True)
    case.same(got, ["a\nb\nc", "x", "keep", "5\nx", "a\n7"], "values")


def add_separator(case):
    got = table_after(case, ["a", "'5"], [("n1", "b"), ("n2", "'3")], add=True, separator=", ")
    case.same(got, ["a, b", "5, 3"], "values")


def add_joins_dates_as_dates(case):
    case.ws.Range("F1").NumberFormat = "yyyy-mm-dd"
    got = table_after(case, ["a"], [("n1", 45000)], add=True, separator=" ")
    case.same("45000" in got[0], False, f"serial number in {got[0]!r}")


def add_replaces_text(case):
    rows = [("n1", "b"), ("n2", 7), ("n3", None), ("n4", 7)]
    got = table_after(case, ["a", "a", "keep", 5], rows, add=True, join=False)
    case.same(got, ["b", 7, "keep", 12], "values")


CASES = {
    "from_to/replace": replace_all,
    "from_to/skip_filled": skip_filled,
    "from_to/add_numbers": add_numbers,
    "from_to/add_joins_text": add_joins_text,
    "from_to/add_separator": add_separator,
    "from_to/add_joins_dates_as_dates": add_joins_dates_as_dates,
    "from_to/add_replaces_text": add_replaces_text,
}
