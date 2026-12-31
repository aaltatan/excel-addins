"""Long list to table (svcPivot): a long list as rows and columns, summed or joined."""

from contextlib import contextmanager

# arrays from Python start at 0, those of TableOf at 1: the table goes from one to the other in VBA
PROBE = """
Option Explicit

Public Function Written(ByVal source As Range, ByVal corner As Range) As String

    coreUndo.Forget
    Written = svcPivot.WriteTable(corner, svcPivot.TableOf(source, False, True, ", ")(1))

End Function

Public Function Copied(ByVal source As Range) As String

    Copied = svcPivot.TextOf(svcPivot.TableOf(source, False, True, ", ")(1))

End Function

Public Function UndoIt() As String

    UndoIt = coreUndo.UndoLast

End Function
"""

SALES = [["Name", "Month", "Amount"], ["Ali", "Jan", 10], ["Ali", "Jan", 5], ["Ali", "Feb", 7], ["Sara", "Jan", 20]]


@contextmanager
def probe(case):
    path = case.tmp / "Pivot.xlam"
    case.app.Workbooks(case.addin_name).SaveCopyAs(str(path))
    copy = case.app.Workbooks.Open(str(path))

    try:
        copy.VBProject.VBComponents.Add(1).CodeModule.AddFromString(PROBE)

        yield lambda procedure, *given: case.app.Run(f"'{copy.Name}'!{procedure}", *given)

    finally:
        copy.Close(False)


def pivot(case, rows, titles=True, total=True, separator=", "):
    """Array(problem, table) of rows put at A1."""
    case.ws.Cells.Clear()
    case.put("A1", rows)
    first = case.ws.Range("A1")
    source = case.ws.Range(first, first.Cells(len(rows), len(rows[0])))

    return case.run("svcPivot.TableOf", source, titles, total, separator)


def table(case, rows, expected, label, **options):
    problem, got = pivot(case, rows, **options)
    case.same(problem, "", f"{label}: problem")
    case.same(got, tuple(tuple(row) for row in expected), label)


def sums(case):
    table(case, SALES, [["Name", "Jan", "Feb"], ["Ali", 15, 7], ["Sara", 20, None]], "titles")
    table(case, SALES[1:], [[None, "Jan", "Feb"], ["Ali", 15, 7], ["Sara", 20, None]], "no titles", titles=False)
    table(case, [["a", "x", 1.5], ["a", "x", 2.25], ["a", "x", -1]], [[None, "x"], ["a", 2.75]], "decimals", titles=False)


def joins(case):
    table(case, SALES, [["Name", "Jan", "Feb"], ["Ali", "10, 5", 7], ["Sara", 20, None]], "numbers", total=False)
    table(case, [["a", "x", "late"], ["a", "x", "paid"]], [[None, "x"], ["a", "late\npaid"]], "texts", titles=False,
          separator="\n")
    table(case, [["a", "x", 1], ["a", "x", "two"], ["a", "x", 3]], [[None, "x"], ["a", "1, two, 3"]], "mixed", titles=False)


def values(case):
    case.ws.Range("C1:C6").NumberFormat = "@"
    case.put("A1", [["a", "x", "007"], ["b", "x", "1"], ["b", "x", "2"]])
    problem, got = case.run("svcPivot.TableOf", case.ws.Range("A1:C3"), False, True, ", ")
    case.same((problem, got), ("", ((None, "x"), ("a", "007"), ("b", "1, 2"))), "texts of digits")

    case.ws.Cells.Clear()
    case.put("A1", [["a", "x", 46387], ["a", "x", 46388], ["b", "x", 46387], ["c", "x", 0.12345], ["c", "x", 0.00001]])
    case.ws.Range("C1:C3").NumberFormat = "dd/mm/yyyy"
    case.ws.Range("C4:C5").NumberFormat = "$#,##0.00"
    problem, got = case.run("svcPivot.TableOf", case.ws.Range("A1:C5"), False, True, ", ")
    case.same(got[1][1], "2026-12-31, 2027-01-01", "dates are joined")
    case.same((got[2][1].year, got[2][1].month, got[2][1].day), (2026, 12, 31), "one date stays a date")
    case.same(round(got[3][1], 9), 0.12346, "currency keeps its decimals")

    case.put("A1", [["a", "x", 0.25], ["a", "x", 1]])
    case.ws.Range("C1:C2").NumberFormat = "[h]:mm"
    _, got = case.run("svcPivot.TableOf", case.ws.Range("A1:C2"), False, True, ", ")
    case.same(got[1][1], 1.25, "times are added")


def blanks(case):
    table(case, [["a", "x", None], [None, None, None], ["a", None, 2], ["b", "x", 3]],
          [[None, "x", "(blank)"], ["a", None, 2], ["b", 3, None]], "empty value, line and title", titles=False)
    table(case, [['=""', "x", 1], [None, "x", 2]], [[None, "x"], ["", 3]], 'empty and ""', titles=False)


def labels(case):
    table(case, [["Name", "City", "Month", "Amount"], ["Ali", "Homs", 1, 10], ["Ali", "Hama", 1, 5], ["Ali", "Homs", 2, 1]],
          [["Name", "City", 1, 2], ["Ali", "Homs", 10, 1], ["Ali", "Hama", 5, None]], "two label columns")
    table(case, [["ali", "x", 1], ["Ali", "x", 2], [12, "x", 3], ["'12", "x", 4]],
          [[None, "x"], ["ali", 1], ["Ali", 2], [12, 3], ["12", 4]], "only the same labels match", titles=False)


def problems(case):
    def refused(rows, part, label, **options):
        problem, got = pivot(case, rows, **options)
        case.same((part in problem, got), (True, None), f"{label} ({problem})")

    refused([["a", 1], ["b", 2]], "three columns", "two columns")
    refused(SALES[:1], "no lines", "only titles")
    refused([["a", "x", 1], ["a", "x", "=1/0"]], "C2", "an error cell", titles=False)
    refused([["a", "x", "y" * 5000], ["a", "x", "z" * 5000]], "8192", "a long text", titles=False)

    case.ws.Cells.Clear()
    case.ws.Range("A1:A16400").Value = "a"
    case.ws.Range("B1:B16400").Formula = "=ROW()"
    case.ws.Range("C1:C16400").Value = 1
    problem, got = case.run("svcPivot.TableOf", case.ws.Range("A1:C16400"), False, True, ", ")
    case.same(("16401 columns" in problem, got), (True, None), f"too many titles ({problem})")


LIST = [["a", "x", "'007"], ["b", "x", 5]]
WRITTEN = ((None, "x"), ("a", "007"), ("b", 5))


def writes(case):
    case.put("A1", LIST)

    with probe(case) as run:
        def write():
            return run("Written", case.ws.Range("A1:C2"), case.ws.Range("E2:G9"))

        case.same(write(), "", "message")
        case.same(case.ws.Range("E2:F4").Value, WRITTEN, "written from the first cell")
        case.same(run("UndoIt"), "", "undo")
        case.same(case.app.WorksheetFunction.CountA(case.ws.Cells), 6, "only the list is left")

        case.ws.Rows(3).Hidden = True
        case.same(write(), "", "over a hidden row")
        case.same(case.ws.Range("E2:F4").Value, WRITTEN, "with a hidden row")


def refusals(case):
    case.put("A1", LIST)

    with probe(case) as run:
        def refused(address, part, label):
            before = case.app.WorksheetFunction.CountA(case.ws.Cells)
            message = run("Written", case.ws.Range("A1:C2"), case.ws.Range(address))
            after = case.app.WorksheetFunction.CountA(case.ws.Cells)
            case.same((part in message, after), (True, before), f"{label} ({message})")

        refused("C2", "not empty", "over the list")
        case.ws.Range("F4").Formula = '=""'
        refused("E2", "not empty", "a formula that gives nothing")
        refused("XFD1", "does not fit", "the last column")
        refused("A1048575", "does not fit", "the last rows")
        case.ws.Range("H3:I3").Merge()
        refused("H2", "merged", "merged cells")
        case.ws.Protect()
        refused("K2", "protected", "a protected sheet")


def text(case):
    case.put("A1", [["a", "x", "one\ttwo"], ['5" pipe', "x", "l1\nl2"], ["b", "x", 1.5]])

    with probe(case) as run:
        case.same(run("Copied", case.ws.Range("A1:C3")), '\tx\r\na\t"one\ttwo"\r\n"5"" pipe"\t"l1\nl2"\r\nb\t1.5', "quoted")

        case.ws.Cells.Clear()
        case.put("A1", [["d", "x", 46387], ["dt", "x", 46387.5]])

        for row, shown in enumerate(("dd/mm/yyyy", "dd/mm/yyyy hh:mm"), 1):
            case.ws.Range(f"C{row}").NumberFormat = shown

        case.same(run("Copied", case.ws.Range("A1:C2")).split("\r\n")[1:],
                  ["d\t2026-12-31", "dt\t2026-12-31 12:00:00"], "dates")


CASES = {f"pivot/{function.__name__}": function for function in (
    sums, joins, values, blanks, labels, problems, writes, refusals, text)}
