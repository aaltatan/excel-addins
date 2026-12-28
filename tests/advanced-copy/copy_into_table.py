"""Copy into a table (svcTransfer): mapped columns of a wide range into a table, all or nothing."""

import datetime

SOURCE = 1  # xlSrcRange
YES = 1  # xlYes
REPLACE, SUM, JOIN, KEEP = range(4)

PEOPLE = [["Name", "Paid", "Note"], ["Ali", 10, "new"], ["Sara", None, None], ["Ali", 1, None]]
PAYMENTS = [["Employee", "Amount", "Memo"], ["Ali", 5, "cash"], ["Sara", 7, None], ["Sara", 2, "late"]]
OMAR = ["Omar", 3, "card"]


def make_table(case, rows, address="H1", name="People"):
    case.put(address, rows)
    table = case.ws.ListObjects.Add(SOURCE, case.ws.Range(address).CurrentRegion, None, YES)
    table.Name = name

    return table


def content(table):
    return [list(row) for row in table.DataBodyRange.Formula]


def transfer(case, rows, table, columns=(0, 2, 3), modes=(REPLACE,) * 3, separator=", ", skip=False, key=1):
    """rows go to A1 (None: they are there already). columns: the source column of each table column."""
    if rows is not None:
        case.ws.Range("A:C").ClearContents()
        case.put("A1", rows)

    source = case.ws.Range("A1:C5" if rows is None else f"A1:C{len(rows)}")
    case.run("coreUndo.Forget")

    return case.run("svcTransfer.CopyIntoTable", source, table, key, 1, list(columns), list(modes), separator, skip)


def refused(case, table, before, result, *parts):
    case.same(result[0], False, "copied")

    for part in parts:
        case.same(part in result[1], True, f"{part!r} in {result[1]!r}")

    case.same(content(table), before, "the table is as it was")


def replaces(case):
    table = make_table(case, PEOPLE)
    done, message = transfer(case, PAYMENTS, table)
    case.same(done, True, message)
    case.same(message, "6 cells written.", "message")
    case.same([list(row) for row in table.DataBodyRange.Value],
              [["Ali", 5, "cash"], ["Sara", 2, "late"], ["Ali", 5, "cash"]], "values")


def mode_per_column(case):
    table = make_table(case, PEOPLE)
    transfer(case, PAYMENTS, table, modes=(REPLACE, SUM, JOIN), separator=" / ")
    case.same([list(row) for row in table.DataBodyRange.Value],
              [["Ali", 15, "new / cash"], ["Sara", 9, "late"], ["Ali", 6, "cash"]], "values")


def keeps(case):
    table = make_table(case, PEOPLE)
    transfer(case, PAYMENTS, table, columns=(0, 2, 0), modes=(KEEP,) * 3)
    case.same([row[1] for row in table.DataBodyRange.Value], [10, 7, 1], "a blank cell takes the first value")


def missing_cancels(case):
    table = make_table(case, PEOPLE + [["Zed", "=1+1", "x"]])
    before = content(table)
    result = transfer(case, PAYMENTS + [OMAR], table)
    refused(case, table, before, result, "Nothing was copied", 'A5: "Omar"')
    case.same(case.run("coreUndo.HasSnapshot"), False, "nothing to undo")


def missing_without_values(case):
    table = make_table(case, PEOPLE)
    before = content(table)
    refused(case, table, before, transfer(case, PAYMENTS + [["Omar", None, None]], table), '"Omar"')


def missing_skipped(case):
    table = make_table(case, PEOPLE)
    done, message = transfer(case, PAYMENTS + [OMAR, ["Lina", "=NA()", 1]], table, skip=True)
    case.same(done, True, message)
    case.same([row[1] for row in table.DataBodyRange.Value], [5, 2, 5], "values")

    for part in ("2 records", 'A5: "Omar"', 'A6: "Lina"'):
        case.same(part in message, True, f"{part!r} in {message!r}")


def long_list_is_cut(case):
    table = make_table(case, PEOPLE)
    rows = PAYMENTS[:1] + [[f"{number} " + "x" * 300, 1, "a"] for number in range(1, 26)]
    message = transfer(case, rows, table)[1]
    case.same("A11:" in message and "A12:" not in message and "and 15 more" in message, True, message)
    case.same(len(message) < 1000, True, f"fits a message box: {len(message)}")


def keys_are_exact(case):
    table = make_table(case, [["Id", "Paid"], [12, 1], ["'12", 1], ["ali", 1]])
    rows = [["Id", "Amount"], [12, 5], ["Ali", 6]]
    message = transfer(case, rows, table, columns=(0, 2), modes=(REPLACE,) * 2, skip=True)[1]
    case.same([row[1] for row in table.DataBodyRange.Value], [5, 1, 1], "only the number 12")
    case.same('"Ali"' in message, True, message)


def empty_changes_nothing(case):
    table = make_table(case, PEOPLE)
    before = content(table)
    rows = PAYMENTS[:1] + [["Ali", '=""', None], [None, 99, "no key"], ['=""', 99, "no key"], ["Sara", None, None]]
    done, message = transfer(case, rows, table)
    case.same(done, True, message)
    case.same(content(table), before, "the table is as it was")


def sum_needs_numbers(case):
    table = make_table(case, PEOPLE)
    before = content(table)
    text_source = transfer(case, PAYMENTS + [["Ali", "'5", None]], table, modes=(SUM,) * 3, columns=(0, 2, 0), skip=True)
    refused(case, table, before, text_source, "B5", "Paid")
    text_target = transfer(case, PAYMENTS, table, columns=(0, 0, 2), modes=(SUM,) * 3)
    refused(case, table, before, text_target, "B2", "Note")


def errors_cancel(case):
    table = make_table(case, PEOPLE)
    before = content(table)
    refused(case, table, before, transfer(case, PAYMENTS + [["Ali", "=NA()", None]], table, skip=True), "B5", "error")
    refused(case, table, before, transfer(case, PAYMENTS + [["=NA()", 1, None]], table, skip=True), "A5", "error")


def error_not_copied_is_fine(case):
    table = make_table(case, PEOPLE)
    done, message = transfer(case, PAYMENTS + [["Ali", 8, "=NA()"]], table, columns=(0, 2, 0))
    case.same((done, table.DataBodyRange.Cells(1, 2).Value), (True, 8), message)


def formulas(case):
    table = make_table(case, [["Name", "Paid", "Double"], ["Ali", 1, None], ["Sara", 2, None]])
    table.ListColumns(3).DataBodyRange.Formula = "=[@Paid]*2"
    transfer(case, PAYMENTS[:2], table, columns=(0, 2, 0))
    case.same(content(table), [["Ali", "5", "=[@Paid]*2"], ["Sara", "2", "=[@Paid]*2"]], "formulas not touched")
    case.same(table.DataBodyRange.Cells(1, 3).Value, 10, "and calculated again")

    transfer(case, PAYMENTS[:2], table, columns=(0, 0, 2), modes=(KEEP,) * 3)
    case.same(content(table)[0][2], "=[@Paid]*2", "a formula counts as filled")

    transfer(case, PAYMENTS[:2], table, columns=(0, 0, 2), modes=(SUM,) * 3)
    case.same([row[2] for row in content(table)], ["15", "=[@Paid]*2"], "Sum puts a value in its place")

    case.run("coreUndo.UndoLast")
    case.same([row[2] for row in content(table)], ["=[@Paid]*2"] * 2, "Ctrl+Z puts the formula back")


def undone(case):
    table = make_table(case, PEOPLE)
    before = content(table)
    transfer(case, PAYMENTS, table, modes=(REPLACE, SUM, JOIN))
    case.same(content(table) == before, False, "changed")
    case.run("coreUndo.UndoLast")
    case.same(content(table), before, "after Ctrl+Z")


def filtered_rows(case):
    table = make_table(case, PEOPLE)
    case.put("A1", PAYMENTS)
    table.Range.AutoFilter(1, "Sara")
    transfer(case, None, table)
    table.Range.AutoFilter(1)
    case.same([row[1] for row in table.DataBodyRange.Value], [5, 2, 5], "hidden rows are written")


def dates_and_prices(case):
    table = make_table(case, [["Name", "Joined", "Price"], ["Ali", None, 1]])
    case.put("A1", [["Name", "Date", "Price"], ["Ali", 46311, 1.23456789]])
    case.ws.Range("B2").NumberFormat = "yyyy-mm-dd"
    case.ws.Range("C2").NumberFormat = "$#,##0.00"
    table.ListColumns(3).DataBodyRange.NumberFormat = "$#,##0.00"
    transfer(case, None, table)
    joined = table.DataBodyRange.Cells(1, 2)
    case.same((type(joined.Value) is not float and joined.Value.date(), joined.Value2),
              (datetime.date(2026, 10, 16), 46311), "a date")
    case.same(table.DataBodyRange.Cells(1, 3).Value2, 1.23456789, "all the decimals")
    transfer(case, None, table, modes=(SUM,) * 3, columns=(0, 0, 3))
    case.same(round(table.DataBodyRange.Cells(1, 3).Value2, 8), 2.46913578, "summed")


def text_stays_text(case):
    table = make_table(case, PEOPLE)
    transfer(case, PAYMENTS[:1] + [["Ali", 1, "'007"], ["Sara", 1, "'=x"]], table)
    case.same([row[2] for row in table.DataBodyRange.Value], ["007", "=x", "007"], "values")


def protected_sheet(case):
    table = make_table(case, PEOPLE)
    before = content(table)
    table.ListColumns(2).DataBodyRange.Locked = False
    case.put("A1", PAYMENTS)
    case.ws.Protect()
    refused(case, table, before, transfer(case, None, table), "protected")
    done, message = transfer(case, None, table, columns=(0, 2, 0))
    case.same((done, table.DataBodyRange.Cells(1, 2).Value), (True, 5), f"unlocked column: {message}")


def failed_write_is_put_back(case):
    table = make_table(case, PEOPLE)
    before = content(table)
    table.ListColumns(2).DataBodyRange.Locked = False
    case.put("A1", PAYMENTS)
    case.ws.Protect()
    path = case.tmp / "Copy.xlam"
    case.app.Workbooks(case.addin_name).SaveCopyAs(str(path))
    copy = case.app.Workbooks.Open(str(path))

    try:
        # without the check for locked cells, column 2 is written and then column 3 fails
        code = copy.VBProject.VBComponents("svcTransfer").CodeModule
        text = code.Lines(1, code.CountOfLines)
        case.same(text.count("IsLocked = True"), 1, "the line replaced")
        code.DeleteLines(1, code.CountOfLines)
        code.AddFromString(text.replace("IsLocked = True", "IsLocked = False"))
        result = case.app.Run(f"'{copy.Name}'!svcTransfer.CopyIntoTable", case.ws.Range("A1:C4"), table, 1, 1,
                              [0, 2, 3], [REPLACE] * 3, ", ", False)
        refused(case, table, before, result, "Excel refused a value")
        case.same((case.app.ScreenUpdating, case.app.Calculation), (True, -4105), "Excel's state")

    finally:
        copy.Close(False)


def long_texts(case):
    table = make_table(case, PEOPLE)
    before = content(table)
    case.put("A1", PAYMENTS[:2])
    case.ws.Range("C2").Value = "a" * 8192
    refused(case, table, before, transfer(case, None, table, modes=(JOIN,) * 3), "C2", "8192")
    done, message = transfer(case, None, table)
    case.same((done, len(table.DataBodyRange.Cells(1, 3).Value)), (True, 8192), message)
    case.run("coreUndo.UndoLast")
    case.same(content(table), before, "after Ctrl+Z")

    table.DataBodyRange.Cells(2, 3).Value = "b" * 9000
    result = transfer(case, PAYMENTS, table)
    case.same((result[0], "could not be read" in result[1], table.DataBodyRange.Cells(1, 2).Value), (False, True, 10),
              result[1])


def source_is_the_table(case):
    table = make_table(case, PEOPLE, address="A1")
    done, message = case.run("svcTransfer.CopyIntoTable", table.Range, table, 1, 1, [0, 0, 2], [REPLACE] * 3, ", ", False)
    case.same((done, table.DataBodyRange.Cells(2, 3).Value), (True, None), message)
    case.same(table.DataBodyRange.Cells(1, 3).Value, 1, "read before it is written")


def no_rows(case):
    table = make_table(case, PEOPLE)
    table.DataBodyRange.Delete()
    result = transfer(case, PAYMENTS, table)
    case.same((result[0], "no rows" in result[1]), (False, True), result[1])


def finds_the_source(case):
    table = make_table(case, PAYMENTS, address="A1", name="Payments")
    table.ShowTotals = True
    case.put("F1", PAYMENTS[:3])

    def found(address):
        return case.run("svcTransfer.SourceRange", case.ws.Range(address)).Address.replace("$", "")

    case.same(found("B3"), "A1:C4", "one cell of a table, no totals row")
    case.same(found("A2:C4"), "A1:C4", "Ctrl+A in a table")
    case.same(found("G2"), "F1:H3", "one cell of a block")
    case.same(found("F1:G2"), "F1:G2", "chosen cells")
    case.same(found("F:G"), "F1:G5", "whole columns")


def unfit_sources(case):
    make_table(case, PAYMENTS, address="A1", name="Payments")
    case.put("F1", [["Name", "name "], ["a", 1]])

    def problem(address):
        return case.run("svcTransfer.SourceProblem", case.ws.Range(address))

    case.same(problem("A1:C4"), "", "fine")
    case.same("no rows" in problem("A1:C1"), True, problem("A1:C1"))
    case.same("two columns" in problem("F1:G2"), True, problem("F1:G2"))
    case.same("header row" in problem("A3:C4"), True, problem("A3:C4"))


CASES = {f"copy_into_table/{function.__name__}": function for function in (
    replaces, mode_per_column, keeps, missing_cancels, missing_without_values, missing_skipped, long_list_is_cut,
    keys_are_exact, empty_changes_nothing, sum_needs_numbers, errors_cancel, error_not_copied_is_fine, formulas,
    undone, filtered_rows, dates_and_prices, text_stays_text, protected_sheet, failed_write_is_put_back, long_texts,
    source_is_the_table, no_rows, finds_the_source, unfit_sources)}
