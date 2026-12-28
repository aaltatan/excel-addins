from contextlib import contextmanager

DAY = 46000
NOT_AVAILABLE = -2146826246  # how pywin32 gives #N/A
HEADER = ["Amount", "Debit", "Credit", "Date", "Reference", "Description"]
AMOUNT, DEBIT_CREDIT = [1, 0, 0, 4, 5, 6], [0, 2, 3, 4, 5, 6]
SHEETS = ["Summary", "Matched", "Suggested", "Unmatched", "Skipped"]
SETTINGS = [0, 3, 5, False, 20000, 5000000]
MANUAL = -4135  # calculation

SOURCE = ["Side", "Row", "Date", "Amount", "Reference", "Description"]
DIFFERENCES = ["Amount difference", "Days difference"]


def row(amount, day=DAY, reference=None, description=None):
    return [amount, None, None, day, reference, description]


def read(t, rows, columns=AMOUNT, address=None):
    t.put("A1", [HEADER, *rows])

    return t.run("svcReconcileInput.ReadTable", t.ws.Range(address or f"A1:F{len(rows) + 1}"), columns)


def debit_credit(t):
    rows = [[None, 100, None], [None, None, 40], [None, 5, 2], [None, 0.3, 0.1], [None, 7, 7], [None, 9, "abc"]]
    message, kept, skipped, _ = read(t, [[*r, DAY, None, None] for r in rows], DEBIT_CREDIT)

    t.same(message, "", "message")
    t.same([(r[0], float(r[1])) for r in kept], [(2, 100), (3, -40), (4, 3), (5, 0.2)], "amounts")
    t.same(skipped, ((6, 0, "Zero"), (7, "abc", "Not a number")), "skipped")


def skipped_rows(t):
    rows = [row(None), row(0), row("abc"), row("=NA()"), row("'12"), row(True), row(1e20), row(0.00001), row(5)]
    message, kept, skipped, _ = read(t, rows)

    t.same(message, "", "message")
    t.same([r[0] for r in kept], [10], "kept")
    t.same(
        [(number, reason) for number, _, reason in skipped],
        [(2, "Empty"), (3, "Zero"), (4, "Not a number"), (5, "Error"), (6, "Not a number"), (7, "Not a number"),
         (8, "Too large"), (9, "Zero")],
        "reasons",
    )
    t.same([value for _, value, _ in skipped], [None, 0, "abc", NOT_AVAILABLE, "12", True, 1e20, 0], "values")


def picked_without_header(t):
    """The number that stands where the header should is shown, not lost."""
    as_header = "Read as the header"

    t.put("A1", [row(100), row(200), row(None), row(300)])
    _, kept, skipped, _ = t.run("svcReconcileInput.ReadTable", t.ws.Range("A1:F4"), AMOUNT)

    t.same([(r[0], float(r[1])) for r in kept], [(2, 200), (4, 300)], "rows")
    t.same(skipped, ((1, 100, as_header), (3, None, "Empty")), "skipped")

    # only an amount that a row could have counts; 5 stands in a column that is not chosen
    for cells, columns, expected in (
        ([5, 40, None], DEBIT_CREDIT, ((1, 40, as_header),)),
        ([5, None, 40], DEBIT_CREDIT, ((1, 40, as_header),)),
        ([5, "Debit", 40], DEBIT_CREDIT, ((1, 40, as_header),)),
        ([5, "Debit", "Credit"], DEBIT_CREDIT, None),
        ([0, 1, 1], AMOUNT, None),
        (["'100", 1, 1], AMOUNT, None),
        ([1e20, 1, 1], AMOUNT, None),
        (["=NA()", 1, 1], AMOUNT, None),
    ):
        t.put("A1", [[*cells, DAY, None, None], [1, 1, None, DAY, None, None]])

        t.same(t.run("svcReconcileInput.ReadTable", t.ws.Range("A1:F2"), columns)[2], expected, f"{cells}")

    t.put("A1", [row(100), [None] * 6])

    for address in ("A1:F1", "A1:F2"):
        t.same(t.run("svcReconcileInput.ReadTable", t.ws.Range(address), AMOUNT)[0],
               "The table holds no rows under its header.", address)


def report_without_header(t):
    for address in ("A1", "H1"):
        t.put(address, [row(100), row(200), row(300)])

    message = t.run(
        "svcReconcileReport.ReconcileRanges", t.ws.Range("A1:F3"), AMOUNT, t.ws.Range("H1:M3"), AMOUNT, SETTINGS
    )
    report = t.app.ActiveWorkbook

    t.same(message, "", "message")
    t.same(rows_of(report, "Summary")[4:6], [["Total", 2, 2, 500, 500], ["Skipped", 1, 1, None, None]], "summary")
    t.same(rows_of(report, "Skipped")[1:], [[side, 1, 100, "Read as the header"] for side in "AB"], "skipped")


def filtered(t):
    t.put("A1", [HEADER, *[row(amount) for amount in (1, 2, 3, 4)]])
    t.ws.Range("A1:F5").AutoFilter(1, ">2")

    t.same(bool(t.ws.Rows(2).Hidden), True, "hidden")

    kept = t.run("svcReconcileInput.ReadTable", t.ws.Range("A1:F5"), AMOUNT)[1]

    t.same([(r[0], float(r[1])) for r in kept], [(2, 1), (3, 2), (4, 3), (5, 4)], "rows")


def whole_column(t):
    # a formatted cell takes the used range down to row 50
    t.ws.Range("A50").NumberFormat = "0.00"
    message, kept, skipped, unread = read(t, [row(1), [None] * 6, row(3), ["", *[None] * 5]], address="A:F")

    t.same((message, [r[0] for r in kept], skipped, unread), ("", [2, 4], None, 0), "result")


def below_the_top(t):
    # nothing in column C and above row 5: the used range starts at D5
    t.put("D5", [["Amount", "Reference"], [10, "R1"], [20, "R2"]])
    kept = t.run("svcReconcileInput.ReadTable", t.ws.Range("C:E"), [2, 0, 0, 0, 3, 0])[1]

    t.same([(r[0], float(r[1]), r[2], r[3]) for r in kept], [(6, 10, None, "R1"), (7, 20, None, "R2")], "rows")


def no_rows(t):
    message = "The table holds no rows under its header."

    t.same(read(t, [])[0], message, "header only")
    t.same(read(t, [], address="A:F")[0], message, "whole columns")
    t.same(read(t, [], address="A1")[0], message, "one cell")
    t.same(read(t, [[None] * 6], address="A1:F2")[0], message, "blank row")
    t.same(read(t, [], address="J20:K30")[0], message, "outside the used range")


def one_row_one_column(t):
    message, kept, _, _ = read(t, [row(5)], [1, 0, 0, 0, 0, 0], "A1:A2")

    t.same((message, [float(r[1]) for r in kept]), ("", [5.0]), "result")


SEVERAL_AREAS = "Choose one block of cells, not several."


def several_areas(t):
    t.put("A1", [HEADER, row(1), row(2), row(3)])
    areas = t.app.Union(t.ws.Range("A1:F2"), t.ws.Range("A4:F4"))

    t.same(t.run("svcReconcileInput.ReadTable", areas, AMOUNT), (SEVERAL_AREAS, None, None, 0), "result")


def blank_header(t):
    t.put("A2", [row(100), row(200), row(300)])

    for address in ("A1:F4", "A1:F20"):
        message, kept, _, _ = t.run("svcReconcileInput.ReadTable", t.ws.Range(address), AMOUNT)

        t.same((message, [(r[0], float(r[1])) for r in kept]), ("", [(2, 100), (3, 200), (4, 300)]), address)


def unread_dates(t):
    days = [DAY, DAY + 0.5, None, "'2026-01-05", "=NA()", True, 20261223, -1, ""]
    _, kept, _, unread = read(t, [*[row(1, day) for day in days], row(None, "abc")])

    t.same([r[2] for r in kept], [DAY, DAY + 0.5, *[None] * 7], "dates")
    t.same(unread, 5, "unread")


def currency_cells(t):
    t.ws.Range("A:A").NumberFormat = "$#,##0.00"
    t.ws.Range("D:D").NumberFormat = "yyyy-mm-dd"
    _, kept, _, _ = read(t, [row(1.2345)])

    t.same((float(kept[0][1]), kept[0][2]), (1.2345, DAY), "amount and date")


def dates_of_1904(t):
    t.ws.Parent.Date1904 = True
    t.ws.Range("D:D").NumberFormat = "yyyy-mm-dd"
    _, kept, _, _ = read(t, [row(1, DAY - 1462)])

    t.same(kept[0][2], DAY, "the serial of the same day in a 1900 workbook")


# ---------------------------------------------------------------- the report


def fill(t, rows_a, rows_b):
    """Table A in A:F, table B in H:M, both from row 1."""
    t.put("A1", [HEADER, *rows_a])
    t.put("H1", [HEADER, *rows_b])

    return t.ws.Range(f"A1:F{len(rows_a) + 1}"), t.ws.Range(f"H1:M{len(rows_b) + 1}")


def reconcile(t, rows_a, rows_b, columns=AMOUNT, **changes):
    range_a, range_b = fill(t, rows_a, rows_b)
    names = ("amount", "days", "group", "opposite", "per_row", "in_all")
    settings = [changes.get(name, value) for name, value in zip(names, SETTINGS)]

    t.same(t.run("svcReconcileReport.ReconcileRanges", range_a, columns, range_b, columns, settings), "", "message")

    return t.app.ActiveWorkbook


def rows_of(report, name):
    """The sheet's cells under and with its header; pads nothing, so a lost column shows."""
    return [list(cells) for cells in report.Worksheets(name).UsedRange.Value2]


def sheets(t):
    report = reconcile(t, [row(100)], [row(100)])

    t.same([sheet.Name for sheet in report.Worksheets], SHEETS, "sheets")
    t.same(report.ActiveSheet.Name, "Summary", "active sheet")
    t.same(report.CustomDocumentProperties("ReconcilerReport").Value, 1, "property")


def matched_sheet(t):
    report = reconcile(
        t,
        [row(100, DAY, "R1", "Rent"), row(50, DAY)],
        [row(50.05, DAY + 2.5), row(100, DAY - 9, "R1")],
        amount=0.05,
    )

    t.same(
        rows_of(report, "Matched"),
        [
            ["Match", "Rule", *SOURCE, *DIFFERENCES],
            [1, "Reference", "A", 2, DAY, 100, "R1", "Rent", 0, 9],
            [1, "Reference", "B", 3, DAY - 9, 100, "R1", None, 0, 9],
            [2, "Amount and date", "A", 3, DAY, 50, None, None, -0.05, 2],
            [2, "Amount and date", "B", 2, DAY + 2.5, 50.05, None, None, -0.05, 2],
        ],
        "cells",
    )
    t.same(report.Worksheets("Matched").Range("E2").NumberFormat, "yyyy-mm-dd", "date format")
    t.same(rows_of(report, "Suggested"), [["Accept", "Suggestion", "Reason", *SOURCE, *DIFFERENCES]], "no suggestions")


def suggested_sheet(t):
    # a pair without a date, then a group whose rows lie two days before and three after
    report = reconcile(
        t, [row(7, None), row(100.02)], [row(7), row(60, DAY - 2), row(40, DAY + 3)], amount=0.02
    )
    sheet = report.Worksheets("Suggested")

    t.same(
        rows_of(report, "Suggested")[1:],
        [
            [None, 1, "No date", "A", 2, None, 7, None, None, 0, None],
            [None, 1, "No date", "B", 2, DAY, 7, None, None, 0, None],
            [None, 2, "One to many", "A", 3, DAY, 100.02, None, None, 0.02, 3],
            [None, 2, "One to many", "B", 3, DAY - 2, 60, None, None, 0.02, 3],
            [None, 2, "One to many", "B", 4, DAY + 3, 40, None, None, 0.02, 3],
        ],
        "cells",
    )

    for address in ("A2", "A6"):
        validation = sheet.Range(address).Validation

        t.same((validation.Type, validation.Formula1), (3, "Yes"), f"list in {address}")


def opposite_signs(t):
    report = reconcile(t, [row(100)], [row(-100.01)], amount=0.01, opposite=True)

    t.same([r[5] for r in rows_of(report, "Matched")[1:]], [100, -100.01], "own amounts")
    t.same([r[8] for r in rows_of(report, "Matched")[1:]], [-0.01] * 2, "difference")
    t.same(rows_of(report, "Summary")[1], ["Matched", 1, 1, 100, -100.01], "own totals")
    t.same(rows_of(report, "Summary")[11][1], "Opposite: B is compared with its signs turned", "setting")


EVEN = [row(amount) for amount in range(2, 52, 2)]  # 25 rows that never add up to an odd amount
CUT = "The search for groups was not finished: it stopped after 10 tries."
NEVER = "Not searched for groups: the tries for the whole run ran out."
DIFFERS = "Same reference, different amount"


def unmatched_notes(t):
    report = reconcile(
        t,
        # with -99, rows of A can add up to a row of B
        [row(101, DAY, "R1"), row(103), row(-99)],
        [row(1000, DAY, "R1"), *EVEN],
        per_row=10,
        in_all=10,
    )
    cells = rows_of(report, "Unmatched")

    t.same(cells[0], [*SOURCE, "Note"], "header")
    t.same(
        [*cells[1:3], cells[4]],
        [
            ["A", 2, DAY, 101, "R1", None, f"{DIFFERS}. {CUT}"],
            ["A", 3, DAY, 103, None, None, NEVER],
            ["B", 2, DAY, 1000, "R1", None, DIFFERS],
        ],
        "cells",
    )
    t.same(len(cells), 1 + 3 + 26, "rows")
    t.same(sum(r[0] == "B" and r[6] == NEVER for r in cells), 25, "rows of B not searched")

    t.same(rows_of(report, "Summary")[17:19],
           [["Search for groups not finished", 1, 0, None, None], ["Not searched for groups", 1, 25, None, None]],
           "counts")


def suggested_warnings(t):
    # the search for A 2 finds 100 + 1, then runs out of tries
    report = reconcile(t, [row(101)], [row(100), row(1), *EVEN], per_row=40)
    reasons = {(r[3], r[4]): r[2] for r in rows_of(report, "Suggested")[1:]}

    t.same(rows_of(report, "Summary")[17][1:3], [1, 0], "count")
    t.same(
        reasons[("A", 2)], "One to many. The search for groups was not finished: it stopped after 40 tries.", "warned"
    )
    t.same(reasons[("B", 3)], "One to many", "not warned")


def summary_sheet(t):
    # A 2 has two candidates, so it is in two suggestions and counts once
    report = reconcile(
        t,
        [row(100), row(30, DAY, "R1"), row(9, "'soon"), row(None, DAY)],
        [row(100), row(100, DAY + 1), row(30, DAY, "R1"), row("abc"), row(0)],
    )

    t.same(
        rows_of(report, "Summary"),
        [
            ["Category", "Rows in A", "Rows in B", "Total of A", "Total of B"],
            ["Matched", 1, 1, 30, 30],
            ["Suggested", 1, 2, 100, 200],
            ["Unmatched", 1, 0, 9, 0],
            ["Total", 3, 3, 139, 230],
            ["Skipped", 1, 2, None, None],
            [None] * 5,
            ["Setting", "Value", None, None, None],
            ["Amount tolerance", 0, None, None, None],
            ["Date tolerance (days)", 3, None, None, None],
            ["Largest group (rows)", 5, None, None, None],
            ["Signs", "Same", None, None, None],
            ["Group tries per row", 20000, None, None, None],
            ["Group tries in all", 5000000, None, None, None],
            [None] * 5,
            ["Warning", "Rows in A", "Rows in B", None, None],
            ["Dates that could not be read", 1, 0, None, None],
            ["Search for groups not finished", 0, 0, None, None],
            ["Not searched for groups", 0, 0, None, None],
        ],
        "cells",
    )


def skipped_sheet(t):
    report = reconcile(t, [row(1), row("=NA()"), row("'=1+1")], [row(1), row(0), row(None)])

    t.same(
        rows_of(report, "Skipped"),
        [
            ["Side", "Row", "Value", "Reason"],
            ["A", 3, NOT_AVAILABLE, "Error"],
            ["A", 4, "=1+1", "Not a number"],
            ["B", 3, 0, "Zero"],
            ["B", 4, None, "Empty"],
        ],
        "cells",
    )


def nothing_to_match(t):
    report = reconcile(t, [row("abc")], [row(0)])

    t.same([len(rows_of(report, name)) for name in SHEETS[1:]], [1, 1, 1, 3], "rows")


def text_stays_text(t):
    texts = ["=1+1", "+5", "'quoted", "007", "1-2", "TRUE", "two\nlines", "x" * 32766, "@a", "-", "1e5"]
    references = ["007", "=2", "'9", "1/2", "+1", "-3", "FALSE", "12%", "@b", "'", "3E1"]
    rows = [
        row(number, DAY, "'" + reference, "'" + text)
        for number, (reference, text) in enumerate(zip(references, texts), 1)
    ]
    # matched, suggested (tie), unmatched: every sheet with text columns
    report = reconcile(t, rows, [*rows, *rows[3:5], row(500, DAY, "'=5", "'=6")])

    t.same([len(rows_of(report, name)) > 1 for name in SHEETS[1:4]], [True] * 3, "kinds")

    for name in SHEETS[1:4]:
        sheet = report.Worksheets(name)
        cells = rows_of(report, name)
        reference, description = cells[0].index("Reference"), cells[0].index("Description")

        t.same(sheet.UsedRange.HasFormula, False, f"{name}, formulas")

        for number, cell in enumerate(cells[1:], 2):
            amount = cell[cells[0].index("Amount")]
            wanted = ("=5", "=6") if amount == 500 else (references[int(amount) - 1], texts[int(amount) - 1])

            t.same((cell[reference], cell[description]) == wanted, True, f"{name}, row {number}, amount {amount}")


def numbers_as_references(t):
    report = reconcile(t, [row(1, DAY, 123456789012, 7)], [row(1, DAY, "'123456789012", "=NA()")])

    t.same(
        [r[6:8] for r in rows_of(report, "Matched")[1:]],
        [["123456789012", "7"], ["123456789012", NOT_AVAILABLE]],
        "cells",
    )


def source_untouched(t):
    rows_a, rows_b = [row("=50+50", "=46000", "'007"), row(3)], [row(100, DAY, "R"), row("=NA()")]
    fill(t, rows_a, rows_b)
    before = t.ws.Range("A1:M3").Formula
    formats = [cell.NumberFormat for cell in t.ws.Range("A1:M3").Cells]
    source = t.ws.Parent
    source.Saved = True

    # copy mode: an insert or a paste would bring this into the report
    t.ws.Range("A1:F1").Copy()
    report = reconcile_ranges_only(t)

    t.same(t.ws.Range("A1:M3").Formula, before, "formulas")
    t.same([cell.NumberFormat for cell in t.ws.Range("A1:M3").Cells], formats, "formats")
    t.same((source.Saved, source.Worksheets.Count, t.ws.UsedRange.Address), (True, 1, "$A$1:$M$3"), "source")
    t.same(report.Name != source.Name, True, "a new workbook")


def reconcile_ranges_only(t):
    message = t.run(
        "svcReconcileReport.ReconcileRanges", t.ws.Range("A1:F3"), AMOUNT, t.ws.Range("H1:M3"), AMOUNT, SETTINGS
    )

    t.same(message, "", "message")

    return t.app.ActiveWorkbook


def totals(t):
    rows_a = [row(0.1), row(0.2), row(-7.25), row(1000.5), row("abc"), row(1 / 3)]
    rows_b = [row(0.3), row(1000.5), row(1000.5), row(None)]
    summary = rows_of(reconcile(t, rows_a, rows_b), "Summary")

    for column, address in ((3, "A2:A7"), (4, "H2:H5")):
        expected = t.app.WorksheetFunction.Sum(t.ws.Range(address))

        t.same(abs(summary[4][column] - expected) < 0.00005, True, f"total in column {column}")
        t.same(round(sum(r[column] for r in summary[1:4]), 4), summary[4][column], f"categories in column {column}")


def totals_debit_credit(t):
    # 1/3 has more decimals than an amount can hold; 9 stands beside a text, so its row is skipped
    rows = [[None, 1 / 3, 1 / 6], [None, 100, None], [None, None, 40], [None, 9, "abc"]]
    rows = [[*cells, DAY, None, None] for cells in rows]
    summary = rows_of(reconcile(t, rows, rows, DEBIT_CREDIT), "Summary")

    t.same(summary[4], ["Total", 3, 3, 60.1666, 60.1666], "totals")


def totals_past_15_digits(t):
    # a cell holds 15 digits, their sum in Currency has 18
    rows = [row(300000000000000), row(0.1234), row(0.0001)]
    report = reconcile(t, rows, rows)

    t.same(rows_of(report, "Summary")[4][:3], ["Total", 3, 3], "rows")
    t.same(report.Worksheets("Summary").Range("E5").NumberFormat, "#,##0.00##", "format")


def blank_headers(t):
    """Two tables of 100, 200 and 300 whose header cells are blank, with nothing above them."""
    for address in ("A2", "H2"):
        t.put(address, [row(100), row(200), row(300)])

    return t.ws.Range("A1:F4"), t.ws.Range("H1:M4")


def totals_under_a_blank_header(t):
    range_a, range_b = blank_headers(t)
    message = t.run("svcReconcileReport.ReconcileRanges", range_a, AMOUNT, range_b, AMOUNT, SETTINGS)

    t.same(message, "", "message")
    t.same(rows_of(t.app.ActiveWorkbook, "Summary")[4], ["Total", 3, 3, 600, 600], "totals")


def totals_of_whole_columns(t):
    # the used range starts at row 5, and a header that is a number is no amount
    for address in ("A5", "H5"):
        t.put(address, [[2024, *HEADER[1:]], row(100), row(200)])

    message = t.run(
        "svcReconcileReport.ReconcileRanges", t.ws.Range("A:F"), AMOUNT, t.ws.Range("H:M"), AMOUNT, SETTINGS
    )

    t.same(message, "", "message")
    t.same(rows_of(t.app.ActiveWorkbook, "Summary")[4], ["Total", 2, 2, 300, 300], "totals")
    t.same([r[3] for r in rows_of(t.app.ActiveWorkbook, "Matched")[1:]], [6, 6, 7, 7], "source rows")


def refuses(t):
    good, bad = fill(t, [row(1)], [])
    books = t.app.Workbooks.Count

    def message(range_a, range_b, settings=SETTINGS):
        return t.run("svcReconcileReport.ReconcileRanges", range_a, AMOUNT, range_b, AMOUNT, settings)

    t.same(message(good, bad), "Table B: The table holds no rows under its header.", "B")
    t.same(message(bad, good), "Table A: The table holds no rows under its header.", "A")

    several = t.app.Union(good, t.ws.Range("A4:F4"))

    t.same(message(several, good), f"Table A: {SEVERAL_AREAS}", "A, several areas")
    t.same(message(good, several), f"Table B: {SEVERAL_AREAS}", "B, several areas")
    t.same(message(good, good, ["abc", *SETTINGS[1:]]), "Type mismatch", "settings")
    t.same(t.app.Workbooks.Count, books, "workbooks")


# ---------------------------------------------------------------- failures and Excel's state

PROBE = """
Public Function Probe(ByVal rangeA As Range, ByVal rangeB As Range, ByVal columns As Variant, _
                      ByVal settings As Variant) As Variant

    Dim message As String

    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = True
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "mine"

    message = svcReconcileReport.ReconcileRanges(rangeA, columns, rangeB, columns, settings)

    Probe = Array(message, Application.EnableCancelKey, Application.ScreenUpdating, Application.EnableEvents, _
                  Application.Calculation, Application.StatusBar)

    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

End Function
"""


@contextmanager
def changed_copy(t, code=PROBE, settings=(AMOUNT, SETTINGS)):
    """probe(*arguments, change=(module, line, new line)): runs Probe in a copy of the add-in with that line changed for one run."""
    path = t.tmp / "Changed.xlam"
    t.app.Workbooks(t.addin_name).SaveCopyAs(str(path))
    copy = t.app.Workbooks.Open(str(path))

    def probe(*arguments, change=None):
        if change:
            module, old, new = change
            lines = copy.VBProject.VBComponents(module).CodeModule
            # the VBA editor gives a name one spelling, upper and lower case, in the whole project
            number = next(
                n for n in range(1, lines.CountOfLines + 1) if lines.Lines(n, 1).strip().lower() == old.lower()
            )
            line = lines.Lines(number, 1)
            lines.ReplaceLine(number, new)

        try:
            return t.app.Run(f"'{copy.Name}'!Probe", *arguments, *settings)

        finally:
            if change:
                lines.ReplaceLine(number, line)

    try:
        copy.VBProject.VBComponents.Add(1).CodeModule.AddFromString(code)

        yield probe

    finally:
        t.app.EnableEvents = False
        copy.Close(False)


def failures(t):
    range_a, range_b = fill(t, [row(100), row(5)], [row(100), row(8)])
    no_rows_in = t.ws.Range("P1:U5")
    source = t.ws.Parent
    state = (2, False, True, MANUAL, "mine")

    with changed_copy(t) as probe:
        source.Activate()
        books = t.app.Workbooks.Count

        def failed(message, label, *ranges, change=None):
            t.same(probe(*(ranges or (range_a, range_b)), change=change), (message, *state), label)
            t.same((t.app.Workbooks.Count, t.app.ActiveWorkbook.Name), (books, source.Name), f"{label}, workbooks")

        failed("Table B: The table holds no rows under its header.", "no rows", range_a, no_rows_in)
        failed("Stopped with Esc.", "esc", change=("svcReconcile", "Set results = New Collection", "Err.Raise 18"))
        failed(
            "Side B, row 3 is missing from the results.", "row lost",
            change=("svcReconcile", 'AddUnmatchedSide tableB, "B", referencesA, results', ""),
        )
        failed(
            "Side A: the report adds up to 100, the source cells to 105. No report was made.", "row never read",
            change=("svcReconcileInput", "For rowIndex = 2 To rowCount",
                    "For rowIndex = 2 To rowCount + (source.Column = 1)"),
        )
        # a real Esc must not break the run off halfway, with events off
        failed(
            "key 0", "cancel key during the run",
            change=("svcReconcile", "AddUnmatched tableA, tableB, results",
                    'Err.Raise 5, , "key " & Application.EnableCancelKey'),
        )
        failed(
            "The report could not be made: halfway", "writing fails",
            change=("svcReconcileReport", "reportSheet.Name = sheetName",
                    'If sheetName = "Unmatched" Then Err.Raise 5, , "halfway" Else reportSheet.Name = sheetName'),
        )

        t.same(probe(range_a, range_b), ("", *state), "finished")
        t.same(t.app.Workbooks.Count, books + 1, "finished, workbooks")


def wrong_header_row(t):
    """The total finds the rows by itself: it notices a reader that takes the first used row as the header."""
    ranges = blank_headers(t)

    with changed_copy(t) as probe:
        t.same(probe(*ranges)[0], "", "unchanged")
        t.same(
            probe(*ranges, change=("svcReconcileInput", "firstRow = source.Row", "firstRow = sheet.UsedRange.Row"))[0],
            "Side A: the report adds up to 500, the source cells to 600. No report was made.",
            "changed",
        )


CASES = {
    "read/debit credit": debit_credit,
    "read/skipped": skipped_rows,
    "read/picked without header": picked_without_header,
    "read/filtered": filtered,
    "read/whole column": whole_column,
    "read/below the top": below_the_top,
    "read/no rows": no_rows,
    "read/one row, one column": one_row_one_column,
    "read/several areas": several_areas,
    "read/blank header": blank_header,
    "read/unread dates": unread_dates,
    "read/currency cells": currency_cells,
    "read/dates of 1904": dates_of_1904,
    "report/sheets": sheets,
    "report/matched": matched_sheet,
    "report/suggested": suggested_sheet,
    "report/opposite signs": opposite_signs,
    "report/unmatched notes": unmatched_notes,
    "report/suggested warnings": suggested_warnings,
    "report/summary": summary_sheet,
    "report/skipped": skipped_sheet,
    "report/nothing to match": nothing_to_match,
    "report/text stays text": text_stays_text,
    "report/numbers as references": numbers_as_references,
    "report/source untouched": source_untouched,
    "report/totals": totals,
    "report/totals of debit and credit": totals_debit_credit,
    "report/totals past 15 digits": totals_past_15_digits,
    "report/totals under a blank header": totals_under_a_blank_header,
    "report/totals of whole columns": totals_of_whole_columns,
    "report/picked without header": report_without_header,
    "report/refuses": refuses,
    "report/failures": failures,
    "report/wrong header row": wrong_header_row,
}
