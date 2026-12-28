import math
import runpy
from pathlib import Path

REPORT = runpy.run_path(str(Path(__file__).with_name("report.py")))
DAY, EVEN, MANUAL, SHEETS = (REPORT[name] for name in ("DAY", "EVEN", "MANUAL", "SHEETS"))
changed_copy, reconcile, row, rows_of = (REPORT[name] for name in ("changed_copy", "reconcile", "row", "rows_of"))

HIGHLIGHT = 13431551
NO_FILL = -4142
BY_USER = "Accepted by user"
UNCHANGED = "Nothing was changed."
LAST_CELL = "P60"  # beyond every sheet of these reports


def rivals_report(t):
    """A 2 is suggested with B 2 (number 1) and with B 3 (number 2)."""
    return reconcile(t, [row(100, DAY, None, "a")], [row(100, DAY, None, "b"), row(100, DAY + 1, "'007", "'=c")])


def two_pairs(t):
    """Number 1 is the match of A 4 and B 4; suggested are 2, A 2 with B 2, and 3, A 3 with B 3."""
    return reconcile(
        t, [row(7, None), row(8, None), row(30, DAY, "R")], [row(7, None), row(8, None), row(30, DAY, "R")]
    )


def rows_with(report, number):
    """The rows of the sheet that hold this suggestion."""
    return [n for n, cells in enumerate(rows_of(report, "Suggested"), 1) if cells[1] == number]


def accept(report, number, text="Yes", place=0):
    report.Worksheets("Suggested").Cells(rows_with(report, number)[place], 1).Value = text


def decide(t, report, expected="", label="message"):
    t.same(t.run("svcReconcileDecisions.ApplyDecisions", report), expected, label)

    if expected == "":
        every_row_once(t, report, label)


def every_row_once(t, report, label):
    """Every row of the two source tables is in one place, with its amount, and Summary counts it there."""
    source = {
        (side, number): amount
        for side, column in (("A", 0), ("B", 7))
        for number, amount in enumerate([cells[column] for cells in t.ws.Range("A1:H60").Value2], 1)
        if isinstance(amount, float) and amount
    }
    found = []

    for name, summary in zip(SHEETS[1:4], rows_of(report, "Summary")[1:4]):
        cells = rows_of(report, name)
        side = cells[0].index("Side")
        held = [((r[side], r[side + 1]), r[side + 3]) for r in cells[1:] if r[side] is not None]

        # a row in several suggestions counts once
        held = list(dict(held).items()) if name == "Suggested" else held
        found += held

        for column, letter in enumerate("AB", 1):
            amounts = [amount for key, amount in held if key[0] == letter]

            t.same(summary[column], len(amounts), f"{label}: {name}, rows of {letter}")
            t.same(math.isclose(summary[column + 2], math.fsum(amounts), rel_tol=1e-14, abs_tol=0.00005), True,
                   f"{label}: {name}, total of {letter}")

    t.same(sorted(key for key, _ in found), sorted(source), f"{label}: every source row once")
    t.same([key for key, amount in found if abs(amount - source.get(key, 0)) > 0.0001], [], f"{label}: amounts")

    totals = rows_of(report, "Summary")[4]

    for column, letter in enumerate("AB", 1):
        amounts = [amount for key, amount in source.items() if key[0] == letter]

        t.same(totals[column], len(amounts), f"{label}: all rows of {letter}")
        t.same(math.isclose(totals[column + 2], math.fsum(amounts), rel_tol=1e-14, abs_tol=0.00005), True,
               f"{label}: whole total of {letter}")


def contents(report):
    return [report.Worksheets(name).Range(f"A1:{LAST_CELL}").Formula for name in SHEETS]


def places(report, name, columns):
    return sorted([tuple(cells[column] for column in columns) for cells in rows_of(report, name)[1:]], key=str)


def rivals_applied(t, report):
    t.same(
        places(report, "Matched", range(10)),
        [
            (1, BY_USER, "A", 2, DAY, 100, None, "a", 0, 0),
            (1, BY_USER, "B", 2, DAY, 100, None, "b", 0, 0),
        ],
        "matched",
    )
    t.same(rows_of(report, "Unmatched")[1:], [["B", 3, DAY + 1, 100, "007", "=c", None]], "unmatched")
    t.same(len(rows_of(report, "Suggested")), 1, "suggested")
    t.same(
        [cells[:5] for cells in rows_of(report, "Summary")[1:5]],
        [["Matched", 1, 1, 100, 100], ["Suggested", 0, 0, 0, 0], ["Unmatched", 0, 1, 0, 100], ["Total", 1, 2, 100, 200]],
        "summary",
    )


def moves(t):
    # a match, a group with a difference and another suggestion, accepted on the last row of the group
    report = reconcile(
        t,
        [row(30, DAY, "R"), row(7, None), row(100.02)],
        [row(30, DAY, "R"), row(7, None), row(60, DAY - 2, "'007", "''quoted"), row(40, DAY + 3, "'=1", "'+2")],
        amount=0.02,
    )
    accept(report, 3, "  yES ", 2)
    decide(t, report)

    t.same(
        rows_of(report, "Matched")[1:],
        [
            [1, "Reference", "A", 2, DAY, 30, "R", None, 0, 0],
            [1, "Reference", "B", 2, DAY, 30, "R", None, 0, 0],
            [3, BY_USER, "A", 4, DAY, 100.02, None, None, 0.02, 3],
            [3, BY_USER, "B", 4, DAY - 2, 60, "007", "'quoted", 0.02, 3],
            [3, BY_USER, "B", 5, DAY + 3, 40, "=1", "+2", 0.02, 3],
        ],
        "matched",
    )
    t.same(places(report, "Suggested", (1, 3, 4)), [(2, "A", 3), (2, "B", 3)], "suggested")
    t.same(len(rows_of(report, "Unmatched")), 1, "unmatched")

    sheet = report.Worksheets("Matched")

    t.same([sheet.Range(address).NumberFormat for address in ("E6", "F6", "G6")], ["yyyy-mm-dd", "#,##0.00##", "@"],
           "formats")
    t.same("#" in sheet.Range("E6").Text + sheet.Range("F6").Text, False, "wide enough")
    t.same(sheet.UsedRange.HasFormula, False, "formulas")


def rivals(t):
    report = rivals_report(t)
    accept(report, 1)
    decide(t, report)
    rivals_applied(t, report)

    # both sheets were only as wide as their headers
    shown = [report.Worksheets(name).Range(address).Text for name, address in
             (("Matched", "E2"), ("Matched", "F2"), ("Unmatched", "C2"), ("Unmatched", "D2"))]
    t.same([text for text in shown if "#" in text], [], "wide enough")


def dropped_together(t):
    """B 4 is only in the numbers 2 and 3, and both go when 1 is accepted."""
    report = reconcile(t, [row(10)], [row(5), row(5), row(5)])

    t.same(places(report, "Suggested", (1, 3, 4)),
           [(1, "A", 2), (1, "B", 2), (1, "B", 3), (2, "A", 2), (2, "B", 2), (2, "B", 4), (3, "A", 2), (3, "B", 3),
            (3, "B", 4)], "before")

    accept(report, 1)
    decide(t, report)

    t.same(places(report, "Unmatched", (0, 1)), [("B", 4)], "unmatched")
    t.same(len(rows_of(report, "Suggested")), 1, "suggested")


def rival_keeps_others(t):
    # 1: A 2 - B 2, 2: A 2 - B 3, 3: A 3 - B 2, 4: A 3 - B 3
    report = reconcile(t, [row(100), row(100)], [row(100), row(100)])

    t.same(places(report, "Suggested", (1, 3, 4)),
           [(1, "A", 2), (1, "B", 2), (2, "A", 2), (2, "B", 3), (3, "A", 3), (3, "B", 2), (4, "A", 3), (4, "B", 3)],
           "before")

    accept(report, 1)
    accept(report, 4, "later")
    decide(t, report)

    t.same(places(report, "Matched", (0, 2, 3)), [(1, "A", 2), (1, "B", 2)], "matched")
    t.same(places(report, "Suggested", (0, 1, 3, 4)), [("later", 4, "A", 3), (None, 4, "B", 3)], "suggested")
    t.same(len(rows_of(report, "Unmatched")), 1, "unmatched")

    # the user goes on later
    accept(report, 4)
    decide(t, report, label="second run")

    t.same(places(report, "Matched", (0, 2, 3)), [(1, "A", 2), (1, "B", 2), (4, "A", 3), (4, "B", 3)], "second run")
    t.same(rows_of(report, "Summary")[1:5],
           [["Matched", 2, 2, 200, 200], ["Suggested", 0, 0, 0, 0], ["Unmatched", 0, 0, 0, 0], ["Total", 2, 2, 200, 200]],
           "summary")
    decide(t, report, "Type Yes in the Accept column first.", "third run")


def fills(report):
    sheet = report.Worksheets("Suggested")

    return [sheet.Range(f"A{n}:K{n}").Interior.Color if sheet.Range(f"A{n}").Interior.Pattern != NO_FILL else None
            for n in range(1, len(rows_of(report, "Suggested")) + 1)]


def conflict(t):
    report = reconcile(
        t, [row(100), row(7, None), row(50)], [row(100), row(100, DAY + 1), row(7, None), row(50), row(50, DAY + 1)]
    )
    sheet = report.Worksheets("Suggested")
    pairs = {number: rows_with(report, number) for number in (1, 2, 3, 4, 5)}
    owner = {(r[3], r[4]): int(r[1]) for r in rows_of(report, "Suggested")[1:] if r[3] == "B"}
    first, second, lone, third, fourth = (owner[("B", n)] for n in (2, 3, 4, 5, 6))

    def highlighted(*numbers):
        marked = [n for number in numbers for n in pairs[number]]

        return [HIGHLIGHT if n in marked else None for n in range(1, 12)]

    for number in (first, second, lone):
        accept(report, number)

    # the rows are highlighted under a filter too
    sheet.Range("A1:K11").AutoFilter(4, "A")
    before = contents(report)
    message = (f"These accepted suggestions share a row: {first}, {second}. Their rows are highlighted: leave Yes on "
               f"one of those that share a row. {UNCHANGED}")
    decide(t, report, message)
    t.same(contents(report), before, "contents")
    t.same(fills(report), highlighted(first, second), "highlight")
    t.same(sheet.FilterMode, True, "still filtered")

    # another conflict takes over the highlight
    accept(report, second, None)
    accept(report, third)
    accept(report, fourth)
    decide(t, report, message.replace(f"{first}, {second}", f"{third}, {fourth}"), "other conflict")
    t.same(fills(report), highlighted(third, fourth), "other highlight")

    # nobody decides on them: they stay, without the highlight
    accept(report, third, None)
    accept(report, fourth, None)
    decide(t, report, label="success")
    t.same(fills(report), [None] * 5, "highlight gone")
    t.same(len(places(report, "Matched", (0,))), 4, "matched rows")


def sort(block, column, order=1):
    # not Range.Sort: late-bound pywin32 loses its header argument
    sorting = block.Worksheet.Sort
    sorting.SortFields.Clear()
    sorting.SortFields.Add(block.Worksheet.Range(f"{column}1"), 0, order)
    sorting.SetRange(block)
    sorting.Header = 1
    sorting.Apply()


def sorted_and_filtered(t):
    report = rivals_report(t)
    sheet = report.Worksheets("Suggested")
    accept(report, 1)

    # the amounts are all the same, so the description is what parts the rows of one number
    sort(sheet.Range("A1:K5"), "G")
    sort(sheet.Range("A1:K5"), "I")
    sheet.Range("A1:K5").AutoFilter(4, "B")
    t.same([r[1] for r in rows_of(report, "Suggested")[1:]] != [1, 1, 2, 2], True, "sorted")

    # Matched and Unmatched hold only their headers
    for name in ("Matched", "Unmatched"):
        report.Worksheets(name).Range("A1:G1").AutoFilter(1, "nothing")

    decide(t, report)
    rivals_applied(t, report)

    for name in SHEETS:
        used = report.Worksheets(name).UsedRange

        t.same((report.Worksheets(name).FilterMode, used.EntireRow.Hidden), (False, False), f"{name}, hidden")


def filtered_targets(t):
    """Filters that hide rows of all three sheets."""
    report = reconcile(
        t, [row(30, DAY, "R"), row(100), row(5)], [row(30, DAY, "R"), row(100), row(100, DAY + 1), row(9)]
    )

    accept(report, 2)
    report.Worksheets("Matched").Range("A1:J3").AutoFilter(3, "A")
    report.Worksheets("Unmatched").Range("A1:G3").AutoFilter(1, "A")
    report.Worksheets("Suggested").Range("A1:K5").AutoFilter(4, "A")
    decide(t, report)

    t.same(places(report, "Matched", (0, 2, 3, 5)), [(1, "A", 2, 30), (1, "B", 2, 30), (2, "A", 3, 100), (2, "B", 3, 100)],
           "matched")
    t.same(places(report, "Unmatched", (0, 1, 3)), [("A", 4, 5), ("B", 4, 100), ("B", 5, 9)], "unmatched")


def advanced_filter(t):
    report = rivals_report(t)
    sheet = report.Worksheets("Suggested")
    accept(report, 1)
    sheet.Range("N1:N2").Value = [["Side"], ["B"]]
    sheet.Range("A1:K5").AdvancedFilter(1, sheet.Range("N1:N2"))

    t.same((sheet.FilterMode, sheet.Rows(2).Hidden), (True, True), "filtered")

    decide(t, report)
    t.same((sheet.FilterMode, sheet.UsedRange.EntireRow.Hidden), (False, False), "hidden")


def tables(t):
    """Excel can refuse a delete beside a table, and a table grows with the rows under it: none is accepted."""
    report = two_pairs(t)
    accept(report, 2)
    sheet = report.Worksheets("Suggested")
    path = str(t.tmp / "tables.xlsx")

    # over the report's cells, and beside them
    for name, address in (("Summary", "G1:H6"), ("Matched", "A1:J3"), ("Suggested", "N1:O3"), ("Unmatched", "A1:G2")):
        report.SaveCopyAs(path)
        book = t.app.Workbooks.Open(path)
        table = book.Worksheets(name).ListObjects.Add(1, book.Worksheets(name).Range(address), None, 1)
        before = contents(book)

        decide(t, book, f"{name} holds an Excel table. Convert it to a range first (Table Design > Convert to Range). "
                        f"{UNCHANGED}", name)
        t.same(contents(book), before, f"{name}, contents")
        t.same(table.Range.Address.replace("$", ""), address, f"{name}, table")
        book.Close(False)

    # doing as the message says, with a filtered table
    table = sheet.ListObjects.Add(1, sheet.Range("A1:K5"), None, 1)
    table.Range.AutoFilter(4, "A")
    table.Unlist()
    decide(t, report, label="converted")

    t.same(places(report, "Matched", (0, 2, 3)), [(1, "A", 4), (1, "B", 4), (2, "A", 2), (2, "B", 2)], "matched")
    t.same(places(report, "Suggested", (1, 3, 4)), [(3, "A", 3), (3, "B", 3)], "suggested")
    t.same(sheet.UsedRange.EntireRow.Hidden, False, "hidden")


def merged_outside(t):
    """The user's own columns may hold merged cells, also beside rows that go."""
    report = two_pairs(t)
    accept(report, 2)

    for name, address in (("Summary", "G1:H4"), ("Matched", "K3:L5"), ("Suggested", "L2:M4"), ("Unmatched", "H1:H4")):
        report.Worksheets(name).Range(address).Merge()

    decide(t, report)
    t.same(places(report, "Matched", (0, 2, 3)), [(1, "A", 4), (1, "B", 4), (2, "A", 2), (2, "B", 2)], "matched")


def none(t):
    report = rivals_report(t)
    before = contents(report)
    report.Saved = True

    decide(t, report, "Type Yes in the Accept column first.", "nothing typed")
    t.same(report.Saved, True, "not marked as changed")

    for text in ("No", "Yes!", "Y", True, 1, "=NA()"):
        accept(report, 1, text)
        decide(t, report, "Type Yes in the Accept column first.", f"{text!r}")

    accept(report, 1, None)
    t.same(contents(report), before, "contents")


def reopened(t):
    report = rivals_report(t)
    accept(report, 1)
    path = str(t.tmp / "report.xlsx")
    report.SaveAs(path, 51)
    report.Close(False)
    report = t.app.Workbooks.Open(path)

    t.same(t.run("svcReconcileDecisions.IsReport", report), True, "is a report")
    t.same(t.run("svcReconcileDecisions.IsReport", t.ws.Parent), False, "any other workbook")
    decide(t, t.ws.Parent, "This workbook is not a report of Reconciler.", "any other workbook")
    decide(t, report)
    rivals_applied(t, report)


def totals(t):
    rows_a = [row(0.1), row(1000.5), row(-7.25), row(30, DAY, "R"), row(1 / 3)]
    rows_b = [row(1000.5), row(1000.5), row(0.2), row(30, DAY, "R"), row(60), row(-60)]
    report = reconcile(t, rows_a, rows_b)
    before = rows_of(report, "Summary")
    accept(report, 2)
    decide(t, report)
    summary = rows_of(report, "Summary")

    t.same(summary[4:], before[4:], "total and the rest")

    for line, name in enumerate(SHEETS[1:4], 1):
        cells = rows_of(report, name)
        side, amount = cells[0].index("Side"), cells[0].index("Amount")

        for column, letter in enumerate("AB", 1):
            amounts = [r[amount] for r in cells[1:] if r[side] == letter]

            t.same((summary[line][column], round(summary[line][column + 2], 4)), (len(amounts), round(sum(amounts), 4)),
                   f"{name}, {letter}")


def past_15_digits(t):
    # the totals have 18 digits, a cell holds fewer
    amounts = [row(300000000000000), row(0.1234), row(0.0001), row(5)]
    report = reconcile(t, amounts, [*amounts, row(5, DAY + 1)])
    accept(report, rows_of(report, "Suggested")[1][1])
    before = rows_of(report, "Summary")[4]
    decide(t, report)

    t.same(rows_of(report, "Summary")[4], before, "total")


def warnings(t):
    # B 2 is two groups of A; the search for the rows of A, which nothing adds up to, stopped early
    report = reconcile(t, [row(60.5), row(39.5), row(70.5), row(29.5)], [row(100), *EVEN], per_row=40)
    suggested = rows_of(report, "Suggested")[1:]
    accepted = suggested[0][1]
    warned = {r[4]: r[2].removeprefix("Many to one. ") for r in suggested if r[3] == "A" and r[1] != accepted}

    t.same(len(warned), 2, "rows of the other group")
    t.same(any("not finished" in note for note in warned.values()), True, "warned")

    accept(report, accepted)
    decide(t, report)

    t.same({r[1]: r[6] or "Many to one" for r in rows_of(report, "Unmatched")[1:] if r[0] == "A"}, warned, "notes")


def notes_stay(t):
    """The notes of rows that were Unmatched before, and a number read as the header, are left as they are."""
    report = reconcile(t, [row(100)] * 2, [row(100)] * 5)
    before = rows_of(report, "Unmatched")

    t.same(["closest three" in cells[6] for cells in before[1:]], [True, True], "notes")

    accept(report, 1)
    decide(t, report)

    t.same(rows_of(report, "Unmatched"), before, "unmatched")

    for address in ("A1", "H1"):
        t.put(address, [row(5, None), row(7, None)])

    ranges = t.ws.Range("A1:F2"), t.ws.Range("H1:M2")
    columns, settings = REPORT["AMOUNT"], REPORT["SETTINGS"]
    t.same(t.run("svcReconcileReport.ReconcileRanges", ranges[0], columns, ranges[1], columns, settings), "", "message")
    report = t.app.ActiveWorkbook
    skipped = rows_of(report, "Skipped")

    accept(report, 1)
    t.same(t.run("svcReconcileDecisions.ApplyDecisions", report), "", "header skipped")
    t.same(rows_of(report, "Skipped"), skipped, "skipped")
    t.same(rows_of(report, "Summary")[4:6], [["Total", 1, 1, 7, 7], ["Skipped", 1, 1, None, None]], "summary")


def users_additions(t):
    """Fills, notes beside the rows and the active sheet stay as they are."""
    report = two_pairs(t)
    suggested, matched = report.Worksheets("Suggested"), report.Worksheets("Matched")
    suggested.Range("L1").Value = "Mine"
    matched.Range("L2").Value = "about the match"
    matched.Range("L5").Value = "below"
    rows = {number: rows_with(report, number) for number in (2, 3)}

    for number in (2, 3):
        for n in rows[number]:
            suggested.Cells(n, 12).Value = f"about {number}"

    suggested.Range(f"A{rows[3][0]}:L{rows[3][0]}").Interior.Color = 255
    suggested.Range(f"B{rows[3][1]}").Interior.Color = HIGHLIGHT
    accept(report, 2)
    report.Worksheets("Skipped").Activate()
    t.app.EnableEvents = True
    decide(t, report)

    t.same((t.app.EnableEvents, t.app.ScreenUpdating), (True, True), "Excel's state")
    t.app.EnableEvents = False
    t.same((t.app.ActiveWorkbook.Name, report.ActiveSheet.Name), (report.Name, "Skipped"), "active")
    t.same([(r[1], r[11]) for r in rows_of(report, "Suggested")[1:]], [(3, "about 3")] * 2, "notes")
    t.same([suggested.Range(a).Interior.Color for a in ("A2", "K2", "B3")], [255, 255, HIGHLIGHT], "fills")
    t.same([matched.Range(a).Value for a in ("L2", "L5", "L6", "L7")], ["about the match", "below", None, None], "match")
    t.same([matched.Range(a).Value for a in ("A5", "A6", "A7")], [None, 2, 2], "below the user's own cells")

    # the gap is no obstacle
    accept(report, 3)
    decide(t, report, label="again")


def refuses(t):
    report = reconcile(
        t, [row(30, DAY, "R"), row(100), row(8)], [row(30, DAY, "R"), row(100), row(100, DAY + 1), row(60), row(40)]
    )
    accept(report, 2)
    path = str(t.tmp / "good.xlsx")
    report.SaveAs(path, 51)

    def refused(message, change):
        copy = str(t.tmp / "changed.xlsx")
        report.SaveCopyAs(copy)
        book = t.app.Workbooks.Open(copy)
        change({name: book.Worksheets(name) for name in SHEETS})
        before = [(sheet.Name, sheet.Range(f"A1:{LAST_CELL}").Formula) for sheet in book.Worksheets]
        decide(t, book, f"{message} {UNCHANGED}", message)
        t.same([(s.Name, s.Range(f"A1:{LAST_CELL}").Formula) for s in book.Worksheets], before, f"{message} contents")
        book.Close(False)

    def cell(name, address, value):
        return lambda sheets: setattr(sheets[name].Range(address), "Value", value)

    def deleted(name, rows):
        return lambda sheets: sheets[name].Rows(rows).Delete()

    refused("The sheet Matched is missing.", lambda sheets: sheets["Matched"].Delete())
    refused("The sheet Summary is missing.", lambda sheets: setattr(sheets["Summary"], "Name", "Sums"))
    refused('Suggested: "Reason" is not at the top of column C.', lambda sheets: sheets["Suggested"].Columns(3).Delete())
    refused('Unmatched: "Side" is not at the top of column A.', deleted("Unmatched", 1))
    refused("Suggested, row 2: there is no number in Suggestion.", cell("Suggested", "B2", None))
    refused("Suggested, row 3: there is no number in Suggestion.", cell("Suggested", "B3", "two"))
    refused("Matched, row 2: there is no number in Match.", cell("Matched", "A2", 1.5))
    refused("Matched, row 2: Row is not a row number.", cell("Matched", "D2", "'2"))
    refused("Suggested, row 2: Row is not a row number.", cell("Suggested", "E2", "=NA()"))
    refused("Suggested, row 2: Row is not a row number.", cell("Suggested", "E2", 1e10))
    refused("Suggested, row 2: Side is not A or B.", cell("Suggested", "D2", None))
    refused("Unmatched, row 2: Amount is not a number.", cell("Unmatched", "D2", "'8"))
    refused("Suggested: number 2 has rows of one side only.", deleted("Suggested", 2))
    refused("Suggested: the amounts of number 2 do not give its Amount difference.", cell("Suggested", "J3", 1))
    refused("Side A, row 3 has two amounts in Suggested.", cell("Suggested", "G2", 101))
    refused("Side A, row 4 is in the report twice.", cell("Unmatched", "A3:G3", [["A", 4, DAY, 8, None, None, None]]))
    refused("Side A, row 4 is in the report twice.", cell("Suggested", "E2", 4))
    refused("Suggested: number 2 holds a row twice.",
            lambda sheets: sheets["Suggested"].Rows(2).Copy(sheets["Suggested"].Rows(6)))
    refused("Number 1 is in both Matched and Suggested.", cell("Suggested", "B2:B3", [[1], [1]]))
    refused("Side A: the report holds 2 rows that add up to 130, Summary says 3 rows and 138.", deleted("Unmatched", 2))
    refused("Side B: the report holds 3 rows that add up to 230, Summary says 5 rows and 330.",
            lambda sheets: [sheets["Unmatched"].Rows(n).Delete() for n in (4, 3)])
    refused("Summary: the row Total is not as Reconciler wrote it.", cell("Summary", "D5", "x"))
    refused("Summary: the row Signs is not as Reconciler wrote it.", deleted("Summary", 3))
    refused("Summary: the row Signs is not as Reconciler wrote it.", cell("Summary", "B12", None))

    # in the free rows, where the accepted ones would land, and in rows that are filled
    for name, address in (("Matched", "A4:J4"), ("Matched", "F4:F5"), ("Matched", "G4:H4"), ("Matched", "J3:J4"),
                          ("Unmatched", "A5:B5"), ("Suggested", "H2:H3"), ("Summary", "B2:C2")):
        refused(f"{name} holds merged cells where the report writes. Unmerge them first.",
                lambda sheets: sheets[name].Range(address).Merge())

    refused("Unprotect the sheet Unmatched first.", lambda sheets: sheets["Unmatched"].Protect("x"))


def group_member_deleted(t):
    """The deleted row is in another suggestion too: only the difference tells."""
    report = reconcile(t, [row(10)], [row(5), row(5), row(5)])
    sheet = report.Worksheets("Suggested")
    numbers = [r[1] for r in rows_of(report, "Suggested")]
    line = numbers.index(1) + 2

    accept(report, 1)
    sheet.Rows(line).Delete()
    decide(t, report, "Suggested: the amounts of number 1 do not give its Amount difference. " + UNCHANGED)


def rejected_by_deleting(t):
    # a whole suggestion deleted by the user is no fault while its rows stand elsewhere
    report = reconcile(t, [row(100), row(100)], [row(100), row(100)])
    rows = rows_with(report, 2)
    report.Worksheets("Suggested").Rows(f"{rows[0]}:{rows[1]}").Delete()
    accept(report, 1)
    decide(t, report)

    t.same(places(report, "Suggested", (1,)), [(4,), (4,)], "left")


def opposite(t):
    report = reconcile(t, [row(100)], [row(-60), row(-40.01), row(8)], amount=0.01, opposite=True)
    accept(report, 1)
    decide(t, report)

    t.same(places(report, "Matched", (2, 5, 8)), [("A", 100, -0.01), ("B", -40.01, -0.01), ("B", -60, -0.01)], "matched")


def array_formula(t):
    """An array formula of the user over a row that goes and one that stays: Excel refuses to delete the row."""
    report = reconcile(t, [row(n, None) for n in (7, 8, 9)], [row(n, None) for n in (7, 8, 9)])
    sheet = report.Worksheets("Suggested")

    t.same([r[1] for r in rows_of(report, "Suggested")[1:]], [1, 1, 2, 2, 3, 3], "rows")

    sheet.Range("N4").Formula = "=G6+G7"
    sheet.Range("O3:O4").FormulaArray = "=G3:G4*2"
    sheet.Range("P2").Formula = "=SUM(G2:G7)"
    report.Worksheets("Skipped").Range("H1").Formula = "=SUM(Suggested!G6:G7)"
    report.Worksheets("Skipped").Range("H2").Formula = "=SUM(Matched!F1:F3)"
    report.Worksheets("Summary").Range("B2").Formula = '=COUNTIF(Matched!C:C,"A")'
    report.Worksheets("Summary").Range("B5").Formula = "=SUM(B2:B4)"
    report.Worksheets("Summary").Range("E5").Formula = "=SUM(E2:E4)"
    accept(report, 1)
    accept(report, 3)
    before = contents(report)
    failed = ("The decisions could not be applied: You can't change part of an array. The contents of the report are as "
              "they were")

    decide(t, report, f"{failed}.")
    t.same(contents(report), before, "contents")

    sheet.Range("A1:K7").AutoFilter(4, "A")
    decide(t, report, f"{failed}, but its filters were cleared.", "filtered")
    t.same(contents(report), before, "filtered, contents")
    t.same(sheet.Range("O3").CurrentArray.Address, "$O$3:$O$4", "array")

    sheet.Range("O3:O4").ClearContents()
    decide(t, report, label="without the array")


PROBE = """
Public Function Probe(ByVal report As Workbook) As Variant

    Dim message As String

    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = True
    Application.Calculation = xlCalculationManual

    message = svcReconcileDecisions.ApplyDecisions(report)

    Probe = Array(message, Application.EnableCancelKey, Application.ScreenUpdating, Application.EnableEvents, _
                  Application.Calculation)

    Application.ScreenUpdating = True
    Application.EnableEvents = False
    Application.Calculation = xlCalculationAutomatic

End Function
"""


def failures(t):
    # number 2 moves, number 3 goes and leaves B 3, number 4 stays: rows go in two places
    report = reconcile(
        t,
        [row(100, DAY, None, "a"), row(9, None, "'9", "''q"), row(30, DAY, "R")],
        [row(100, DAY, None, "b"), row(100, DAY + 1, "'007", "'=c"), row(9, None), row(30, DAY, "R"), row(77)],
    )
    sheet = report.Worksheets("Suggested")
    accept(report, 2)
    sort(sheet.Range("A1:K7"), "D")

    for n in range(2, 8):
        sheet.Range(f"L{n}:M{n}").Value = [[f"'00{n}", f"=E{n}*2"]]

    before = contents(report)
    wrote = "state.summarySheet.Range(FIGURE_CELLS).Value2 = figures"
    deleting = "moved.EntireRow.Delete"
    state = (2, False, True, MANUAL)

    with changed_copy(t, PROBE, ()) as probe:
        for label, line in (("Summary not written", wrote), ("rows not deleted", deleting)):
            t.same(
                probe(report, change=("svcReconcileDecisions", line, 'Err.Raise 5, , "halfway"')),
                ("The decisions could not be applied: halfway. The contents of the report are as they were.", *state),
                label,
            )
            t.same(contents(report), before, f"{label}, contents")

        # a real Esc must not break the run off halfway, with events off
        t.same(
            probe(report, change=("svcReconcileDecisions", "message = Decide(report, state)",
                                  'message = "key " & Application.EnableCancelKey')),
            ("key 0", *state),
            "cancel key during the run",
        )

        t.same(probe(report), ("", *state), "finished")
        every_row_once(t, report, "finished")
        t.same(places(report, "Suggested", (1, 3, 4, 11, 12)), [(4, "A", 3, "004", 6), (4, "B", 4, "007", 8)], "left")
        t.same(places(report, "Unmatched", (0, 1)), [("B", 3), ("B", 6)], "unmatched")

        # a sheet that cannot be written any more
        accept(report, 4)
        message, *after = probe(report, change=("svcReconcileDecisions", wrote,
                                                'state.summarySheet.Protect "x": Err.Raise 5, , "halfway"'))

        t.same(tuple(after), state, "not put back, Excel's state")
        t.same((message.startswith("The decisions could not be applied: halfway. Its old contents could not be put back"),
                message.endswith("Do not use or save this report.")), (True, True), message)


CASES = {
    "accept/moves": moves,
    "accept/rivals": rivals,
    "accept/dropped together": dropped_together,
    "accept/rival keeps others": rival_keeps_others,
    "accept/conflict": conflict,
    "accept/sorted": sorted_and_filtered,
    "accept/filtered targets": filtered_targets,
    "accept/advanced filter": advanced_filter,
    "accept/tables": tables,
    "accept/merged outside": merged_outside,
    "accept/none": none,
    "accept/reopened": reopened,
    "accept/totals": totals,
    "accept/past 15 digits": past_15_digits,
    "accept/warnings": warnings,
    "accept/notes stay": notes_stay,
    "accept/user's additions": users_additions,
    "accept/refuses": refuses,
    "accept/group member deleted": group_member_deleted,
    "accept/rejected by deleting": rejected_by_deleting,
    "accept/opposite signs": opposite,
    "accept/array formula": array_formula,
    "accept/failures": failures,
}
