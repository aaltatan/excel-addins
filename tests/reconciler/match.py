import pythoncom
from win32com.client import VARIANT

NONE = pythoncom.Empty
NOT_AVAILABLE = VARIANT(pythoncom.VT_ERROR, -2146826246)


def table(rows):
    """Rows as a 1-based VBA array: pywin32 makes 0-based ones, so row 0 and column 0 are padding."""
    if not rows:
        return NONE

    return [[NONE] * (len(rows[0]) + 1)] + [[NONE, *row] for row in rows]


def rows_of(rows):
    """(amount, date, reference, description) with the last two optional; source rows start at 11."""
    return table([[number, *row, *[""] * (4 - len(row))] for number, row in enumerate(rows, 11)])


def reconcile(t, a, b, amount=0, days=3, group=5, opposite=False, per_row=10000, in_all=1000000):
    a, b = rows_of(a), rows_of(b)
    results = t.run("svcReconcile.Reconcile", a, b, [amount, days, group, opposite, per_row, in_all])

    t.same(t.run("svcReconcile.ConservationError", a, b, table(results)), "", "conservation")

    return results


def found(t, a, b, **settings):
    """[(category, rule, rows of A, rows of B)]: matches and suggestions by id, then the unmatched rows."""
    groups = {}

    for position, (category, number, side, row, rule, _) in enumerate(reconcile(t, a, b, **settings)):
        key = (category, rule, number or -position)
        groups.setdefault(key, ([], []))["AB".index(side)].append(row)

    return [(category, rule, *rows) for (category, rule, _), rows in groups.items()]


def matched(rule, a=1, b=1):
    return ("Matched", rule, [a], [b])


def suggested(rule, a=1, b=1):
    return ("Suggested", rule, [a], [b])


def left(a=None, b=None):
    return ("Unmatched", "", [a] if a else [], [b] if b else [])


def case(a, b, expected, **settings):
    return lambda t: t.same(found(t, a, b, **settings), expected, "results")


def reference_amount_differs(t):
    results = reconcile(t, [(100, 46000, "R1"), (7, 46000, "R2")], [(90, 46000, "R1")])

    t.same(
        [(row[0], row[2], row[3], row[5]) for row in results],
        [
            ("Unmatched", "A", 1, "Same reference, different amount"),
            ("Unmatched", "A", 2, ""),
            ("Unmatched", "B", 1, "Same reference, different amount"),
        ],
        "results",
    )


PASSED_OVER = "Its amount fitted a row of A in Suggested, but it was not among that row's closest three"


def unmatched_notes(t, a, b, **settings):
    return [(row[2], row[3], row[5]) for row in reconcile(t, a, b, **settings) if row[0] == "Unmatched"]


def passed_over(t):
    t.same(unmatched_notes(t, ONE * 10, ONE * 10), [("B", row, PASSED_OVER) for row in range(4, 11)], "ten equal rows")
    t.same(
        unmatched_notes(t, ONE, [*ONE * 3, (100.01, DAY), (100.02, DAY)], amount=0.01),
        [("B", 4, PASSED_OVER), ("B", 5, "")],
        "with a tolerance",
    )
    t.same(
        unmatched_notes(t, [*ONE, (7, DAY, "R1")], [*ONE * 3, (100, DAY, "R1")]),
        [("A", 2, "Same reference, different amount"), ("B", 4, f"Same reference, different amount. {PASSED_OVER}")],
        "with another note",
    )


def many_candidates(t):
    """Row 40 has the same description, row 45 the same date."""
    for count, closest in ((50, [45, 40, 1]), (51, [45, 1, 2])):
        rows = [(100, DAY + 1, "", "Rent")] * count
        rows[39] = (100, DAY + 1, "", "Water bill")
        rows[44] = (100, DAY, "", "Rent")
        results = found(t, [(100, DAY, "", "Water bill")], rows)

        t.same([row[3] for row in results if row[0] == "Suggested"], [[row] for row in closest], f"{count} candidates")


def error_row(t):
    results = t.run("svcReconcile.Reconcile", rows_of([("abc", 46000)]), NONE, [0, 3, 5, False, 10, 10])

    t.same([(len(results), results[0][0], bool(results[0][5]))], [(1, "Error", True)], "results")

    message = t.run("svcReconcile.ConservationError", rows_of([(1, 46000)]), NONE, table(results))

    t.same(message, results[0][5], "conservation")


def conservation_catches(t):
    a, b = rows_of([(100, 46000), (5, 46000)]), rows_of([(100, 46000), (9, 46000)])
    results = list(t.run("svcReconcile.Reconcile", a, b, [0, 3, 5, False, 10, 10]))

    def error(rows):
        return t.run("svcReconcile.ConservationError", a, b, table(rows))

    t.same(error(results), "", "all rows")
    t.same(error(results[:-1]), "Side B, row 12 is missing from the results.", "lost B")
    t.same(error(results[1:]), "Side A, row 11 is missing from the results.", "lost A")
    t.same(error([("Warning", NONE, "A", 1, "", "")]), "Side A, row 11 is missing from the results.", "only a warning")
    t.same(error([*results, results[0]]), "Side A, row 11 is in the results twice: Matched and Matched.", "matched twice")

    mixed = ("Suggested", 9, "B", 2, "No date", "")

    t.same(error([*results, mixed]), "Side B, row 12 is in the results twice: Unmatched and Suggested.", "two categories")


DAY = 46000
ONE = [(100, DAY)]
SEVERAL = "Several candidates"
DATED = "Amount and date"

CASES = {
    "match/reference": case([(100, DAY, "R1")], [(100, DAY + 30, "R1 ")], [matched("Reference")]),
    "match/reference amount differs": reference_amount_differs,
    "match/amount and date": case(ONE, [(100, DAY + 3)], [matched(DATED)]),
    "match/date limit": case(ONE, [(100, DAY + 4)], [left(a=1), left(b=1)]),
    "match/time of day": case(ONE, [(100, DAY + 3.9)], [matched(DATED)]),
    "match/tie": case(ONE, ONE * 2, [suggested(SEVERAL), suggested(SEVERAL, b=2)]),
    "match/tie in A": case(ONE * 2, ONE, [suggested(SEVERAL), suggested(SEVERAL, a=2)]),
    "match/references differ": case(
        [(100, DAY, "R1")], [(100, DAY, "R2")], [suggested("Different references")]
    ),
    "match/reference case differs": case(
        [(100, DAY, "R1")], [(100, DAY, "r1")], [suggested("Different references")]
    ),
    "match/one reference": case([(100, DAY, "R1")], ONE, [matched(DATED)]),
    "match/other reference still a candidate": case(
        [(100, DAY, "R1")],
        [(100, DAY), (100, DAY + 1, "R2")],
        [suggested(SEVERAL), suggested("Different references", b=2)],
    ),
    "match/blank date": case([(100, NONE)], ONE, [suggested("No date")]),
    "match/blank date still a candidate": case(
        ONE, [(100, NONE), (100, DAY + 3)], [suggested(SEVERAL, b=2), suggested("No date")]
    ),
    "match/reference without dates": case([(100, NONE, "R1")], [(100, NONE, "R1")], [matched("Reference")]),
    # far apart in date, so only the shared reference makes them candidates
    "match/reference tie": case(
        [(100, DAY, "R1")],
        [(100, DAY + 30, "R1"), (100, DAY + 20, "R1")],
        [suggested(SEVERAL, b=2), suggested(SEVERAL)],
    ),
    "match/reference tie in A": case(
        [(100, DAY, "R1"), (100, DAY, "R1")],
        [(100, DAY + 30, "R1")],
        [suggested(SEVERAL), suggested(SEVERAL, a=2)],
    ),
    "match/reference tie, one in date": case(
        [(100, DAY, "R1")],
        [(100, DAY, "R1"), (100, DAY + 30, "R1")],
        [suggested(SEVERAL), suggested(SEVERAL, b=2)],
    ),
    "match/reference tie within tolerance": case(
        [(100, DAY, "R1")],
        [(100, DAY, "R1"), (100.05, DAY, "R1")],
        [suggested(SEVERAL), suggested(SEVERAL, b=2)],
        amount=0.05,
    ),
    "match/reference rows leave first": case(
        [(100, DAY), (100, DAY, "R1")], [(100, DAY, "R1"), (100, DAY)], [matched("Reference", 2, 1), matched(DATED, 1, 2)]
    ),
    # neither is a reference: far dates would otherwise be a certain match
    "match/invisible reference": case([(100, DAY, "\u00a0")], [(100, DAY + 30, "\u00a0")], [left(a=1), left(b=1)]),
    "match/error reference": case(
        [(100, DAY, NOT_AVAILABLE)], [(100, DAY + 30, NOT_AVAILABLE)], [left(a=1), left(b=1)]
    ),
    "match/tolerance": case(
        ONE, [(100.05, DAY), (100.06, DAY)], [matched(DATED), left(b=2)], amount=0.05
    ),
    "match/cents": case([(0.1 + 0.2, DAY)], [(0.3, DAY)], [matched(DATED)]),
    "match/opposite signs": case(ONE, [(-100, DAY), (100, DAY)], [matched(DATED), left(b=2)], opposite=True),
    "match/empty B": case(ONE, [], [left(a=1)]),
    "match/empty A": case([], ONE, [left(b=1)]),
    "match/top three": case(
        ONE, ONE * 5, [*[suggested(SEVERAL, b=row) for row in (1, 2, 3)], left(b=4), left(b=5)]
    ),
    "match/closest three of five": case(
        ONE,
        [(100, DAY + days) for days in (3, 2, 3, 1, 0)],
        [*[suggested(SEVERAL, b=row) for row in (5, 4, 2)], left(b=1), left(b=3)],
    ),
    "match/closest first": case(
        ONE, [(100, DAY + 2), (100, DAY + 1)], [suggested(SEVERAL, b=2), suggested(SEVERAL)]
    ),
    "match/closest amount before date": case(
        ONE, [(99.98, DAY), (100.01, DAY + 3)], [suggested(SEVERAL, b=2), suggested(SEVERAL)], amount=0.05
    ),
    "match/description breaks tie order": case(
        [(100, DAY, "", "Water bill")],
        [(100, DAY, "", "Rent"), (100, DAY, "", "Water bil")],
        [suggested(SEVERAL, b=2), suggested(SEVERAL)],
    ),
    "match/description among five": case(
        [(100, DAY, "", "Water bill")],
        [(100, DAY, "", text) for text in ("Rent", "Water", "Water bil", "Fee", "Water bill")],
        [*[suggested(SEVERAL, b=row) for row in (5, 3, 2)], left(b=1), left(b=4)],
    ),
    "match/passed over": passed_over,
    "match/many candidates": many_candidates,
    "match/error row": error_row,
    "match/conservation catches a lost row": conservation_catches,
}
