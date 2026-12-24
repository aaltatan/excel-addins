import random
import runpy
import time
from itertools import combinations
from pathlib import Path

MATCH = runpy.run_path(str(Path(__file__).with_name("match.py")))
NONE, DAY, DATED, SEVERAL = (MATCH[name] for name in ("NONE", "DAY", "DATED", "SEVERAL"))
case, found, left, matched, reconcile, rows_of, table = (
    MATCH[name] for name in ("case", "found", "left", "matched", "reconcile", "rows_of", "table")
)

ONE_TO_MANY, MANY_TO_ONE = "One to many", "Many to one"


def dated(*amounts):
    return [(amount, DAY) for amount in amounts]


def group(rule, a, b):
    return ("Suggested", rule, a, b)


def all_left(a, b):
    return [*[left(a=row) for row in range(1, a + 1)], *[left(b=row) for row in range(1, b + 1)]]


def three_solutions(t):
    results = found(t, dated(10), dated(5, 5, 5, 5))

    t.same([row[:3] for row in results], [("Suggested", ONE_TO_MANY, [1])] * 3, "suggestions")
    t.same(sorted({len(row[3]) for row in results}), [2], "rows in a group")
    t.same(len({frozenset(row[3]) for row in results}), 3, "different groups")


def warnings_of(results):
    return [(row[2], row[3], row[4], row[5]) for row in results if row[0] == "Warning"]


EVEN = dated(*range(2, 52, 2))  # 25 rows that never add up to an odd amount


def tries_run_out(t):
    results = reconcile(t, dated(101), EVEN, per_row=10)

    t.same(
        warnings_of(results),
        [("A", 1, ONE_TO_MANY, "The search for groups was not finished: it stopped after 10 tries.")],
        "warnings",
    )
    t.same(sum(row[0] == "Unmatched" for row in results), 26, "unmatched rows")


def tries_run_out_after_a_group(t):
    # 60 + 40 comes first, the rest of the search is cut
    results = reconcile(t, dated(100), dated(60, 40, *range(2, 30, 2)), per_row=3)

    t.same([row[0] for row in results][:4], ["Suggested"] * 3 + ["Warning"], "categories")


def last_try_finishes(t):
    # nothing adds up to 80; the only sets worth a look are {60} and {60, 21}
    a, b = dated(80), dated(60, 21, 19.5)

    t.same(warnings_of(reconcile(t, a, b, per_row=2)), [], "2 tries")
    t.same(len(warnings_of(reconcile(t, a, b, per_row=1))), 1, "1 try")


def tries_in_all_run_out(t):
    results = reconcile(t, dated(101, 103, 105, 107, 999, -99), EVEN, per_row=10, in_all=15)
    note = "Not searched for groups: the tries for the whole run ran out."

    # no five rows of B reach 999 or -99, so nothing was missed for them; -99 brings all of B in reach of A
    t.same(
        warnings_of(results),
        [
            ("A", 1, ONE_TO_MANY, "The search for groups was not finished: it stopped after 10 tries."),
            ("A", 2, ONE_TO_MANY, "The search for groups was not finished: it stopped after 5 tries."),
            ("A", 3, ONE_TO_MANY, note),
            ("A", 4, ONE_TO_MANY, note),
            *[("B", row, MANY_TO_ONE, note) for row in range(1, 26)],
        ],
        "warnings",
    )


def conservation_catches_a_repeat(t):
    a, b = rows_of(dated(100)), rows_of(dated(60, 40))
    results = list(t.run("svcReconcile.Reconcile", a, b, [0, 3, 5, False, 1000, 1000]))
    number = results[0][1]

    # ids are numbers here: a result without groups would have none
    t.same(number, 1, "id")

    for repeated, side, row in ((results[0], "A", 11), (results[2], "B", 12)):
        t.same(
            t.run("svcReconcile.ConservationError", a, b, table([*results, repeated])),
            f"Side {side}, row {row} is in suggestion {number} twice.",
            side,
        )


PROBE = """
Public Function Probe(ByVal rowsA As Variant, ByVal rowsB As Variant, ByVal settings As Variant) As Variant

    Dim results As Variant

    Application.EnableCancelKey = xlDisabled

    results = svcReconcile.Reconcile(rowsA, rowsB, settings)

    Probe = Array(UBound(results, 1), results(1, 1), results(1, 6), Application.EnableCancelKey, _
                  CStr(Application.StatusBar))

End Function
"""


BY_THE_CLOCK = "Private Const PROGRESS_EVERY As Double = 0.2     ' seconds"


def esc_stops(t):
    """A key can only be pressed for the whole desktop, so a copy of the add-in raises what Esc does, error 18."""
    path = t.tmp / "Esc.xlam"
    t.app.Workbooks(t.addin_name).SaveCopyAs(str(path))
    copy = t.app.Workbooks.Open(str(path))

    try:
        copy.VBProject.VBComponents.Add(1).CodeModule.AddFromString(PROBE)

        code = copy.VBProject.VBComponents("svcReconcile").CodeModule
        lines = [code.Lines(n, 1).strip() for n in range(1, code.CountOfLines + 1)]
        line = lines.index("DoEvents") + 1

        # progress at every row, not by the clock
        code.ReplaceLine(lines.index(BY_THE_CLOCK) + 1, "Private Const PROGRESS_EVERY As Double = -1")

        a, b = rows_of(dated(*range(1, 101))), rows_of(dated(*range(1001, 1101)))

        def probe(rows):
            return t.app.Run(f"'{copy.Name}'!Probe", rows, b, [0, 3, 5, False, 10, 10000])

        # the cancel key is xlDisabled (0) before, so 0 after it means put back
        t.same(probe(a), (200, "Unmatched", "", 0, "FALSE"), "finished")
        t.same(probe(rows_of([("abc", DAY)])), (1, "Error", "Type mismatch", 0, "FALSE"), "failed")

        for stage in ("references", "amounts and dates", "one to many", "many to one"):
            code.ReplaceLine(line, f'If stage = "{stage}" Then Err.Raise 18')

            t.same(probe(a), (1, "Error", "Stopped with Esc.", 0, "FALSE"), stage)

    finally:
        copy.Close(False)


def pairs_against_brute_force(t):
    """Distinct shuffled amounts, in cents, with differences at and just past both edges of the tolerance."""
    rng = random.Random(3)
    tolerance = 5
    amounts_a, amounts_b = [], []

    for number, cents in enumerate(range(-2000, 2000, 100)):
        amounts_a.append(cents)
        amounts_b.append(cents + (-6, -5, 5, 6, 0, 1)[number % 6])

        if number % 5 == 0:
            amounts_b.append(cents + 3)

        if number % 7 == 0:
            amounts_a.append(cents + 4)

    rng.shuffle(amounts_a)
    rng.shuffle(amounts_b)

    near = {
        a: sorted((b for b in range(len(amounts_b)) if abs(cents - amounts_b[b]) <= tolerance),
                  key=lambda b: (abs(cents - amounts_b[b]), b))
        for a, cents in enumerate(amounts_a)
    }
    rivals = [sum(b in rows for rows in near.values()) for b in range(len(amounts_b))]
    certain = {a for a, rows in near.items() if len(rows) == 1 and rivals[rows[0]] == 1}

    expected = [matched(DATED, a + 1, near[a][0] + 1) for a in sorted(certain)]
    expected += [group(SEVERAL, [a + 1], [b + 1]) for a in near if a not in certain for b in near[a][:3]]
    used = {b for _, _, _, rows in expected for b in rows}

    expected += [left(a=a + 1) for a in near if not near[a]]
    expected += [left(b=b + 1) for b in range(len(amounts_b)) if b + 1 not in used]

    t.same({row[0] for row in expected}, {"Matched", "Suggested", "Unmatched"}, "categories in the data")

    # group limit 1: no groups, only pairs
    results = found(t, dated(*[c / 100 for c in amounts_a]), dated(*[c / 100 for c in amounts_b]),
                    amount=tolerance / 100, group=1)

    t.same(results, expected, "results")


def groups_against_brute_force(t):
    """Every group of small random tables, worked out from all combinations."""
    rng = random.Random(7)
    tolerance, days, limit = 2, 2, 4
    seen = {ONE_TO_MANY: 0, MANY_TO_ONE: 0, "none": 0, "over three": 0}

    for trial in range(120):
        few, many = rng.randint(1, 4), rng.randint(4, 9)
        sizes = (few, many) if trial % 2 else (many, few)
        # the shorter side has the larger amounts, or most rows would leave as pairs
        sides = [
            [(rng.choice((-1, 1, 1)) * rng.randint(1, 70 if size == few else 30), DAY + rng.randint(0, 4))
             for _ in range(size)]
            for size in sizes
        ]

        results = found(t, *[[(cents / 100, day) for cents, day in side] for side in sides],
                        amount=tolerance / 100, days=days, group=limit)

        t.same([row for row in results if row[0] == "Warning"], [], f"trial {trial}, warnings")

        free = [set(range(1, size + 1)) for size in sizes]

        for category, rule, *rows in results:
            if category != "Unmatched" and rule not in (ONE_TO_MANY, MANY_TO_ONE):
                free[0] -= set(rows[0])
                free[1] -= set(rows[1])

        for rule, target_side in ((ONE_TO_MANY, 0), (MANY_TO_ONE, 1)):
            other_side = 1 - target_side

            for target in sorted(free[target_side]):
                cents, day = sides[target_side][target - 1]
                members = [row for row in sorted(free[other_side]) if abs(sides[other_side][row - 1][1] - day) <= days]
                expected = {
                    frozenset(rows)
                    for size in range(2, limit + 1)
                    for rows in combinations(members, size)
                    if abs(sum(sides[other_side][row - 1][0] for row in rows) - cents) <= tolerance
                }
                got = [frozenset(row[2 + other_side]) for row in results if row[1] == rule and row[2 + target_side] == [target]]
                label = f"trial {trial}, {rule}, row {target}"

                t.same(len(got), min(3, len(expected)), f"{label}, groups")
                t.same(len(set(got)), len(got), f"{label}, different groups")
                t.same(set(got) - expected, set(), f"{label}, wrong groups")

                seen[rule if got else "none"] += 1
                seen["over three"] += len(expected) > 3

                if got:
                    free[target_side].discard(target)
                    free[other_side] -= set().union(*got)

    t.same({key: count for key, count in seen.items() if count < 10}, {}, "kinds with too few examples")


def speed(t):
    rng = random.Random(1)
    size = 10000
    sides = []
    paired = [(rng.randint(100, 10**7) / 100, DAY + rng.randint(0, 364)) for _ in range(size * 8 // 10)]

    for side in "AB":
        rows = [(amount, day, f"R{number}", "Payment") for number, (amount, day) in enumerate(paired)]
        rows += [(rng.randint(1, 100) * 50, DAY + rng.randint(0, 364), "", "Repeated") for _ in range(size // 10)]
        rows += [(rng.randint(100, 10**7) / 100, DAY + rng.randint(0, 364), "", f"Only {side}") for _ in range(size // 10)]
        rng.shuffle(rows)
        sides.append(rows_of(rows))

    start = time.perf_counter()
    results = t.run("svcReconcile.Reconcile", *sides, [0, 3, 5, False, 20000, 5000000])
    seconds = time.perf_counter() - start

    print(f"speed/10000: {seconds:.1f} s, {len(warnings_of(results))} warnings")

    t.same(t.run("svcReconcile.ConservationError", *sides, table(results)), "", "conservation")
    t.same(sum(row[4] == "Reference" for row in results), size * 8 // 10 * 2, "matched by reference")
    t.same(seconds < 60, True, "under 60 seconds")


CASES = {
    "groups/one to many": case(dated(100), dated(60, 40), [group(ONE_TO_MANY, [1], [1, 2])]),
    "groups/many to one": case(dated(60, 40), dated(100), [group(MANY_TO_ONE, [1, 2], [1])]),
    "groups/with a fee": case(dated(95), dated(100, -5), [group(ONE_TO_MANY, [1], [1, 2])]),
    "groups/negative target": case(dated(-100), dated(-60, -40), [group(ONE_TO_MANY, [1], [2, 1])]),
    "groups/opposite signs": case(dated(100), dated(-60, -40), [group(ONE_TO_MANY, [1], [1, 2])], opposite=True),
    "groups/group limit": case(dated(6), dated(*[1] * 6), all_left(1, 6)),
    "groups/as many as the limit": case(
        dated(63), dated(32, 16, 8, 4, 2, 1), [group(ONE_TO_MANY, [1], [1, 2, 3, 4, 5, 6])], group=6
    ),
    "groups/outside dates": case(dated(100), [(60, DAY), (40, DAY + 10)], all_left(1, 2)),
    "groups/date limit": case(
        dated(100), [(60, DAY - 3), (40, DAY + 3)], [group(ONE_TO_MANY, [1], [1, 2])]
    ),
    "groups/past the date limit": case(dated(100), [(60, DAY), (40, DAY + 4)], all_left(1, 2)),
    "groups/no dates": case([(100, NONE)], [(60, NONE), (40, NONE)], all_left(1, 2)),
    "groups/target without a date": case([(100, NONE)], dated(60, 40), all_left(1, 2)),
    "groups/member without a date": case(dated(100), [(60, DAY), (40, NONE)], all_left(1, 2)),
    "groups/zero is no member": case(
        dated(100), dated(60, 40, 0), [group(ONE_TO_MANY, [1], [1, 2]), left(b=3)]
    ),
    "groups/three solutions": three_solutions,
    "groups/not offered twice": case(
        dated(10, 10), dated(6, 4), [group(ONE_TO_MANY, [1], [1, 2]), left(a=2)]
    ),
    "groups/confirmed stay out": case(
        [(100, DAY, "R1"), (60, DAY)],
        [(100, DAY, "R1"), (40, DAY), (20, DAY)],
        [matched("Reference"), group(ONE_TO_MANY, [2], [2, 3])],
    ),
    "groups/tries run out": tries_run_out,
    "groups/tries run out after a group": tries_run_out_after_a_group,
    "groups/last try finishes": last_try_finishes,
    "groups/tries in all run out": tries_in_all_run_out,
    "groups/conservation catches a repeat": conservation_catches_a_repeat,
    "groups/esc stops": esc_stops,
    "groups/pairs against brute force": pairs_against_brute_force,
    "groups/groups against brute force": groups_against_brute_force,
    "speed/10000": speed,
}
