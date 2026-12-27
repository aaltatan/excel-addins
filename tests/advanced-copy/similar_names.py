"""svcLookup.FuzzyMatch: the names A1:A.. looked for in H1:H.., the results from column B on."""

SIMILARITY, KEYWORDS, IN_ORDER, STRAIGHT, WHOLE_WORDS, FUZZY, EXACT = range(-1, 6)
NAMES = ["Ahmad Khaled", "Khaled Ahmad", "Ahmad", "Ahmed Khaled", "Sami"]


def search(case, queries, algorithm, *, names=NAMES, minimum=0.8, best=5, every_letter=False, show=True, separator=";",
           one_cell=False):
    """(message, one list of results per query)"""
    case.ws.Cells.Clear()
    case.put("A1", [[query] for query in queries])
    case.put("H1", [[name] for name in names])

    return run(case, len(queries), len(names), algorithm, minimum, best, every_letter, show, separator, one_cell)


def run(case, rows, name_count, algorithm, minimum=0.8, best=5, every_letter=False, show=True, separator=";",
        one_cell=False):
    message = case.run(
        "svcLookup.FuzzyMatch", case.ws.Range(f"A1:A{rows}"), case.ws.Range(f"H1:H{name_count}"),
        minimum, best, False, every_letter, algorithm, show, separator, one_cell,
    )
    results = [[value for value in row if value is not None] for row in case.ws.Range(f"B1:G{rows}").Value]

    return message, results


def as_before(case):
    expected = [
        ["Ahmad Khaled;100%", "Khaled Ahmad;100%", "Ahmed Khaled;90%"],
        ["Ahmad Khaled;100%", "Khaled Ahmad;100%"],
        ["Ahmad;100%"],
        ["Ahmed Khaled;100%", "Ahmad Khaled;90%"],
        ["Sami;100%"],
    ]

    case.same(search(case, NAMES, SIMILARITY, best=3), ("", expected), "names, scores and order of the old version")


def name_only(case):
    case.same(search(case, ["Sami"], SIMILARITY, show=False, separator=""), ("", [["Sami"]]), "no score, no separator")


def separator(case):
    case.same(search(case, ["Sami"], SIMILARITY, separator=" - "), ("", [["Sami - 100%"]]), "another one")
    case.same(search(case, ["Sami"], SIMILARITY, separator=""), ("Type a separator.", [[]]), "none")


def keywords(case):
    expected = [["Ahmad Khaled;100%", "Khaled Ahmad;100%"], ["Ahmad;100%", "Ahmad Khaled;66%", "Khaled Ahmad;66%"]]

    case.same(search(case, ["Khaled Ahmad", "Ahmad"], KEYWORDS), ("", expected), "best score first")
    case.same(search(case, ["Ahmad"], KEYWORDS, best=2), ("", [expected[1][:2]]), "the best 2")


def in_order(case):
    case.same(search(case, ["Khaled Ahmad"], IN_ORDER), ("", [["Khaled Ahmad;100%"]]), "in order")
    case.same(search(case, ["Ah Kha"], IN_ORDER, show=False)[1], [["Ahmad Khaled", "Ahmed Khaled"]], "parts of words")


def straight(case):
    case.same(search(case, ["Khaled Ahmad"], STRAIGHT), ("", [["Khaled Ahmad;100%"]]), "straight")
    case.same(search(case, ["Ah Kha"], STRAIGHT), ("", [[]]), "not in one piece")


def whole_words(case):
    case.same(search(case, ["Ahma"], WHOLE_WORDS), ("", [[]]), "part of a word")
    case.same(search(case, ["Ahma"], KEYWORDS, show=False)[1], [["Ahmad", "Ahmad Khaled", "Khaled Ahmad"]], "keywords")


def fuzzy(case):
    expected = [["Ahmad Khaled;100%", "Khaled Ahmad;100%", "Ahmed Khaled;90%"]]

    case.same(search(case, ["Ahmad Khaled"], FUZZY), ("", expected), "a typo")


def exact(case):
    case.same(search(case, ["ahmad"], EXACT), ("", [["Ahmad;100%"]]), "the whole cell")


def arabic(case):
    names = ["أحمد خالد الحسن", "فاطمة علي"]

    case.same(search(case, ["احمد"], KEYWORDS, names=names, show=False)[1], [[names[0]]], "hamza")
    case.same(search(case, ["فاطمه"], WHOLE_WORDS, names=names, show=False)[1], [[names[1]]], "ta marbuta")


def minimum_ignored(case):
    case.same(search(case, ["Ahmad"], STRAIGHT, minimum=1), ("", [["Ahmad;100%", "Ahmad Khaled;66%", "Khaled Ahmad;66%"]]),
              "under the minimum")
    case.same(search(case, ["a"], KEYWORDS, names=["b a", "zzzzzzz a"], minimum=1, show=False)[1], [["b a", "zzzzzzz a"]],
              "far under it")


def exclamation(case):
    expected = [["Ahmad", "Khaled Ahmad", "Ahmad Khaled"]]

    case.same(search(case, ["!Ahmad"], KEYWORDS, show=False), ("", expected), "not a word to leave out")
    case.same(search(case, ["!"], KEYWORDS), ("", [[]]), "nothing to search")
    case.same(search(case, ["Ahmad!"], EXACT, names=["Ahmad!", "Ahmad"], show=False)[1], [["Ahmad!"]], "exact keeps it")


CASES = {
    "similar/as before": as_before,
    "similar/name only": name_only,
    "similar/separator": separator,
    "similar/keywords": keywords,
    "similar/in order": in_order,
    "similar/straight": straight,
    "similar/whole words": whole_words,
    "similar/fuzzy": fuzzy,
    "similar/exact": exact,
    "similar/arabic": arabic,
    "similar/minimum ignored": minimum_ignored,
    "similar/exclamation": exclamation,
}
