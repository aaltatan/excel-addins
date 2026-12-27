"""svcLookup.FuzzyMatch with inOneCell: the best name in the cell, all of them in its dropdown."""

import runpy
from pathlib import Path

NAMES_FILE = runpy.run_path(str(Path(__file__).with_name("similar_names.py")))
search, run = NAMES_FILE["search"], NAMES_FILE["run"]
SIMILARITY, KEYWORDS = NAMES_FILE["SIMILARITY"], NAMES_FILE["KEYWORDS"]

LIST, WHOLE_NUMBER, CUSTOM = 3, 1, 7
XLSX, XLSB = 51, 50


def list_separator(case):
    return case.app.International[4]


def rule_of(cell):
    """The Validation of the cell, None when it has none (Excel raises then)."""
    try:
        cell.Validation.Type

    except Exception:
        return None

    return cell.Validation


def items(case, cell):
    rule = rule_of(cell)

    return None if rule is None else rule.Formula1.split(list_separator(case))


def dropdown(case, queries, algorithm=KEYWORDS, **options):
    """(message, one (cell, items) per query)"""
    message, _ = search(case, queries, algorithm, separator=options.pop("separator", "|"), one_cell=True, **options)
    cells = [case.ws.Cells(row, 2) for row in range(1, len(queries) + 1)]

    return message, [(cell.Value, items(case, cell)) for cell in cells]


def left_out(case, matches, dropdowns=1):
    separator = list_separator(case)
    count = "1 match" if matches == 1 else f"{matches} matches"
    cells = "1 dropdown" if dropdowns == 1 else f"{dropdowns} dropdowns"
    banned = "a comma" if separator == "," else f'a comma, "{separator}"'

    return (f"{count} did not fit in {cells}. A list holds 253 characters, and no name with {banned} or a line break, "
            "or with = first.")


def listed(case):
    expected = ("Ahmad|100%", ["Ahmad|100%", "Ahmad Khaled|66%", "Khaled Ahmad|66%"])

    case.same(dropdown(case, ["Ahmad"]), ("", [expected]), "best first")
    case.same(rule_of(case.ws.Range("B1")).Type, LIST, "a list")
    case.same(rule_of(case.ws.Range("B1")).ShowError, False, "other values can be typed")
    case.same(case.ws.Range("C1").Value, None, "nothing in the next column")


def name_only(case):
    expected = ("Ahmad", ["Ahmad", "Ahmad Khaled", "Khaled Ahmad"])

    case.same(dropdown(case, ["Ahmad"], show=False, separator=";"), ("", [expected]), "the separator does not count")


def separator_refused(case):
    refusal = "The separator of a dropdown can't hold a comma or Excel's list separator ({}).".format(list_separator(case))

    for text in {",", " , ", list_separator(case)}:
        case.same(dropdown(case, ["Ahmad"], separator=text), (refusal, [(None, None)]), repr(text))


def length(case):
    names = ["a " + letter * 82 for letter in "xyz"]

    case.same(dropdown(case, ["a"], names=[*names[:2], names[2][:-1]], show=False)[0], "", "253")
    case.same(sum(map(len, items(case, case.ws.Range("B1")))) + 2, 253, "253 characters")

    message, results = dropdown(case, ["a"], names=names, show=False)

    case.same((message, results), (left_out(case, 1), [(names[0], names[:2])]), "254")

    message, results = dropdown(case, ["a", "a"], names=[*names, "a w"], show=False)

    case.same(message, left_out(case, 2, 2), "two cells")
    case.same(results[0][1], [*names[:2], "a w"], "a long one does not stop the next ones")


def quotes(case):
    names = ["a " + '"' * 62 + "x" * 3, "a " + '"' * 62 + "y" * 3]

    case.same(dropdown(case, ["a"], names=names, show=False)[0], left_out(case, 1), "135 characters, 124 of them quotes")
    case.same(dropdown(case, ["a"], names=['a "b"', "a c"], show=False)[0], "", "few quotes")


def bad_items(case):
    names = ["a cd", "a,b", f"a{list_separator(case)}ef", "a\njklm"]
    message, results = dropdown(case, ["a"], names=names, show=False)

    case.same((message, results[0][1]), (left_out(case, len(set(names)) - 1), ["a cd"]), "left out")

    case.ws.Cells.Clear()
    case.put("A1", [["a ghi"]])
    case.put("H1", [["'=a ghi"], ["a ghi x"]])
    message, _ = run(case, 1, 2, KEYWORDS, show=False, one_cell=True)

    case.same((message, items(case, case.ws.Range("B1"))), (left_out(case, 1), ["a ghi x"]), "= first")
    case.same(case.ws.Range("B1").Value, "=a ghi", "the best one is in the cell anyway")
    case.same(dropdown(case, ["a,b"], names=["a,b"], show=False), (left_out(case, 1), [("a,b", None)]), "no list left")


def saved(case):
    long_names = ["a " + "x" * 82, "a " + "y" * 82, "a " + "z" * 81]
    quoted = ["a " + '"' * 30 + "x" * 30, "a " + '"' * 30 + "y" * 30, "a " + '"' * 20 + "z" * 25]

    for label, names in (("253", long_names), ("quotes", quoted), ("Arabic", ["ب أحمد", "ب خالد"])):
        query = names[0][0]
        message, results = dropdown(case, [query], names=names, show=False)
        case.same((message, sorted(results[0][1])), ("", sorted(names)), f"{label}: all listed")

        for extension, file_format in ((".xlsx", XLSX), (".xlsb", XLSB)):
            file = str(case.tmp / f"{label}{extension}")
            case.ws.Copy()
            book = case.app.ActiveWorkbook
            book.SaveAs(file, file_format)
            book.Close(False)
            book = case.app.Workbooks.Open(file)
            case.same(items(case, book.Worksheets(1).Range("B1")), results[0][1], f"{label}{extension}")
            book.Close(False)


def run_again(case):
    dropdown(case, ["Ahmad", "Sami"])
    case.ws.Range("A1").Value = "Sami"
    case.ws.Range("A2").Value = "Nobody"
    message, results = run(case, 2, 5, KEYWORDS, separator="|", one_cell=True)

    case.same((message, results), ("", [["Sami|100%"], []]), "new values")
    case.same([items(case, case.ws.Cells(row, 2)) for row in (1, 2)], [["Sami|100%"], None], "new lists")


def protected(case):
    dropdown(case, ["Ahmad"])
    before = items(case, case.ws.Range("B1"))
    case.ws.Cells.Locked = False
    case.ws.Range("A1").Value = "Sami"
    case.ws.Protect()
    message, results = run(case, 1, 5, KEYWORDS, separator="|", one_cell=True)

    case.same(message, "Stopped: the sheet is protected, so it can't take dropdowns.", "message")
    case.same((results, items(case, case.ws.Range("B1"))), ([["Ahmad|100%"]], before), "nothing changed")


def undo(case):
    separator = list_separator(case)
    case.put("A1", [["Ahmad", "old 1"], ["Ahmad", "old 2"], ["Ahmad", 5], ["Ahmad", "old 4"]])
    case.put("H1", [["Ahmad"], ["Ahmad Khaled"]])
    case.ws.Range("B1").Validation.Add(LIST, 1, 1, f"x{separator}y")
    number = case.ws.Range("B2").Validation
    number.Add(WHOLE_NUMBER, 2, 1, "1", "9")
    number.ErrorTitle, number.ErrorMessage, number.InputTitle, number.InputMessage = "E", "1 to 9", "I", "a number"
    number.IgnoreBlank = False
    case.ws.Range("D3").Value = 2
    case.ws.Range("B3").Validation.Add(CUSTOM, 1, 1, "=D3>1")
    case.ws.Range("F9").Select()

    message, _ = run(case, 4, 2, KEYWORDS, separator="|", one_cell=True)
    case.same((message, items(case, case.ws.Range("B4"))), ("", ["Ahmad|100%", "Ahmad Khaled|66%"]), "written")
    case.run("UndoLastTool")

    case.same([row[0] for row in case.ws.Range("B1:B4").Value], ["old 1", "old 2", 5, "old 4"], "values")
    case.same(items(case, case.ws.Range("B1")), ["x", "y"], "list")

    number = rule_of(case.ws.Range("B2"))
    got = [getattr(number, name) for name in (
        "Type", "AlertStyle", "Operator", "Formula1", "Formula2", "ErrorTitle", "ErrorMessage", "InputTitle",
        "InputMessage", "IgnoreBlank", "ShowError", "ShowInput",
    )]
    case.same(got, [WHOLE_NUMBER, 2, 1, "1", "9", "E", "1 to 9", "I", "a number", False, True, True], "number rule")

    custom = case.ws.Range("B3")
    case.same((custom.Validation.Formula1, custom.Validation.Value), ("=D3>1", True), "relative rule")
    case.ws.Range("D3").Value = 0
    case.same(custom.Validation.Value, False, "it looks at D3")
    case.same(rule_of(case.ws.Range("B4")), None, "no rule before, none after")


def undo_other_tool(case):
    """The rules kept by one run are not put back by the undo of a later one."""
    dropdown(case, ["Ahmad"])
    run(case, 1, 5, KEYWORDS)
    case.run("UndoLastTool")

    case.same(items(case, case.ws.Range("B1"))[0], "Ahmad|100%", "the dropdown stays")
    case.same(case.ws.Range("B1").Value, "Ahmad|100%", "the value is back")


def flat_leaves(case):
    dropdown(case, ["Ahmad"])
    before = items(case, case.ws.Range("B1"))
    run(case, 1, 5, KEYWORDS)

    case.same((case.ws.Range("B1").Value, items(case, case.ws.Range("B1"))), ("Ahmad;100%", before), "the list stays")


def many(case):
    """Past the 200 rows where the progress shows; DoEvents there used to hang."""
    message, results = dropdown(case, ["Ahmad"] * 700)
    case.same((message, {str(result) for result in results[::50]}), ("", {str(results[0])}), "700 rows")

    run(case, 700, 5, KEYWORDS, separator="|", one_cell=True)
    case.run("UndoLastTool")
    case.same(items(case, case.ws.Range("B700"))[0], "Ahmad|100%", "undone to the first run")


def undo_rules(case):
    """Rules whose text Excel gives back in the local form (; and local times), or refuses to add again."""
    ws = case.ws
    other = ws.Parent.Worksheets.Add(After=ws)
    other.Name = "Other"
    ws.Parent.Names.Add("Fruits", "=Other!$A$1:$A$3")
    ws.Activate()
    rules = [
        (CUSTOM, 1, "=IF(D1>1,TRUE,FALSE)"),
        (CUSTOM, 1, '=OR(D2="a;b",COUNTIF($B$1:$B$9,B2)=1)'),
        (LIST, 1, "=OFFSET($J$1,0,0,3,1)"),
        (LIST, 1, "=INDIRECT($D4)"),
        (LIST, 1, "=Other!$A$1:$A$3"),
        (LIST, 1, "=IF(Other!$A$1=1,Other!$A$1:$A$2,Other!$A$3)"),
        (LIST, 1, "=Fruits"),
        (4, 1, "=DATE(2026,1,2)", "=DATE(2026,3,4)"),
        (4, 1, "46024", "46085"),
        (5, 1, "0.25", "0.75"),
        (2, 1, "0.5", "1.5"),
        (0, 1),
        (LIST, 1, f"x{list_separator(case)}y"),
    ]
    count = len(rules)
    case.put("A1", [["Ahmad", f"old {row}"] for row in range(count)])
    case.put("H1", [["Ahmad"], ["Ahmad Khaled"]])
    ws.Range("D4").Value = "J1:J2"

    for row, (kind, operator, *formulas) in enumerate(rules, 1):
        # from outside Excel, Add reads formulas in the local form
        local = [text.replace(",", list_separator(case)) for text in formulas]
        ws.Cells(row, 2).Validation.Add(kind, 1, operator, *local)
        ws.Cells(row, 2).Validation.InputMessage = f"rule {row}"

    ws.Range("D4").Value = None

    def texts():
        return [None if (rule := rule_of(ws.Cells(row, 2))) is None else (rule.Type, rule.Formula1, rule.Formula2, rule.InputMessage)
                for row in range(1, count + 1)]

    before = texts()
    case.same(None in before, False, "every rule is there")
    ws.Range("A1").Select()
    case.same(run(case, count, 2, KEYWORDS, separator="|", one_cell=True)[0], "", "written")
    ws.Range("F9:G10").Select()
    case.same(case.run("coreUndo.UndoLast"), "", "undo says nothing")

    for row, (got, expected) in enumerate(zip(texts(), before), 1):
        case.same(got, expected, f"rule {row}")

    case.same(ws.Range("B1").Value, "old 0", "values")
    case.same(case.app.Selection.Address, "$F$9:$G$10", "the selection stays")


def merged(case):
    case.put("A1", [["Ahmad"], ["Ahmad"], ["Sami"]])
    case.put("H1", [["Ahmad"], ["Sami"]])
    case.ws.Range("B1:B2").Merge()
    case.ws.Range("B1").Validation.Add(LIST, 1, 1, "x")

    case.same(run(case, 3, 2, KEYWORDS, separator="|", one_cell=True)[0], "", "written")
    case.same([items(case, case.ws.Range(cell)) for cell in ("B1", "B3")], [["Ahmad|100%"], ["Sami|100%"]], "lists")
    case.same(case.run("coreUndo.UndoLast"), "", "undone")
    case.same([items(case, case.ws.Range(cell)) for cell in ("B1", "B3")], [["x"], None], "the old ones")


CASES = {
    "dropdown/list": listed,
    "dropdown/name only": name_only,
    "dropdown/separator refused": separator_refused,
    "dropdown/253": length,
    "dropdown/quotes": quotes,
    "dropdown/bad items": bad_items,
    "dropdown/saved": saved,
    "dropdown/run again": run_again,
    "dropdown/protected": protected,
    "dropdown/undo": undo,
    "dropdown/undo rules": undo_rules,
    "dropdown/merged": merged,
    "dropdown/undo other tool": undo_other_tool,
    "dropdown/flat leaves": flat_leaves,
    "dropdown/many": many,
}
