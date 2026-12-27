"""svcPaste.PasteIntoVisible: into every visible cell, or only into the empty ones."""


def paste(case, address, text, only_empty=True):
    return case.run("svcPaste.PasteIntoVisible", case.ws.Range(address), text, only_empty)


def column(case, letter, count):
    return [case.ws.Range(f"{letter}{row}").Value for row in range(1, count + 1)]


def keeps_filled(case):
    case.put("A1", [[None], ["kept"], [None]])

    case.same(paste(case, "A1:A3", "A\r\nB\r\nC\r\n"), "", "message")
    case.same(column(case, "A", 3), ["A", "kept", "C"], "values")


def one_cell_and_columns(case):
    case.put("A1", [[None, "b1"], ["a2", None], [None, None]])

    case.same(paste(case, "A1", "1\t2\r\n3\t4\r\n5"), "", "message")
    case.same(case.ws.Range("A1:B3").Value, ((1, "b1"), ("a2", 4), (5, None)), "values")


def what_is_filled(case):
    case.put("A1", [[0], [" "], ['=""'], ["=1/0"], [None]])

    paste(case, "A1:A5", "a\nb\nc\nd\ne")

    formulas = [case.ws.Range(f"A{row}").Formula for row in range(1, 6)]
    case.same(formulas, ["0", " ", '=""', "=1/0", "e"], "content")


def hidden_rows(case):
    case.put("A1", [[None], [None], ["kept"], [None]])
    case.ws.Rows(2).Hidden = True

    case.same(paste(case, "A1:A4", "A\nB\nC"), "", "message")
    case.same(column(case, "A", 4), ["A", None, "kept", "C"], "values")


def all_filled(case):
    case.put("A1", [["x"], ["y"]])

    case.same(paste(case, "A1:A2", "A\nB"), "No empty cells to paste into.", "message")
    case.same(column(case, "A", 2), ["x", "y"], "values")


def kept_untouched(case):
    case.put("A1", [[None], ["one bold"], [1.23456789], [None]])
    case.ws.Range("A2").GetCharacters(5, 4).Font.Bold = True
    case.ws.Range("A3").NumberFormat = "$#,##0.00"

    def kept(label):
        case.same(case.ws.Range("A2").GetCharacters(5, 4).Font.Bold, True, f"bold word, {label}")
        case.same(case.ws.Range("A2").GetCharacters(1, 3).Font.Bold, False, f"plain word, {label}")
        case.same(case.ws.Range("A3").Value2, 1.23456789, f"currency, {label}")

    paste(case, "A1:A4", "A\nB\nC\nD")
    case.same((case.ws.Range("A1").Value, case.ws.Range("A4").Value), ("A", "D"), "pasted")
    kept("pasted")

    case.run("UndoLastTool")
    case.same((case.ws.Range("A1").Value, case.ws.Range("A4").Value), (None, None), "undone")
    kept("undone")


def merged(case):
    case.put("A1", [["kept"], [None], [None]])
    case.ws.Range("A1:A2").Merge()

    paste(case, "A1:A3", "A\nB\nC")
    case.same((case.ws.Range("A1").Value, case.ws.Range("A3").Value), ("kept", "C"), "values")


def overwrites(case):
    case.put("A1", [["x"], ["y"], ["z"]])

    case.same(case.run("svcPaste.PasteIntoVisible", case.ws.Range("A1:A3"), "A\n\nC"), "", "message")
    case.same(column(case, "A", 3), ["A", None, "C"], "values")

    case.run("UndoLastTool")
    case.same(column(case, "A", 3), ["x", "y", "z"], "undone")


CASES = {
    "paste/keeps filled": keeps_filled,
    "paste/one cell and columns": one_cell_and_columns,
    "paste/what is filled": what_is_filled,
    "paste/hidden rows": hidden_rows,
    "paste/all filled": all_filled,
    "paste/kept untouched": kept_untouched,
    "paste/merged": merged,
    "paste/overwrites": overwrites,
}
