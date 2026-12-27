"""Fill empty cells (svcLayout.FillBlanks): down, right, up and left."""


def fill(case, address, down=False, right=False, up=False, left=False):
    case.run("svcLayout.FillBlanks", case.ws.Range(address), down, right, up, left)


def down_and_right(case):
    case.put("A1", [["x", None], [None, "y"], [None, None]])
    case.ws.Range("C3").Value = "end"
    case.run("svcLayout.FillBlanks", case.ws.Range("A1:B3"), True, False)  # as Recipes calls it
    case.same(case.ws.Range("A1:B3").Value, (("x", None), ("x", "y"), ("x", "y")), "down")
    fill(case, "A1:B3", right=True)
    case.same(case.ws.Range("B1").Value, "x", "right")


def up(case):
    case.put("A1", [[None, "a"], ["x", None], [None, "=ROW()"], [None, None], ["y", None]])
    case.ws.Range("A5:B5").Font.Bold = True
    case.ws.Range("C5").Value = "end"
    fill(case, "A:B", up=True)
    case.same(case.ws.Range("A1:B5").Value, (("x", "a"), ("x", 2), ("y", 3), ("y", None), ("y", None)), "values")
    case.same(case.ws.Range("B2").Formula, "=ROW()", "formula copied")
    case.same(case.ws.Range("A3:A4").Font.Bold, True, "format copied")
    case.same(case.ws.Range("B5").Font.Bold, True, "format kept with nothing below")


def up_from_below_the_selection(case):
    case.put("A1", [["x"], [None], ["z"]])
    fill(case, "A1:A2", up=True)
    case.same(case.ws.Range("A1:A3").Value, (("x",), ("z",), ("z",)), "values")


def left(case):
    case.put("A1", [[None, "a", None, None, "z"], ["b", None, None, None, None]])
    case.ws.Range("C2").Font.Bold = True
    fill(case, "A1:E2", left=True)
    case.same(case.ws.Range("A1:E2").Value, (("a", "a", "z", "z", "z"), ("b", None, None, None, None)), "values")
    case.same(case.ws.Range("C2").Font.Bold, True, "format kept with nothing on the right")


def sheet_edges(case):
    case.ws.Range("XFD1048575").Value = "x"
    fill(case, "XFD1048575:XFD1048576", up=True)
    case.ws.Range("XFC1048576").Value = "y"
    fill(case, "XFC1048576:XFD1048576", left=True)
    case.same(case.ws.Range("XFD1048576").Value, None, "last cell")


CASES = {
    "fill/down and right": down_and_right,
    "fill/up": up,
    "fill/up from below the selection": up_from_below_the_selection,
    "fill/left": left,
    "fill/sheet edges": sheet_edges,
}
