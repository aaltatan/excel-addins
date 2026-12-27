"""svcTableExport.TableText: the selection as text in another format (first row = column names)."""

BOLD, ITALIC, STRIKE, UNDERLINE = 1, 2, 4, 8
RECORDS, CHAT = "WhatsApp / Telegram records", "WhatsApp / Telegram table"
GRID = """\
+-------------------+-----+--------+------------------+
| name              | age | member | joined           |
+-------------------+-----+--------+------------------+
| john              | 12  | TRUE   | 2026-10-16       |
| Sara "S" | O'Neil |     | FALSE  | 2026-01-02T14:30 |
+-------------------+-----+--------+------------------+
"""


def text(case, rows, kind, names=BOLD, values=0):
    case.ws.Cells.Clear()
    case.put("A1", rows)
    first = case.ws.Range("A1")

    return case.run("svcTableExport.TableText", case.ws.Range(first, first.Cells(len(rows), len(rows[0]))), kind, names,
                    values)


def people(case, kind, names=BOLD, values=0):
    """The table of reshape's own export tests."""
    case.ws.Name = "People"
    case.put("A1", [["name", "age", "member", "joined"],
                    ["john", 12, True, 46311],
                    ['Sara "S" | O\'Neil', None, False, 46024 + 14.5 / 24]])
    case.ws.Range("D2").NumberFormat = "dd/mm/yyyy"
    case.ws.Range("D3").NumberFormat = "dd/mm/yyyy hh:mm"

    return case.run("svcTableExport.TableText", case.ws.Range("A1:D3"), kind, names, values)


def code(case):
    case.same(people(case, "JSON"), """\
[
  {
    "name": "john",
    "age": 12,
    "member": true,
    "joined": "2026-10-16"
  },
  {
    "name": "Sara \\"S\\" | O'Neil",
    "age": null,
    "member": false,
    "joined": "2026-01-02T14:30"
  }
]
""", "JSON")
    case.same(people(case, "Python"), """\
[
    {"name": "john", "age": 12, "member": True, "joined": "2026-10-16"},
    {"name": "Sara \\"S\\" | O'Neil", "age": None, "member": False, "joined": "2026-01-02T14:30"},
]
""", "Python")
    case.same(text(case, [["name", "first name", "عمر"], ["john", None, 12]], "JavaScript"),
              '[\n  {name: "john", "first name": null, عمر: 12},\n]\n', "JavaScript")
    case.same(text(case, [["a"], ["\\ \t \x01\nب"]], "Python"), '[\n    {"a": "\\\\ \\t \\u0001\\nب"},\n]\n', "escapes")


def sql(case):
    insert = 'INSERT INTO "People" ("name", "age", "member", "joined") VALUES '
    case.same(people(case, "SQL"), f"""\
CREATE TABLE "People" (
  "name" TEXT,
  "age" NUMERIC,
  "member" BOOLEAN,
  "joined" TIMESTAMP
);
{insert}('john', 12, TRUE, '2026-10-16');
{insert}('Sara "S" | O''Neil', NULL, FALSE, '2026-01-02 14:30');
""", "SQL")

    mixed = text(case, [['a "b"', "empty"], [5, None], ["x", None]], "SQL")
    case.same('"a ""b""" TEXT,\n  "empty" TEXT' in mixed and "VALUES ('5', NULL)" in mixed, True, mixed)

    case.ws.ListObjects.Add(1, case.ws.Range("A1:B3"), None, 1).Name = "Sales"
    named = case.run("svcTableExport.TableText", case.ws.Range("A1:B3"), "SQL", 0, 0)
    case.same(named.startswith('CREATE TABLE "Sales"'), True, "the Excel table's name")


def text_tables(case):
    case.same(people(case, "Text table"), GRID, "text table")
    case.same(people(case, CHAT), f"```\n{GRID}```\n", "chat table")
    case.same(people(case, "Markdown"), """\
| name | age | member | joined |
| --- | --- | --- | --- |
| john | 12 | TRUE | 2026-10-16 |
| Sara "S" \\| O'Neil |  | FALSE | 2026-01-02T14:30 |
""", "Markdown")
    case.same(text(case, [["a|b"], ["one\ntwo"]], "Markdown"), "| a\\|b |\n| --- |\n| one<br>two |\n", "line break")
    case.same(text(case, [["نص"], ["a\nب😀"]], "Text table"),
              "+------+\n| نص   |\n+------+\n| a ب😀 |\n+------+\n", "Arabic and emoji widths")


def records(case):
    case.same(people(case, RECORDS), """\
*name*: john
*age*: 12
*member*: TRUE
*joined*: 2026-10-16
----------
*name*: Sara "S" | O'Neil
*age*: 
*member*: FALSE
*joined*: 2026-01-02T14:30
""", "bold names")

    rows = [["n", "m"], ["ab", None]]
    case.same(text(case, rows, RECORDS, 0, BOLD + ITALIC + STRIKE), "n: *~_ab_~*\nm: \n", "markers, none on a blank")
    case.same(text(case, [["n"], ["a😀"]], RECORDS, 0, UNDERLINE), "n: a\u0332😀\u0332\n", "underline")


def names(case):
    got = text(case, [["Name", "Name", "Name (2)", None], [1, 2, 3, 4]], RECORDS, 0)
    case.same(got, "Name: 1\nName (3): 2\nName (2): 3\nColumn4: 4\n", "repeated and blank names")


def values(case):
    case.put("A1", [["v"], [0.5], [-0.25], [1234.5], ["007"], ["=1/0"], [0.5], [1.25], [0.000011574 * 45], [0.5]])
    case.ws.Range("A3").NumberFormat = "0%"
    case.ws.Range("A4").NumberFormat = "#,##0.00"
    case.ws.Range("A5").NumberFormat = "@"
    case.ws.Range("A5").Value = "007"
    case.ws.Range("A7").NumberFormat = "hh:mm"
    case.ws.Range("A8").NumberFormat = "[h]:mm"
    case.ws.Range("A9").NumberFormat = "h:mm:ss"
    got = case.run("svcTableExport.TableText", case.ws.Range("A1:A10"), RECORDS, 0, 0)
    case.same([line[3:] for line in got.split("\n") if line.startswith("v: ")],
              ["0.5", "-0.25", "1234.5", "007", "#DIV/0!", "12:00", "30:00", "00:00:45", "0.5"], "values")


def left_out(case):
    rows = [["a", "b", "c"], [1, 2, 3], [None, None, None], [4, 5, 6], [7, 8, 9]]
    case.put("A1", rows)
    case.ws.Range("B1").EntireColumn.Hidden = True
    case.ws.Range("A1:C5").AutoFilter(1, "<>4")
    got = case.run("svcTableExport.TableText", case.ws.Range("A1:C5"), RECORDS, 0, 0)
    case.same(got, "a: 1\nc: 3\n----------\na: 7\nc: 9\n", "hidden rows and columns, blank rows")
    case.same(text(case, [["a"], [None]], RECORDS), "", "nothing under the names")


CASES = {
    "copy_as/code": code,
    "copy_as/sql": sql,
    "copy_as/text tables": text_tables,
    "copy_as/records": records,
    "copy_as/names": names,
    "copy_as/values": values,
    "copy_as/left out": left_out,
}
