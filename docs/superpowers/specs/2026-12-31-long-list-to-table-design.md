# Long list to table (Advanced Copy)

Status: approved 2026-12-31. The line marked "found while building" came after that. "Decided" is what the project owner chose; "my call" is the designer's choice.

## Intent

**Copy as long list** (U) turns a cross table into lines. This new tool does the reverse: it builds a table of
rows and columns from a long list, and puts together the lines that land in the same cell.

| Name | Month | Amount |
|---|---|---|
| Ali | Jan | 10 |
| Ali | Jan | 5 |
| Ali | Feb | 7 |
| Sara | Jan | 20 |

becomes, with Sum:

| Name | Jan | Feb |
|---|---|---|
| Ali | 15 | 7 |
| Sara | 20 | |

**What would make it a failure even if it works:** a wrong total without a message, or filled cells that are
overwritten.

**Not included:** choosing the columns in a window (decided: the lists always have the same order), totals, other
calculations such as average or count, sorting, and a result that follows later changes in the list. The existing
tools do not change.

## Approaches

| Approach | Good | Costs |
|---|---|---|
| Write into cells | Codes and dates stay as they are; Ctrl+Z | One more click |
| Clipboard | Pastes anywhere | Excel reads the text again: `007` becomes `7` |
| **Both, as a choice (decided)** | The user picks each time | One more option, and both ways to test |

Extending **Write long list back** (Shift+U) was ruled out: it fills a table that is already there.

## On the Copy tab

A band of its own under Copy as long list. The tab has room, so the window keeps its size (my call: the names,
the key Q and the starting choices).

```
[ Long list to table ]   (o) Into cells   ( ) Clipboard   [x] First row is titles
 [Q]  Rows and columns    (o) Sum          ( ) Join        Separator [,  ]
```

- **Into cells / Clipboard (decided):** starts on Into cells.
- **Numbers, Sum or Join:** starts on Sum.
- **Separator:** goes between joined values. Starts as a comma and a space; `\n` is a line break, as in Copy into
  a table.
- **First row is titles:** starts on. The titles of the label columns then stand over them in the result. When it
  is off, those cells stay empty.

## Rules

1. The last column is the value, the one before it gives the titles across the top, and all the columns before
   that label the rows (decided). Fewer than three columns stops the tool.
2. Rows and columns come in the order in which they first appear.
3. Labels match only when they are exactly the same: the number 12 is not the text "12", and "ali" is not "Ali".
4. Several values in one cell: with Sum, they are added when all of them are numbers, decimals too. In every other
   case they are joined in list order. Dates are never added.
   Times are plain numbers for Excel, so they are added. The result has no number formats: format hours or money
   after it (found while building).
5. A single value is not changed: a text code keeps its zeros, and a date stays a date.
6. An empty value adds nothing, but its row and column still appear. Fully empty lines are skipped. A line without
   a title for its column goes under "(blank)".
7. Hidden rows are read too, as in Copy as long list. The README says so.
8. An error cell in the list stops the tool, and the message names the cell. So does a joined text over 8192
   letters, which Ctrl+Z could not keep.

**Into cells:** the tool asks for the top left cell; Cancel changes nothing. It writes nothing, and says why, when a
cell it needs is not empty, the sheet is protected, or the table does not fit on the sheet. Ctrl+Z removes the
table.

**Clipboard:** columns are separated by tabs. A value with a tab, a line break or a quote is put in quotes, so that
it stays in one cell. Dates go as `2026-12-31`, so that day and month cannot change places. Codes still lose their
zeros on pasting, and the tooltip says so.

## For the builder

- The list must be in separate columns. The text that Copy as long list makes with its comma lands in one column
  when pasted, so it has to be split first (Data > Text to Columns).
- The work goes into a new module in `src/advanced-copy/`, which returns the table as an array. The form only reads
  the options, and writes through `coreRange.WriteChanged` or `coreClipboard.SetText`.
- `tools/form_grid.py` gets the button in `TOOLS` and `PAGES`. The key Q is what `tests/advanced-copy/form_grid.py`
  uses as "a key without a tool": give that check another key.
- Tests: sum, join, mixed values, decimals, dates, codes with zeros, empty values, titles on and off, several label
  columns, an error cell, a filled target, Ctrl+Z, and a clipboard result pasted back into Excel.
- README and the CHANGELOG get the tool. `addins/` changes only when published.
