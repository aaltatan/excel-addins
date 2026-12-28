# Copy into a table (Advanced Copy)

Status: approved 2026-12-28. "Decided" is what the project owner chose; "my call" is the
designer's choice.

## Intent

"From / to a table" writes one value per selected row and needs the table column's number beside it.
This tool copies several columns at once from an ordinary (wide) table into another table, matching
the rows by a key. If one record has no match, nothing is written. The idea is reshape's "Transfer
values" step.

**What would make it a failure even if it works:** a half-written table, or a record left out without
the user being told.

**Not included:** keys of several columns, loose key matching, adding missing records as new rows, a
source in another workbook, and saved maps. "From / to a table" stays as it is.

## Approaches

| Approach | Good | Costs |
|---|---|---|
| **New window with a map list (decided)** | Shows every target column, suits wide tables | One new form |
| Fixed rows on the Lookups tab | No extra window | About 6 columns, on a busy tab |
| Map typed as text | Least code | Exact names must be typed |

## The window

A new button on the Lookups tab, **Copy into a table**, opens it. It has a row of its own at the end,
so that it does not look like a part of "From / to a table" (decided after trying it).

- **Source:** the selected cells, first row = headers. With one cell selected, the Excel table around
  it, else the block of filled cells around it (my call). The window shows the address.
- **Target:** an Excel table of the active workbook, by sheet and table name.
- **Key (decided: one column):** a target column = a source column. Both start empty (my call, as
  the map does).
- **Map:** one line per target column except the key: its name, the source column, and what a filled
  cell does. Click a line, then change it in the two lists below.
- **Linked at the start (decided after trying it):** nothing, also when the headers are the same. The
  user links column by column, and may copy only one.
- **When filled, per column (decided):** Replace (default), Sum, Join, Keep. One join separator for
  all columns, `, ` at first; `\n` is a new line.
- **Record not found (decided):** Cancel everything (default), or Skip it and copy the rest.

## Rules

1. Everything is checked and worked out in memory first. The table is written once, at the end, so a
   cancelled copy has written nothing.
2. Keys match exactly, type included: `12` is not `"12"` (as in the current tool).
3. A key found several times in the target: every such row is written. Several times in the source:
   the rows apply in order, so Sum adds them all and Replace keeps the last.
4. An empty source key: the row is ignored. An empty source value, or `""` from a formula: changes
   nothing. An empty target cell takes the value, whatever "When filled" says.
5. Sum needs two numbers. Otherwise everything is cancelled, also with Skip.
6. An error cell (`#N/A`) in the source key or in a value to copy cancels everything, also with Skip
   (my call: the current tool ignores it silently).
7. A record is missing when its key is not in the target, even if its mapped values are all empty (my
   call: reshape ignores that case).
8. A target cell with a formula counts as filled. Replace, Sum and Join put a value in its place.
9. Columns not in the map, and their formulas, are not touched. Hidden and filtered rows are written
   too.
10. A text over 8,192 letters cancels everything (found while building): Ctrl+Z could not put such a
    table back, and Excel cuts a text at 32,767 letters without an error.

## Messages

- **Cancelled:** why, and the first 10 records with their source cell, then "and N more". The window
  stays open, so the map is not lost.
- **Done:** the number of cells changed and, with Skip, how many records were left out and the first
  10 of them.
- **Not started:** no target table, a source without data rows, two source columns with the same
  header, no key, or no linked column.

Ctrl+Z puts the table back after a copy. Over 2 million cells it can't, and the window asks first, as
the other tools do.

## For the builder

- The work goes in a new module `svcTransfer` and a new form `frmTransfer`, with their source in
  `src/advanced-copy/`. A script in `tools/` adds them to `build/Advanced Copy.xlam`, as
  `similar_names.py` did. `addins/` changes only when published.
- Write through `coreRange.WriteChanged`, which also keeps the cells for Ctrl+Z.
- Tests in `tests/advanced-copy/`: each rule above, a cancelled copy leaving every cell and formula
  as it was, Ctrl+Z, and the form's starting map.
- README and CHANGELOG get a short entry.
