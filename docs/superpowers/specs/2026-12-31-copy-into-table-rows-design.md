# Copy into a table: rows on demand (Advanced Copy)

Status: approved 2026-12-31. The three lines marked "found while planning" came after that. "Decided" is what the project owner chose; "my call" is the designer's
choice. It replaces the **Map** part of [the first design](2026-12-28-copy-into-table-design.md). The
copy rules and messages there stay.

## Intent

Linking a column takes up to five clicks today: find its line, click it, then use two shared lists under
the map. The mapping is different each time, so the time goes into making it. The user adds a row for
each column to fill, and sets everything in that row.

**What would make it a failure even if it works:** a new row that is no faster to fill than a line of
the old map, or a row that is ignored without the user being told.

**Not included:** saved mappings (decided: the mapping is different each time), and changing the order of
the rows.

## Approaches

| Approach | Good | Costs |
|---|---|---|
| **Rows on demand (decided)** | No limit; each choice is changed where it shows | A class module, and a change to the build script |
| 12 ready-made rows, revealed by Add | No controls made while the form is open | A limit, and the same code per row |
| One entry line above a list | Least code | A row is edited away from where it shows |

## The window

Source, Into the table, Key, Join with, Not found, Copy and Close stay as they are. A frame that scrolls
takes the place of the map and of the two lists under it:

```
Table column        Takes from          When filled
[Paid          v]   [Paid          v]   [Keep    v]   x
[Notes         v]   [Remarks       v]   [Join    v]   x
[ Add ]
```

- **Start (decided later on 2026-12-31):** a row for each table column with the name of a source column,
  capital or small letters alike, on Keep. One empty row when there is none. Choosing another table starts
  again so.
- **Add (decided):** makes an empty row at the end, scrolls to it and puts the cursor in its first list.
  It is off when there are as many rows as table columns without the key (found while planning).
- **x:** removes the row, and the rows below move up. Removing the only row empties it.
- **Table column:** the columns that are neither the key nor in another row, in table order.
- **Takes from:** every source column. Two rows may take the same one, as today.
- **Same name (suggested, not objected to):** choosing a table column fills an empty Takes from with the
  source column of the same name, capital or small letters alike. A choice already made is not changed.
  A source filled in this way follows the table column until the user picks one: typed letters and arrow
  keys pass over other columns first (found while planning).
- **When filled:** Keep at first, then Replace, Sum or Join, in today's list order.
- **Keyboard:** typing letters picks from a list. Tab goes through the three lists of a row, then to the
  next row, then to Add. The x is for the mouse only, so that Tab does not stop there (my call).
- **Join with** is on when a row uses Join, as today.

## Rules

1. Copy ignores a row with both columns empty.
2. A row with only one of the two chosen stops the copy: "Row 2 is not complete: choose both columns, or
   remove it." The cursor goes to that row (my call).
3. No complete row: "Add at least one column to copy."
4. Choosing as the key a column that a row already uses empties that row's table column, so rule 2
   catches it (my call: today such a link is dropped without a word). This happens on leaving the key
   list, or on Copy, so that arrow keys passing over a column empty nothing (found while planning).
   A row the form added by itself, and the user has not changed, is removed instead: the key has the same
   name on both sides most of the time, and its row would stop every copy (my call).
5. A cancelled copy leaves the window open with its rows.

## For the builder

- **First, a throwaway test in Excel:** lists made in a scrolling frame while the form is open get their
  events, take typed letters, follow the Tab order, and can have the other rows' lists refilled from
  their own Change event. If one fails, stop and come back to the owner.
- `svcTransfer.CopyIntoTable` does not change: the form still gives it one source column and one rule per
  table column.
- One row is one instance of a new class in `src/advanced-copy/`. It holds its controls and passes their
  events to `frmTransfer`. Break the links between form and rows on closing, or the form stays in memory.
- New controls take the font of the form's other controls: the build script sets it only on those that
  exist at build time.
- `tools/copy_into_table.py` imports and removes the class too, also from a published file that does not
  have it yet. It puts the button on the Lookups tab again, and `form_grid.py` has arranged that tab
  since: a new build must keep that arrangement and its keys.
- `tests/advanced-copy/copy_into_table_form.py` works through `lstMap`, `cboTakes` and `cboFilled`:
  change it to work through rows. Keep its cases, and add: add and remove, the same-name fill, used
  columns leaving the lists, a half-filled row, a key taken from a row, and more rows than fit.
- README step 3 and the CHANGELOG's Unreleased part get the change. `addins/` changes only when published.
