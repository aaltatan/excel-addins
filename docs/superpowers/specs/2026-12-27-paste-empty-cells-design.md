# Paste into empty cells (Advanced Copy)

## Intent

Paste copied values into a range that is partly filled, without overwriting what is already there.

## What it does

- A new button on the Copy tab, **Paste into empty cells [Shift+V]**, under "Paste into visible rows [V]".
- Each copied value belongs to one cell, as in "Paste into visible rows". If that cell is filled, it
  keeps its content and the copied value is dropped. The rows stay lined up with the source.

  | Copied | Cell before | Cell after |
  |---|---|---|
  | A | | A |
  | B | kept | kept |
  | C | | C |

- Rows hidden by a filter are skipped and take no copied value, as in "Paste into visible rows".
- A cell is empty only if it holds nothing. A formula counts as filled, even if it shows nothing. So
  do 0, a space and an error.
- If every target cell is filled, nothing changes and a message says "No empty cells to paste into."
- Ctrl+Z takes the pasted values out again.
- "Paste into visible rows" works as before.

## Kept cells are never written

The shared write code can write a whole block at once, kept cells included. That loses formatting
inside a cell (one bold word) and rounds currency cells to four decimals. This paste, and its undo,
write only the cells that receive a value. The other tools keep the faster block write.

## Not included

- Moving a dropped value to the next empty cell.
- Reporting how many values were dropped.
- Pasting formats or formulas: like the existing paste, it pastes text and numbers.

## Approaches

1. **Separate button (chosen):** one key, and no setting to forget. One more button on the tab.
2. Tickbox under the existing button: slightly less to build, but it needs a tick for every paste,
   or `V` changes meaning when the tick is remembered.

Always skipping was ruled out: the overwriting paste would be lost.

## What changes

- `addins/Advanced Copy.xlam`, edited from the live file right before saving, because other sessions
  edit it too:
  - `svcPaste`: `PasteIntoVisible` can leave filled cells alone.
  - `coreRange`, `coreUndo`: an option to write only the changed cells, off by default.
  - `frmAdvancedCopy`: the button and its key.
- `tests/advanced-copy/paste.py`: lined-up rows, several columns, hidden rows, formulas, all filled,
  kept currency and formatting, undo, and the existing paste.
- The Reconciler takes `coreRange` and `coreUndo` from this add-in when it is built, so its tests are
  run again. Its published file does not change.

## Left to the builder

The exact position of the button, and the names of the new options in the code.
