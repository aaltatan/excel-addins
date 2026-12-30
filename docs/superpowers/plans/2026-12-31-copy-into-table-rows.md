# Copy into a Table: Rows on Demand Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Replace the map list of Copy into a table with rows the user adds, each set in place.

**Architecture:** A scrolling frame in `frmTransfer` holds rows of controls made while the form is open;
one `clsTransferRow` per row passes their events to the form. Row n is always the n-th from the top:
removing one moves the values below it up and hides the last row, and Add shows a hidden row before it
makes a new one. So no control is ever deleted, which is not safe inside its own event. The form turns
the rows into the two arrays `svcTransfer.CopyIntoTable` already takes.

**Tech Stack:** VBA, MSForms, Excel 16, Python with pywin32 through `uv`.

**Spec:** `docs/superpowers/specs/2026-12-31-copy-into-table-rows-design.md`

## Global Constraints

- `svcTransfer.bas` does not change. `addins/` does not change: publishing waits for the owner.
- Work in a worktree on a new branch: `main` holds the owner's uncommitted Date Picker and CHANGELOG
  changes. Copy this plan and the spec into it. Never stage the owner's changes.
- "When filled" starts on Keep; list order Replace, Sum, Join, Keep. Nothing is linked at the start.
- Source files hold only characters of the system code page. Blank line between statements, and before
  and after each block.
- Run: `uv run --no-project --with pywin32 python tools/<script>.py`

## Review Focus

1. Typing or arrowing through Table column passes over "Paid" on the way to "Note": Takes from must not
   stay on Paid (Task 2, `same_name`).
2. Arrowing through the key list passes over a column in use: no row is emptied until the key list is
   left (Task 2, `key_takes_column`).
3. More rows than fit: Add scrolls to the new row, and Tab into a row out of sight shows it (Task 1 by
   hand; Task 2, `many_rows`).
4. Removing a middle row: the other rows keep their own source and rule, not their neighbour's (Task 2,
   `removing`).
5. Closing and opening again: the new window has one empty row and nothing from before (Task 2,
   `reopened`).

### Task 1: Throwaway test in Excel

**Files:** only in the scratchpad; nothing is kept.

- [ ] **Step 1:** Build a small workbook by script: a form with a Frame (`ScrollBars` vertical) and a
  class holding `Public WithEvents` ComboBoxes made with `frame.Controls.Add("Forms.ComboBox.1", ...)`.
- [ ] **Step 2:** Check each point, with the form shown for 2 to 4:
  1. Setting `.Value` on a made list fires its `Change`, also when the form was never shown.
  2. A typed letter picks from a `fmStyleDropDownList` list.
  3. Tab goes column, source, rule, next row, then the Add button after the frame; a remove button with
     `TabStop = False` is passed over.
  4. `KeyUp` arrives in the list that Tab enters, and setting `ScrollTop` there shows its row.
  5. Refilling the other rows' `.List` inside one row's `Change` keeps their values once set again by
     `ListIndex`.
- [ ] **Step 3:** If 1, 2, 3 or 5 fails, stop and go back to the owner. If only 4 fails, say so and go on:
  the frame can still be scrolled with the mouse.

### Task 2: The rows

**Files:**
- Create: `src/advanced-copy/clsTransferRow.cls`
- Modify: `src/advanced-copy/frmTransfer.json`, `src/advanced-copy/frmTransfer.vba`,
  `tools/copy_into_table.py`
- Test: `tests/advanced-copy/copy_into_table_form.py`

**Interfaces:**

```vb
' clsTransferRow: the controls cboColumn<n>, cboFrom<n>, cboRule<n>, btnRemove<n>
Public Sub Create(ByVal owner As frmTransfer, ByVal area As MSForms.Frame, ByVal number As Long)
Public Sub Detach()                     ' drops the link to the form
Public SourceGuessed As Boolean         ' Takes from was filled by the same name

' frmTransfer, called by the rows
Public Sub ColumnChosen(ByVal number As Long)
Public Sub SourceChosen(ByVal number As Long)
Public Sub RuleChosen(ByVal number As Long)
Public Sub RemoveRow(ByVal number As Long)
Public Sub ScrollToRow(ByVal number As Long)
' frmTransfer, public for the tests
Public Sub btnAdd_Click()
Public Sub ApplyKey()                   ' also from cboTargetKey_Exit and at the start of btnCopy_Click
```

- [ ] **Step 1: Change the test helpers.** `Fill`, `Shown` and `IsEnabled` stay. `Choose` goes. `Map`
  gives the visible rows as `column<source:rule`, joined with `|` (one empty row is `<:Keep`).
  `link(run, row, column, source, filled="Replace")` fills the three lists of a row. New probes:
  `AddRow` (`btnAdd_Click`), `Remove(number)` (`RemoveRow`), `LeaveKey` (`ApplyKey`), `Choices(name)`
  (a list's items joined with `|`), `RowInSight(number)`. `LinkPaid` fills row 1: paid, Paid, Replace.
- [ ] **Step 2: Move the existing cases to rows**, with the values they check now. In `starting_map` the
  map is `<:Keep`, and `optCancel`, `txtJoin` keep their defaults. In `refusals`, "nothing linked" gives
  `Add at least one column to copy.`, and the `(not copied)` part goes: that choice no longer exists.
  `other_key` is replaced by `key_takes_column`.
- [ ] **Step 3: Add these cases** (table columns Id, Name, paid, Total, Note; key Name):

| Case | Does | Expects |
|---|---|---|
| `same_name` | row 1 column `paid` | `paid<Paid:Keep` (letter case ignored) |
| | then column `Note` | `Note<:Keep`: the guess does not stay |
| | source `Memo`, then column `Total` | `Total<Memo:Keep`: the user's choice stays |
| `used_columns` | row 1 `paid`, Add | choices of row 2: `Id\|Total\|Note`; of row 1: `Id\|paid\|Total\|Note` |
| | Add until it is off | 4 rows, `btnAdd` off |
| `removing` | rows paid/Paid/Sum, Total/Total/Replace, Note/Memo/Join; remove 2 | `paid<Paid:Sum\|Note<Memo:Join`, `txtJoin` on, `Total` is a choice again |
| | remove 2, then 1 | `<:Keep`, `txtJoin` off |
| | Add | row 2 is `<:Keep`, nothing left from before |
| `half_filled` | row 1 paid/Paid, row 2 Note with no source; Copy | `Row 2 is not complete: choose both columns, or remove it.`; table unchanged, rows kept |
| | row 2 source only | the same message |
| | row 2 empty | `2 cells written.` |
| `key_takes_column` | row 1 paid/Paid; key `paid`, then `Id`, then `LeaveKey` | `paid<Paid:Keep`, and `Name` is a choice |
| | key `paid`, Copy | the message for row 1, map `<Paid:Keep` |
| `other_table` | a second table; link row 1, Add, choose the other table | `<:Keep`, one row, both keys empty |
| `many_rows` | a table of 12 columns; Add until off | 11 rows, the last in sight; `ScrollToRow 1` shows the first |
| `reopened` | link two rows, `OpenWindow` again | `<:Keep` |

- [ ] **Step 4:** Run `check.py advanced-copy copy_into_table_form`. Expected: every case but `own_row`
  is wrong (the published form has no rows).
- [ ] **Step 5: The build script.** The published file has the button, its handler and the grid, so
  `copy_into_table.py` now only replaces `svcTransfer`, `clsTransferRow` and `frmTransfer`: delete
  `CHANGES` and the code for the button and the tab's size. Removing passes over a module the file does
  not have. The form's font still comes from `btnFromTo` on `pgLookups`. Write the class file with the
  header lines that VBA exports (`VERSION 1.0 CLASS` ... `Attribute VB_Name = "clsTransferRow"`).
- [ ] **Step 6: The form's layout.** In `frmTransfer.json` remove `lstMap`, `lblTakes`, `cboTakes`,
  `lblFilled`, `cboFilled`. Add, between the head labels and `lblJoin` (Tab order): Frame `fraRows`, no
  caption, left 6, top 85, width 356, height 116; CommandButton `btnAdd`, "Add", left 6, top 205, width
  70, height 20. Move the head labels over their lists.
- [ ] **Step 7: The class.** Rows are 19 high. Inside the frame: column left 0 width 130, source left 133
  width 130, rule left 266 width 56, remove ("x", `TabStop = False`, tip "Remove this row") left 325 width
  14. Copy the tips of the old lists, and the font of `cboSheet`. `KeyUp` of each list calls
  `ScrollToRow`.
- [ ] **Step 8: The form.** `takesFrom`, `filledRules`, `lineColumns`, `NOT_COPIED` and the map code go;
  the rows' lists are the only state, and `btnCopy_Click` makes the arrays from them.
  - One `RefreshRows` refills each row's column list (all but the key and the other rows' columns, own
    choice set again by `ListIndex`), and sets `btnAdd`, `lblJoin`, `txtJoin` and the frame's
    `ScrollHeight`. `filling` is True during it, and the events do nothing then.
  - `btnAdd` is off when there are as many rows as table columns without the key.
  - Order of checks in `btnCopy_Click`: table and both keys (today's message), `ApplyKey`, half-filled
    rows (then focus on the empty list, only when the form is visible), no complete row, then as today.
  - `UserForm_QueryClose` calls `Detach` on every row and drops them.
- [ ] **Step 9:** Run `copy_into_table.py`, then `check.py advanced-copy copy_into_table`. Expected:
  `WRONG: 0`, `own_row` and the engine's cases included.
- [ ] **Step 10:** Open the built form with a table of 12 columns and take a picture. Check that the lists
  line up under their heads, nothing is cut by the scroll bar, and a mapping can be made by keyboard only.
- [ ] **Step 11: Commit** `src/`, `tools/` and `tests/`: "Copy into a table: rows added on demand".

### Task 3: Whole check and docs

**Files:** `README.md` (step 3 of Copy into a table), `CHANGELOG.md` (Unreleased, Changed)

- [ ] **Step 1:** README step 3 becomes: "Press **Add** for each column you want to fill, and choose in its
  row the table column, what it takes, and what a filled cell does: Keep (the default), Replace, Sum or
  Join. A source column with the same name is filled in. **x** removes a row; the columns without a row
  are not touched."
- [ ] **Step 2:** CHANGELOG: "**Advanced Copy:** in Copy into a table, you add a row for each column to
  copy and set it there, instead of choosing a line in a list of all the columns."
- [ ] **Step 3:** Run `check.py advanced-copy`. Expected: `WRONG: 0`.
- [ ] **Step 4: Commit** both files and the spec and plan: "Document the rows of Copy into a table".
