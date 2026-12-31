# Long List to Table Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task.
> Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A button in Advanced Copy that builds a table of rows and columns from a long list.

**Architecture:** `svcPivot` turns the list into an array, writes that array into empty cells, or gives it as text. The
button in `frmAdvancedCopy` reads the options and calls it. `tools/pivot.py` puts both into a copy of the published
file, and `form_grid.py` gives the button its place and key.

**Tech Stack:** VBA, MSForms, Excel 16, Python with pywin32 through `uv`.

**Spec:** `docs/superpowers/specs/2026-12-31-long-list-to-table-design.md`

## Global Constraints

- `addins/` does not change: publishing waits for the owner. No commits unless the owner asks.
- Source files hold only characters of the system code page. Blank line between statements, and around each block.
- Run: `uv run --no-project --with pywin32 python tools/<script>.py`

## Review Focus

1. Currency amounts with more than 4 decimals keep them (`pivot/values`).
2. An empty cell and a formula that gives "" are the same label (`pivot/blanks`).
3. A target with merged cells, or too near the edge of the sheet, is refused (`pivot/refusals`).
4. A list with so many different titles that no sheet holds them is refused before anything is written
   (`pivot/refusals`).
5. Times are plain numbers for Excel, so they are added like numbers (`pivot/values`).

### Task 1: The table

**Files:** create `src/advanced-copy/svcPivot.bas`, `tools/pivot.py`, `tests/advanced-copy/pivot.py`; modify
`src/advanced-copy/svcTransfer.bas` (`ExactValues` and `LONGEST_TEXT` become Public), `tools/copy_into_table.py`
(`remove_older` takes the names).

**Interfaces (produces):**

```vb
' Array(problem, table): problem is "" or why there is no table
Public Function TableOf(ByVal source As Range, ByVal hasTitles As Boolean, ByVal sumNumbers As Boolean, _
                        ByVal separator As String) As Variant
' "" or why nothing was written
Public Function WriteTable(ByVal corner As Range, ByVal table As Variant) As String
' the table for the clipboard
Public Function TextOf(ByVal table As Variant) As String
```

- [x] Write the cases `sums`, `joins`, `values`, `blanks`, `labels`, `problems`, `writes`, `refusals` and `text`.
- [x] Run them against the published file and see them fail: `tools/check.py advanced-copy pivot/`.
- [x] Write the module and the build script, run `tools/pivot.py`, and see the cases pass.

### Task 2: The button

**Files:** modify `tools/form_grid.py` (`TOOLS`, `PAGES`), `tools/pivot.py` (controls and `btnPivot_Click`),
`tests/advanced-copy/form_grid.py` (another key without a tool); create `tests/advanced-copy/pivot_form.py`.

**Controls on `pgCopy`:** `btnPivot` (key Q), `optPivotCells` (on), `optPivotClipboard`, `chkPivotTitles` (on),
`optPivotSum` (on), `optPivotJoin`, `lblPivotSeparator`, `txtPivotSeparator` (", ").

- [x] Write the cases `start`, `into_cells`, `clipboard`, `cancelled` and `refused`.
- [x] Add the button, build, and see them pass.
- [x] Run every case: `tools/check.py advanced-copy` prints `WRONG: 0`.
- [x] Look at the Copy tab in a picture of the real window.

### Task 3: Documents

- [x] README: a part "Long list to table (Advanced Copy)". CHANGELOG: an Unreleased part.
