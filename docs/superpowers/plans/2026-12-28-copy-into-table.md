# Copy into a Table Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Copy mapped columns of a wide range into an Excel table, matched by one key, all or nothing.

**Architecture:** `svcTransfer` works everything out in memory, then writes once through
`coreRange.WriteChanged`. `frmTransfer` makes the map. `tools/copy_into_table.py` adds both, and a
button, to a copy of the published add-in in `build/`.

**Tech Stack:** VBA, Excel 16, Python with pywin32 through `uv`.

**Spec:** `docs/superpowers/specs/2026-12-28-copy-into-table-design.md`

## Global Constraints

- `addins/` is not changed: publishing waits for the owner.
- A cancelled copy leaves every value and formula as it was.
- Default separator `, `; `\n` is a new line. Messages list the first 10 records, then "and N more".
- Source files hold only characters of the system code page. Blank line between statements.
- Run: `uv run --no-project --with pywin32 python tools/<script>.py`

## Review Focus

1. Ctrl+A in a table selects its cells without the header row: the headers are still found (Task 1).
2. The source table has a totals row: "Total" is not taken for a missing record (Task 1).
3. The target sheet is protected: refused before anything is written (Task 1).
4. Dates and currency: a copied date stays a date, a price keeps its decimals (Task 1).
5. The write itself fails midway (a joined text over 32,767 characters): the table is put back (Task 1).

### Task 1: The engine

**Files:** create `src/advanced-copy/svcTransfer.bas`, `tools/copy_into_table.py`,
`tests/advanced-copy/copy_into_table.py`; modify `tools/similar_names.py` (`apply_changes` takes the
list of changes).

**Interfaces (produces):**

```vb
Public Const WHEN_REPLACE = 0, WHEN_SUM = 1, WHEN_JOIN = 2, WHEN_KEEP = 3   ' As Long
Public Function SourceRange(ByVal selected As Range) As Range        ' with its header row
Public Function SourceProblem(ByVal source As Range) As String       ' "" or why it can't be used
Public Function HeadersOf(ByVal source As Range) As Variant          ' 0-based texts
' sourceColumns / whenFilled: 0-based, one per target column; source column 0 = not copied.
' Gives Array(copied As Boolean, message As String).
Public Function CopyIntoTable(ByVal source As Range, ByVal target As ListObject, ByVal sourceKey As Long, _
    ByVal targetKey As Long, ByVal sourceColumns As Variant, ByVal whenFilled As Variant, _
    ByVal joinSeparator As String, ByVal skipMissing As Boolean) As Variant
```

- [x] Write a case for each spec rule and each Review Focus line; run them: they fail (no `svcTransfer`).
- [x] Write the module and the build script; run `check.py advanced-copy copy_into_table/`: `WRONG: 0`.

### Task 2: The window

**Files:** create `src/advanced-copy/frmTransfer.json`, `src/advanced-copy/frmTransfer.vba`,
`tests/advanced-copy/copy_into_table_form.py`; modify `tools/copy_into_table.py` (form, button,
click handler).

**Interfaces:** `frmTransfer.Prepare(source As Range) As String` fills the window, "" or why it can't
open. `frmAdvancedCopy.btnTransfer_Click` calls `SourceRange`, `Prepare`, `Show`, then `FinishTool`
(which registers Ctrl+Z).

- [x] Write cases: starting map (same names linked, formula columns not, key left out), changing a
  line, a cancelled copy keeps the window and the map, a done copy closes it, the refusals, no
  overlapping controls. Run them: they fail.
- [x] Write the form and the button; run the cases: `WRONG: 0`.
- [x] Look at the window once in a picture.

### Task 3: Whole check and docs

- [x] Run every `advanced-copy` case: `WRONG: 0`.
- [x] Add a line to `CHANGELOG.md` (Unreleased) and a short section to `README.md`.
