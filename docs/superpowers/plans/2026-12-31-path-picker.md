# Path Picker Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A new add-in that writes the path of a picked file or folder into the active cell, in Windows or Git Bash format.

**Architecture:** `frmPathPicker` opens the Windows dialogs and calls `svcPath`, which converts the paths and
writes them with `coreRange.WriteChanged`, so `coreUndo` can put the old cells back. `tools/build.py` builds it.

**Tech Stack:** VBA, MSForms, Excel 16, Python with pywin32 through `uv`.

**Spec:** `docs/superpowers/specs/2026-12-31-path-picker-design.md`

## Global Constraints

- Work on the branch `path-picker`, in its own worktree: `main` holds the owner's uncommitted changes.
- Source files hold only characters of the system code page. Blank line between statements, and before
  and after each block.
- Run: `uv run --no-project -p 3.13 --with pywin32 python tools/<script>.py`

## Review Focus

1. Several files on merged cells: Excel would drop all but the first without a word, so it is refused (`merged`).
2. The active cell is on a protected sheet: a message, nothing written, the form stays (`protected`).
3. Ctrl+Z after paths replaced a formula and a number: both come back (`undo`).
4. Cancel in the dialog: nothing written, the form stays open (`cancel`).
5. Names with Arabic letters, spaces, `'` or `#`: kept letter for letter (`bash_path`, `write`).

### Task 1: The add-in

**Files:** create `src/path-picker/{svcPath.bas,uiAddin.bas,ThisWorkbook.vba,frmPathPicker.json,frmPathPicker.vba}`
and `tests/path-picker/path.py`; add `path-picker` to `ADDINS` in `tools/build.py`.

**Interfaces:**
- `svcPath.BashPath(ByVal windowsPath As String) As String`
- `svcPath.WritePaths(ByVal firstCell As Range, ByVal paths As Collection, ByVal asBash As Boolean)`
- `uiAddin.show_pp`, `uiAddin.UndoLastTool`

- [ ] Write the tests; `tools/check.py path-picker` fails.
- [ ] Write the add-in; `tools/build.py path-picker`, then `tools/check.py path-picker` prints `WRONG: 0`.
- [ ] By hand, in a separate Excel: the form's look, F and D, the two Windows dialogs.

### Task 2: Documents and the published file

- [ ] `README.md` (table, eleven add-ins), `CHANGELOG.md` (Added), `tools/build.py path-picker --publish`.
