# Path Picker: design

Status: approved (2026-12-31)

## Why

Typing or pasting a file or folder path into a cell is slow, and a path for Git Bash must be rewritten
by hand. Path Picker picks it in the normal Windows dialog and writes it in the format chosen.

## Decided by the user

- A new add-in that puts a file or folder path into the sheet, in Windows or bash format.
- Bash means Git Bash: `/c/Users/me/file.txt`.
- A small form with one shortcut, a Windows / Bash choice, and File and Folder buttons that open
  Windows' own dialogs.

## Behaviour (proposed)

- **Ctrl+Shift+H** opens the form. The format last used is selected.
- **File…** (key F) picks one or more files. **Folder…** (key D) picks one folder. **Esc** closes the form.
- The path goes into the active cell. Several files go down the column from there, one per row, hidden
  rows included.
- Filled cells are replaced without a question. **Ctrl+Z** puts them back.
- After writing, the form closes. Cancel in a dialog returns to the form, and nothing is written.
- With no worksheet active, or on a protected sheet, a message says why nothing was written.

| Picked | Windows | Bash |
|---|---|---|
| `C:\Users\me\my file.txt` | as picked | `/c/Users/me/my file.txt` |
| `C:\` | as picked | `/c/` |
| `\\server\share\a.txt` | as picked | `//server/share/a.txt` |
| an `https://` address (a cloud location) | as picked | as picked |

Paths are plain text, without quotes or `\` before spaces.

## Not included

WSL paths (`/mnt/c`), quoting, relative paths, converting paths already in cells, links to the files.

## Approaches

1. **Small form (chosen by the user):** one shortcut and the Windows dialogs, for one extra step.
2. **Shortcuts only:** no form, but up to four more shortcuts beside the nine in use.
3. **Own file browser:** files and folders in one list, but the most code, without the search and Quick
   Access of the Windows dialog.

## How

- `src/path-picker/`: `frmPathPicker` (`.json` and `.vba`), `svcPath.bas` (Windows path to bash path),
  `uiAddin.bas` (`show_pp`, `UndoLastTool`) and `ThisWorkbook.vba` (the shortcut).
- Shared modules through `tools/build.py`: `coreAppState`, `coreErrors`, `coreMemory`, `coreRange`,
  `coreUndo`. No new dependency.
- `tests/path-picker/`: the conversions in the table, writing one and several paths, undo, the
  remembered format. The Windows dialogs themselves are checked by hand.
- `README.md` (table, number of add-ins) and `CHANGELOG.md`.
- The uncommitted Date Picker changes are kept out of this work.
