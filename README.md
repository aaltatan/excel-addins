# Excel add-ins

Nine small Excel add-ins (`.xlam`) for working faster in worksheets. Each one opens a form
with a keyboard shortcut and is independent. Install only the ones you want.

| Add-in | Shortcut | What it does | Download |
|---|---|---|---|
| Advanced Copy | Ctrl+Shift+C | Copy, clean and transform cell text. Six tabs of tools, and Ctrl+Z undoes them | [Advanced Copy.xlam](addins/Advanced%20Copy.xlam) |
| Search | Ctrl+Shift+P | Search palette: find a row by typing (Arabic-aware), then write a value from it into the active cell | [Search.xlam](addins/Search.xlam) |
| Navigator | Ctrl+Shift+G | Find a row by typing, jump to it and edit a value in place | [Navigator.xlam](addins/Navigator.xlam) |
| Date Picker | Ctrl+Shift+D | Pick a date into the active cell | [Date Picker.xlam](addins/Date%20Picker.xlam) |
| Time Picker | Ctrl+Shift+T | Pick a time into the active cell | [Time Picker.xlam](addins/Time%20Picker.xlam) |
| Date Time Picker | Ctrl+Shift+Q | Pick a date and a time into the active cell | [Date Time Picker.xlam](addins/Date%20Time%20Picker.xlam) |
| Input As String | Ctrl+Shift+A | Type a value that is stored as text, for example `007` keeps its zeros | [Input As String.xlam](addins/Input%20As%20String.xlam) |
| Recipes | Ctrl+Shift+E | Save the cleaning steps of a file that comes every month, then run them on new files or a whole folder | [Recipes.xlam](addins/Recipes.xlam) |
| Functions | – | Worksheet functions such as `=zfill()`, `=unique()`, `=dateDifference()`, `=sumEvens()` | [Functions.xlam](addins/Functions.xlam) |

While an add-in is loaded, its shortcut takes the place of any Excel shortcut on the same keys,
for example Ctrl+Shift+G (Workbook Statistics) and Ctrl+Shift+P.

Requirements: Excel for Windows (desktop) with macros. The add-ins don't work in Excel for the
web or on a Mac.

## Recipes

1. **Build:** open a sample file. The add-in works on a temporary copy of one sheet: choose a tool and
   a column, click **Add**, and see the result. **Save recipe** when the steps are right.
2. **Run:** choose a recipe, then files or a folder (without its subfolders). **Stop** or Esc ends the
   run after the current file.

Recipes are ordinary workbooks in `Documents\Excel Recipes`, so they can be copied and shared.

The original files are never changed. The results go into a new folder, `Recipe output <date and time>`,
beside the first file, as **values and number formats without formulas**, colours, merged cells or tables. `Log.xlsx`
there has one row for each file:

- **OK:** all steps ran.
- **Check:** all steps ran, but some values were lost, for example a text that is not a date. Compare
  the result with the original.
- **Failed:** no result, and the log says why. The other files still run.

Limits:

- **Files:** `.xlsx`, `.xlsm`, `.xls` and `.xlsb` only. CSV, text or XML files named `.xls`, and files
  with a password are refused. So are paths over 218 characters, and results cannot be saved in a folder
  with `[` or `]` in its path.
- **Columns** are found by their header, so a column that a step uses needs its own header.
- **Formulas** give the result saved in the file: `TODAY()` keeps its old date. A file saved without
  results is calculated, or refused if it has macros. If another program saved zeros or blanks in
  place of results, they can pass as results. A blank result that changes with the date also counts
  as not calculated.
- **Dates:** a date column that is all blank, or a date before 1900, makes the file fail.
- **Regex replace** without a new column turns the column's texts into Text cells, and drops an
  apostrophe at their start. Numbers that match become texts.
- **Delete column** also removes what stands above the header.
- **During a run** the clipboard is replaced, and open workbooks may recalculate.

## Install

### Option 1: script (all nine at once)

1. Download this repository: **Code › Download ZIP**, and extract it.
2. Close Excel.
3. Right-click `install.ps1` › **Run with PowerShell**, or in PowerShell, in the extracted folder:

   ```powershell
   powershell -ExecutionPolicy Bypass -File install.ps1
   ```

The script copies the add-ins to `%APPDATA%\Microsoft\AddIns`, unblocks them and switches them on
in Excel. To install only some, delete the others from the `addins` folder first.

### Option 2: by hand (one add-in)

1. Download the `.xlam` file from the table above.
2. **Unblock it.** Right-click the file › **Properties** › tick **Unblock** › **OK**. Without this,
   Excel blocks the macros of a file from the internet and shows "Microsoft has blocked macros".
3. Move it to `%APPDATA%\Microsoft\AddIns` (paste that path into the File Explorer address bar).
4. In Excel: **File › Options › Add-ins › Manage: Excel Add-ins › Go…**, tick the add-in, **OK**.

## Update

Download the new `.xlam`, close Excel and replace the old file in `%APPDATA%\Microsoft\AddIns`
(unblock it again), or run `install.ps1` again.

## Uninstall

In Excel: **File › Options › Add-ins › Manage: Excel Add-ins › Go…**, untick the add-in. Then delete
its file from `%APPDATA%\Microsoft\AddIns`. Restart Excel to give its shortcut back.

## Publish on GitHub Pages

Push this folder to a GitHub repository, then **Settings › Pages › Source: Deploy from a branch ›
main / (root)**. Pages shows this README as the home page, and the links in the table download the
files.
