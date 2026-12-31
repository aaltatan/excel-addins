# Excel add-ins

Eleven small Excel add-ins (`.xlam`) for working faster in worksheets. Each one opens a form
with a keyboard shortcut and is independent. Install only the ones you want.

| Add-in | Shortcut | What it does | Download |
|---|---|---|---|
| Advanced Copy | Ctrl+Shift+C | Copy, clean and transform cell text, and copy a table as JSON, SQL, Markdown or a WhatsApp / Telegram message. Six tabs of tools, and Ctrl+Z undoes them | [Advanced Copy.xlam](addins/Advanced%20Copy.xlam) |
| Search | Ctrl+Shift+P | Search palette: find a row by typing (Arabic-aware), then write a value from it into the active cell | [Search.xlam](addins/Search.xlam) |
| Navigator | Ctrl+Shift+G | Find a row by typing, jump to it and edit a value in place | [Navigator.xlam](addins/Navigator.xlam) |
| Date Picker | Ctrl+Shift+D | Pick a date into the active cell | [Date Picker.xlam](addins/Date%20Picker.xlam) |
| Time Picker | Ctrl+Shift+T | Pick a time into the active cell | [Time Picker.xlam](addins/Time%20Picker.xlam) |
| Date Time Picker | Ctrl+Shift+Q | Pick a date and a time into the active cell | [Date Time Picker.xlam](addins/Date%20Time%20Picker.xlam) |
| Input As String | Ctrl+Shift+A | Type a value that is stored as text, for example `007` keeps its zeros | [Input As String.xlam](addins/Input%20As%20String.xlam) |
| Path Picker | Ctrl+Shift+H | Pick files or a folder and write the path into the active cell, in Windows (`C:\Users\me`) or Git Bash (`/c/Users/me`) format | [Path Picker.xlam](addins/Path%20Picker.xlam) |
| Reconciler | Ctrl+Shift+M | Match two tables by amount, such as a bank statement and a ledger, and report what agrees and what doesn't | [Reconciler.xlam](addins/Reconciler.xlam) |
| Recipes | Ctrl+Shift+E | Save the cleaning steps of a file that comes every month, then run them on new files or a whole folder | [Recipes.xlam](addins/Recipes.xlam) |
| Functions | – | Worksheet functions such as `=zfill()`, `=unique()`, `=dateDifference()`, `=sumEvens()` | [Functions.xlam](addins/Functions.xlam) |

While an add-in is loaded, its shortcut takes the place of any Excel shortcut on the same keys,
for example Ctrl+Shift+G (Workbook Statistics), Ctrl+Shift+P and Ctrl+Shift+M (the edit, chat and
plan modes of the Copilot pane).

Requirements: Excel for Windows (desktop) with macros. The add-ins don't work in Excel for the
web or on a Mac. Recipes needs Excel 2013 or later.

## Keys (Advanced Copy)

Every button has a key, shown in brackets under it: `[C]` copies, `[Shift+T]` opens Copy into a table. The
keys work on every tab, except while you type in a box: press Tab to leave the box first.

## Long list to table (Advanced Copy)

Turns a long list into rows and columns: the reverse of Copy as long list. Of the list's columns, the last one is
the value, the one before it gives the titles across the top, and the others label the rows.

- **Into cells** asks for the top left cell. It writes over empty cells only, and Ctrl+Z removes the table.
  **Clipboard** copies the table instead, but codes such as `007` lose their zeros when you paste it.
- **Sum** adds the numbers that land in the same cell, and **Join** writes them one after the other with the
  separator (`\n` is a line break). Texts and dates are always joined.
- Labels must be exactly the same to share a row or a column: `ali` and `Ali` are two rows.
- Hidden rows are read too. The result has no number formats, so hours show as `0.25` until you format them.
- The list must be in separate columns. Split what Copy as long list makes first (Data › Text to Columns).

## Find similar names (Advanced Copy)

- **Algorithm:** Similarity takes every name that reaches the minimum score. The others are those of
  the Search add-in (Keywords, In order, Straight, Whole words, Fuzzy, Exact): they pick the names,
  and the score only orders them.
- **Show %** writes the score after the name, with the separator you choose (`name;95%`).
- **Dropdown in cell** puts the best name in the cell and all of them in its dropdown (`name|95%`).
  A list holds 253 characters, and no name with a comma, Excel's list separator or a line break, or
  with `=` first. A message says how many names were left out.

## Copy into a table (Advanced Copy)

Copies several columns at once into an Excel table, on the rows with the same key.

1. Select the source cells with their header row, or one cell of the block. Hidden rows are copied too.
2. **Lookups › Copy into a table**: choose the table, and the key column on both sides.
3. Columns with the same name in the source and the table already have a row each. In a row you choose the
   table column to fill, what it takes, and what a filled cell does: Keep (the default), Replace, Sum or
   Join. **Add** makes a row for one more column, and **x** removes one; the columns without a row are not
   touched.

If one record is not in the table, nothing is written and the missing records are listed. **Leave it
out, copy the rest** copies the others. Keys must be exactly the same, and Ctrl+Z undoes the copy.

## Path Picker

- **F** picks files, **D** picks a folder, **Esc** closes the window. The last format is remembered.
- Several files go down the column from the active cell, one per row, hidden rows included. Filled cells
  are replaced, and Ctrl+Z puts them back.
- Paths are written without quotes: in Git Bash, put quotes around a path with spaces.

## Reconciler

- Pick each table with its header row. The amounts are one column, or a Debit and a Credit column.
- **Matched:** the only pair with the same reference and amount, or with the same amount and a close
  date. The tolerances for amounts and dates are yours to set.
- **Suggested:** everything less certain: several candidates, different references, no dates, or one
  row against a group of rows. The add-in never settles these for you.
- The report also lists the rows left over (Unmatched) and those without a usable amount (Skipped). A
  range picked without its header shows its first row there too, as "Read as the header".
- Rows hidden by a filter are read too.
- **Esc** or **Cancel** stops a run, and no report is made.
- The report is a new workbook that is not saved yet, and your two tables don't change.
- To accept suggestions, type Yes beside them in the report and press Ctrl+Shift+M there again. Notes
  typed beside a suggestion go away with it.
- Applied suggestions can't be undone with Ctrl+Z.
- Rows left over after you accept suggestions can be reconciled again, or paired by hand.
- Suggestions can't be applied while a sheet of the report holds an Excel table, or merged cells where
  the add-in writes. Convert the table to a range, or unmerge the cells, first.

## Recipes

1. **Build:** open a sample file. The add-in works on a temporary copy of one sheet: choose a tool and
   a column, click **Add**, and see the result. Type a name and click **Save recipe** when the steps are right.
2. **Run:** choose a recipe, then files or a folder (without its subfolders). **Stop** or Esc ends the
   run after the current file. Excel can miss an Esc while a file opens: if nothing happens, press it
   again or click **Stop**.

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
- **Regex replace** also trims spaces at both ends. It sees real dates and decimals as the computer's
  region writes them. Without a new column it turns the column's texts into Text cells, and drops an
  apostrophe at their start. Numbers that match become texts.
- **Clean text**, **Remove characters** and **Find and replace** also drop an apostrophe at the start
  of the texts they change. They fail on a column with a text over about 8,200 characters.
- **Delete column** also removes what stands above the header.
- **During a run, and while building,** open workbooks may recalculate.

## Install

### Option 1: script (all eleven at once)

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

See what changed in the [changelog](CHANGELOG.md), and older versions under
[Releases](https://github.com/aaltatan/excel-addins/releases).

Download the new `.xlam`, close Excel and replace the old file in `%APPDATA%\Microsoft\AddIns`
(unblock it again), or run `install.ps1` again.

## Uninstall

In Excel: **File › Options › Add-ins › Manage: Excel Add-ins › Go…**, untick the add-in. Then delete
its file from `%APPDATA%\Microsoft\AddIns`. Restart Excel to give its shortcut back.

## Publish on GitHub Pages

Push this folder to a GitHub repository, then **Settings › Pages › Source: Deploy from a branch ›
main / (root)**. Pages shows this README as the home page, and the links in the table download the
files.
