# Excel add-ins

Eight small Excel add-ins (`.xlam`) for working faster in worksheets. Each one opens a form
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
| Functions | – | Worksheet functions such as `=zfill()`, `=unique()`, `=dateDifference()`, `=sumEvens()` | [Functions.xlam](addins/Functions.xlam) |

While an add-in is loaded, its shortcut takes the place of any Excel shortcut on the same keys,
for example Ctrl+Shift+G (Workbook Statistics) and Ctrl+Shift+P.

Requirements: Excel for Windows (desktop) with macros. The add-ins don't work in Excel for the
web or on a Mac.

## Keys (Advanced Copy)

Every button has a key, shown in brackets under it: `[C]` copies, `[Shift+T]` opens Copy into a table. The
keys work on every tab, except while you type in a box: press Tab to leave the box first.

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
3. Nothing is linked at first. Click the line of each column you want to fill, and choose what it takes
   and what a filled cell does: Replace, Sum, Join or Keep. One column is enough; the others are not
   touched.

If one record is not in the table, nothing is written and the missing records are listed. **Leave it
out, copy the rest** copies the others. Keys must be exactly the same, and Ctrl+Z undoes the copy.

## Install

### Option 1: script (all eight at once)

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
