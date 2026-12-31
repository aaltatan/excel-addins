# Changelog

## 1.4.0 (2026-12-31)

### Added

- **Advanced Copy:** Long list to table (Q) turns a long list into a table of rows and columns, in cells or on
  the clipboard. Several numbers for one cell are summed or joined with a separator; texts are joined.

## 1.3.0 (2026-12-31)

### Added

- **Path Picker** (new add-in, Ctrl+Shift+H): pick files or a folder, and their paths go into the active
  cell and the cells below it, in Windows or Git Bash format.

### Changed

- **Advanced Copy:** in Copy into a table, you add a row for each column to copy and set it there, instead
  of choosing a line in a list of all the columns. Columns with the same name in the source and the table
  have their row from the start.
- **Advanced Copy:** in Copy into a table, a filled cell keeps its content unless you choose Replace, Sum or
  Join. Before, it was replaced.
- **Date Picker:** on a cell that holds only a year, such as 2025, it starts on 1 January of that year
  instead of today.
- **Date Picker:** a cell with a number, text or time format gets a date format with the date. It showed a
  number such as 45658, or kept the date as text.

## 1.2.0 (2026-12-28)

### Added

- **Reconciler** (new add-in, Ctrl+Shift+M): match two tables by amount, such as a bank statement and a
  ledger. The report shows what is matched, suggested, unmatched and skipped, and you accept the
  suggestions there.
- **Recipes** (new add-in, Ctrl+Shift+E): save the cleaning steps of a file that comes every month, then
  run them on new files or a whole folder. The original files don't change, and a log says what happened
  to each file.
- **Advanced Copy**
  - Copy into a table: several columns at once into an Excel table, matched by a key. If one record is
    not found, nothing is written.
  - A key for every button, shown under it with a short note.

### Changed

- **Advanced Copy:** the options of all the tools line up on one grid. In Regex, the pattern is above the
  three buttons it is for, and With is under Regex: replace only. The window opens once at its new size.

## 1.1.0 (2026-12-27)

### Added

- **Advanced Copy**
  - Copy a table as JSON, Python, JavaScript, SQL, Markdown, a text table, or a WhatsApp / Telegram
    message.
  - Round numbers up, down or to the nearest, into the column beside them.
  - Fill empty cells from the right and from below, as well as from the left and from above.
  - Paste into empty cells only: filled cells keep their content.
  - From / to a table: skip cells that are already filled, or join text with a separator you choose.
  - Find similar names: choose the search algorithm, show or hide the score, choose the separator, or
    put the results in a dropdown in the cell.

### Fixed

- **Advanced Copy:** Ctrl+Z puts back every kind of data validation rule.
- **Navigator:** error 401 when jumping to a sheet that opens a window of its own.
- **Navigator:** no rows found on a protected sheet.

## 1.0.0 (2026-12-18)

First release, with eight add-ins: Advanced Copy, Search, Navigator, Date Picker, Time Picker,
Date Time Picker, Input As String and Functions, and a script that installs them all.
