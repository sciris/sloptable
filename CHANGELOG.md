# What's new

All major updates to Sloptable are documented here. The version is set in `version.py`.

## Version 1.0.0 (2026-12-14)

A complete rewrite: from a read-only view of one CSV to an editable spreadsheet for any CSV or Excel file.

1. Cells, rows, and columns can be edited, with undo, copy and paste, and header filters. Files are only written on Ctrl+S, and the original is backed up first.
1. Excel files can be edited in place, keeping their formatting, formulas, and other sheets.
1. The **Query or edit the data** chat answers questions, edits the table, joins in other files from the same folder, searches the web, and saves tables and reports as new files.
1. The **Change the interface** chat edits the spreadsheet page itself, with undo.
1. Each data file has its own customizations, which can be reused for another file with `--like`, or when opening one.
1. Chats are kept for each file, with **History**, **Stop**, queued messages, and **Show thinking**.
1. The `sloptable` command opens a file from any folder, and the address shows its path. **Open…** switches to another file.

## Version 0.1.0 (2026-10-01)

1. First version: a read-only view of an Airtable CSV export, with a chat for asking about it.
