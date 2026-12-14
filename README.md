# Sloptable

A spreadsheet for a CSV or Excel file, with one Claude chat that answers questions about the data or edits it, and another that changes the interface itself.

## Quick start

```bash
git clone https://github.com/sciris/sloptable
cd sloptable
pip install -r requirements.txt
./install                                # adds the sloptable command to ~/.local/bin
```

Then:

```bash
sloptable myfile.csv                     # open a CSV or Excel file, from any folder
sloptable book.xlsx --sheet Costs        # pick a sheet
sloptable new.csv --like myfile.csv      # use the interface made for another file
```

It prints the address to open, which ends in the file's full path, such as http://localhost:8000/home/me/myfile.csv. **Open…** at the top switches to another file, or Ctrl+click one there to open it in a new tab. You can also put another path in the address. With no file name, it opens the newest CSV or Excel file in the current folder.

It needs Linux or macOS, Python 3.10 or later, and [Claude Code](https://claude.com/claude-code), plus `openpyxl` for Excel files. The chats run the `claude` command, so they use its login (or `ANTHROPIC_API_KEY`) and count against that account.

## Spreadsheet

**Ctrl+S saves to the file**; nothing is written until then. Unsaved edits survive a page refresh, but not closing the tab. Cells are plain text; there are no formulas.

- **Edit** by double-clicking a cell, or selecting it and typing. Columns with recurring values (status, people) offer a list to pick from, and you can type a new one. Alt+Enter adds a line.
- **Click a row number** (or press Space) to see and edit every field of that row, including the empty ones.
- **Click a header to sort, or its funnel to filter.** Active filters are listed at the top; click one to clear it. Searching, filtering, and sorting only change what you see, never the file. Edited rows stay put until you next search, filter, or sort.
- **Ctrl+click a header** to select the whole column, and Shift+click another to extend the selection.
- **Right-click** a row or header to insert, delete, rename, or hide.
- **Copy and paste** works to and from Excel and Google Sheets. Ctrl+Z and Ctrl+Y undo and redo.
- **Export CSV** saves only the rows and columns shown.

If another program changes the file, the sheet picks it up. If you also have unsaved edits, it asks which to keep when you save.

## Excel files

One sheet is open at a time. Saving only rewrites the cells you changed, so formatting and the other sheets are kept, with these limits:

- **Formulas** are shown but cannot be edited. After a save they appear as the formula itself until Excel opens and saves the file, because only Excel can calculate them. You can type a new formula into an empty cell.
- **Rows and columns** can only be added at the end if the workbook has formulas or the sheet has merged cells.
- **Shapes, slicers, sparklines, and comment threads** are lost on saving. The page warns you before you save such a file, and `.backups/` has the original.
- Old `.xls` files are not supported.

## Chats

- **Query or edit the data** sees the whole table, including unsaved edits, and can search it exactly. Click a row number in an answer to jump to that row. Ask for an edit, such as "combine these two columns" or "put the dates in YYYY-MM-DD format", and the table changes at once. Undo it in the chat or with Ctrl+Z, or save it with Ctrl+S. The chat knows what you have selected and which rows and columns are shown. It can also save data as a new CSV or Excel file, such as "export this view to starsim.csv". It can write reports and other text too (`.md`, `.txt`, or `.json`): "write a summary of this table to report.md". It asks before replacing a file or saving to another folder.

  It can read, but not change, other files in the same folder and its subfolders, except hidden ones: "add a budget column from costs.csv" or "how does this differ from last month's file?". It can only use Excel files for edits like the first. It can also search the web.
- **Change the interface** changes the spreadsheet page for this file, including its colors and fonts, then refreshes it. **Undo** reverts the last change. If a change breaks the page, the chat shows the error with a **Fix it** button.

While Claude is working, **Stop** (or Esc) ends the answer, and anything you send waits in a queue until it is done. Stopping an interface change puts the page back as it was.

**Show thinking**, under a reply, opens a window with Claude's thinking, searches, and edits, live while it works. Claude only provides a summary of its thinking, not the raw text.

A file opens with its last chat still showing. **Clear** starts a new one, and **History** lists the earlier ones, which you can reopen and carry on.

The button at top right moves the chats between the right and the bottom. Drag the divider to resize them.

## Customizations

Every file starts with the same page, `default.html`. The first time you change a file's interface, it gets its own copy in `customizations/`, named after its path: `~/data/myfile.csv` uses `customizations/data__myfile_csv.html`. Changes to one file never affect another.

To reuse one, start with `--like myfile.csv`, or tell the interface chat "use the sloptable from myfile.csv with this file". Opening a file with **Open…** also offers to keep the customization you are using, if the new file does not have one. Either way the new file gets its own copy. `--like default` goes back to the original, and Undo works on all of these.

If you move or rename a data file, it goes back to the default; use `--like` with its old name to get its interface back. To change the starting point for all files that have no customization yet, edit `default.html`; files that already have their own copy do not get the change.

## Files

- `sloptable`, `serve.py`: the command and the server, with the instructions given to each chat
- `default.html`, `customizations/`: the spreadsheet page, and each file's own version; `customize.py` manages them
- `index.html`: the page layout and the chats, which the interface chat cannot edit
- `excel.py`: reads and writes Excel files
- `.chats/`: the chats about each file, kept by `chats.py`; delete any you do not want. Claude Code also keeps its own copies, in `~/.claude/projects/`.
- `.backups/`: a copy of the data from before the first save of each run, and the interface versions used by Undo

## Development

There is no build step: edit a file, then restart `sloptable` or refresh the page. Run the tests with `pytest tests`; they use a stand-in for Claude, so they are free and need no login. They do not cover the page in the browser.

Changes are listed in the [changelog](CHANGELOG.md). For a new version, update it and `version.py`.

## Privacy

The server only listens on this computer. Keep it that way: anyone who can reach it can read and change any CSV or Excel file that you can, and use your Claude account. CSV and Excel files, backups, chats, and the search copy (`search/`) are gitignored. Using the data chat sends the file to Claude. It may also send other files it reads from the same folder. Web searches go to an outside service; Claude is told to leave personal details out of them, but that is an instruction, not a guarantee. Its edits are JavaScript that runs in your browser in a sandbox, with no access to your files or the network.

## License

MIT. See [LICENSE](LICENSE).

[*Authorship:* 🧠 5%, 🤖 95%](# "As you can tell by the project name, this is a very vibe-coded project")