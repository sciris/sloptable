# Sloptable

A custom, read-only front end for Airtable, styled after an earlier dashboard. It currently shows an example database as one filterable, sortable table.

## Quick start

```bash
./update    # rebuild sloptable.json from the newest *.csv in this folder (or pass a path)
./serve     # browse at http://localhost:8000
```

The chat panel needs `ANTHROPIC_API_KEY` in the environment that runs `./serve`; the table works without it.

## Data source

The Airtable API is not yet enabled for this base, so for now the data comes from a CSV: in the Airtable grid view, open the view menu and choose **Download CSV**, save it here, and run `./update`.

A CSV has no schema, so `sloptable.py` infers each field's type from its values (dates, checkboxes, links, attachments, single and multiple selects, text). It writes `sloptable.json` in the shape of the Airtable REST API (fields with Airtable type names, then records), so moving to the API later only means replacing `load_csv()`. Fields that are empty in every record are skipped.

The CSV and `sloptable.json` hold names, emails, and notes, so both are gitignored. Never commit them.

## Dashboard

`index.html` is one self-contained file with no build step. It needs a real HTTP server (`./serve`, which runs `serve.py`), because a `file://` page cannot fetch the JSON.

- **Filters** for chosen fields (`FILTERS` in `index.html`). Each option shows its count across all records, and `(none)` matches records with no value. A record with several values matches if any of them is picked.
- **Search** matches every field, including notes.
- **Columns** picks which fields are shown; the choice is remembered in the browser. **Default** restores `DEFAULT_COLS`.
- **Sort** by clicking a header. Chosen fields sort in a set order (`ORDER`), dates newest first, and empty values always last.
- **Click a row** to see every non-empty field at full length, with links made clickable.
- **Export CSV** saves the visible columns of the matching rows, in the current order.
- **Chat** (the button at bottom right) answers questions about the whole base. `serve.py` puts every record, notes included (about 110k tokens), into the system prompt, so Claude can count and compare across records rather than look one up; that block is prompt-cached, so follow-up questions are cheap until `./update` changes the data. The browser never sees the API key: it posts the conversation to `/api/chat`, and `serve.py` adds the key and forwards it to Claude. Haiku is the default and Opus is a toggle; use Opus for exact counts. Keep the port private, since the data is sensitive and the proxy spends from your account.
