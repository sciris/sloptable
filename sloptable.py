#!/usr/bin/env python
"""
Build sloptable.json, the data file the dashboard reads, from an Airtable export.

Run this via ./update rather than directly.

For now the source is a CSV downloaded from an Airtable grid view (view menu >
Download CSV), because the API is not yet enabled for this base.
A CSV carries no schema, so field types are inferred from the values. The output
mirrors the Airtable REST API's shape -- a list of fields with Airtable type names,
and records of {id, createdTime, fields} -- so that switching to the API later
only means replacing load_csv(), not the dashboard.

Known CSV limitations, all of which the API would fix:
  - Multi-value fields (multiple selects, linked records, lookups) are joined with
    commas, so a value that itself contains a comma is split in two.
  - Select choices come out in order of frequency, not the order set in Airtable.
  - Records have no IDs, so they are numbered in the order of the view.
"""

import argparse
import csv
import datetime as dt
import glob
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, 'sloptable.json')
TITLE = 'example database'
BASE_URL = 'https://airtable.com'

# Airtable internals that mean nothing to a reader
SKIP = set()

DATE = re.compile(r'^\d{1,2}/\d{1,2}/\d{4}$')
DATETIME = re.compile(r'^\d{1,2}/\d{1,2}/\d{4} \d{1,2}:\d{2}$')
URL = re.compile(r'(https?://|github\.com/)')
ATTACHMENT = re.compile(r'([^,]+?) \((https?://[^)]+)\)')


def split(v):
    """Split a comma-joined multi-value cell, dropping blanks and repeats (lookups repeat)."""
    parts = [p.strip() for p in v.split(',')]
    return list(dict.fromkeys(p for p in parts if p))


def infer(name, vals):
    """Guess an Airtable field type from a column's non-empty values."""
    if all(v == 'checked' for v in vals):
        return 'checkbox'
    if all(DATE.match(v) for v in vals):
        return 'date'
    if all(DATETIME.match(v) or DATE.match(v) for v in vals):
        return 'dateTime'
    if all(ATTACHMENT.search(v) for v in vals):
        return 'multipleAttachments'
    # Link fields are typed by hand in Airtable, so some hold a filename or a note
    # instead of a link; a majority of links is enough
    if sum(bool(URL.search(v)) for v in vals) >= len(vals) / 2:
        return 'url'
    if any('\n' in v for v in vals):
        return 'multilineText'
    # Categorical if values recur: few distinct values relative to how often the field
    # is filled. Unique-ish text with commas (titles, sentences) is left alone.
    parts = [p for v in vals for p in split(v)]
    n = len(set(parts))
    if n <= max(12, len(parts) / 4) and n < 0.8 * len(parts):
        return 'multipleSelects' if any(',' in v for v in vals) else 'singleSelect'
    return 'multilineText' if max(len(v) for v in vals) > 200 else 'singleLineText'


def isodate(v):
    """'5/26/2026' -> '2026-05-26', and '5/18/2026 12:35' -> '2026-05-18T12:35'."""
    fmt = '%m/%d/%Y %H:%M' if ' ' in v else '%m/%d/%Y'
    d = dt.datetime.strptime(v, fmt)
    return d.strftime('%Y-%m-%dT%H:%M') if ' ' in v else d.strftime('%Y-%m-%d')


def convert(kind, v):
    if kind == 'checkbox':
        return True
    if kind in ('date', 'dateTime'):
        return isodate(v)
    if kind == 'multipleAttachments':
        return [{'filename': n.strip(), 'url': u} for n, u in ATTACHMENT.findall(v)]
    if kind == 'multipleSelects':
        return split(v)
    return v


def load_csv(path):
    with open(path, encoding='utf-8-sig', newline='') as f:  # Airtable writes a BOM
        rows = list(csv.DictReader(f))
    names = list(rows[0].keys()) if rows else []

    fields, empty = [], []
    for name in names:
        if name in SKIP:
            continue
        vals = [r[name].strip() for r in rows if r[name].strip()]
        if not vals:
            empty.append(name)
            continue
        kind = infer(name, vals)
        field = {'name': name, 'type': kind}
        if kind in ('singleSelect', 'multipleSelects'):
            n = {}
            for v in vals:
                for p in (split(v) if kind == 'multipleSelects' else [v]):
                    n[p] = n.get(p, 0) + 1
            field['choices'] = sorted(n, key=lambda c: (-n[c], c))
        fields.append(field)

    records = []
    for i, r in enumerate(rows):
        rec = {}
        for f in fields:
            v = r[f['name']].strip()
            if v:
                rec[f['name']] = convert(f['type'], v)
        records.append({'id': 'row%d' % (i + 1), 'fields': rec})
    return fields, records, empty


def latest_csv():
    paths = glob.glob(os.path.join(ROOT, '*.csv'))
    return max(paths, key=os.path.getmtime) if paths else None


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument('csv', nargs='?', help='Airtable CSV export (default: the newest *.csv in this folder)')
    args = p.parse_args()

    path = args.csv or latest_csv()
    if not path:
        sys.exit('No CSV found. Download one from the Airtable grid view (view menu > Download CSV) '
                 'into %s, or pass its path.' % ROOT)

    fields, records, empty = load_csv(path)
    data = {
        'title': TITLE,
        'url': BASE_URL,
        'source': os.path.basename(path),
        'generated': dt.datetime.now().strftime('%Y-%m-%d %H:%M'),
        'fields': fields,
        'empty_fields': empty,
        'records': records,
    }
    with open(OUT, 'w') as f:
        json.dump(data, f, indent=1, ensure_ascii=False)

    print('Wrote %s: %d records, %d fields, from %s' % (os.path.basename(OUT), len(records), len(fields), data['source']))
    if empty:
        print('Skipped %d fields that are empty in every record: %s' % (len(empty), ', '.join(empty)))
    for f in fields:
        print('  %-20s %s' % (f['type'], f['name']))


if __name__ == '__main__':
    main()
