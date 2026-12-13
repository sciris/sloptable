#!/usr/bin/env python
"""
Serve a CSV or Excel file as an editable spreadsheet, with two Claude chats beside it.

Run this with the sloptable command. The pieces:

  index.html        the shell: page layout and the two chats. Fixed.
  default.html      the spreadsheet, shown in a frame, for files without their own version.
  customizations/   each file's own version, made the first time its interface is changed;
                    the interface chat edits these. See customize.py.
  excel.py          reads and writes Excel files.

Both chats run headless Claude Code (`claude -p`), so they use whatever login or
ANTHROPIC_API_KEY the claude command already uses. The data chat gets the whole file in its
system prompt, plus a text copy it can search, since a search finds every match and reading
does not. To edit the data, it writes JavaScript that the browser runs in a sandbox on the
table it is showing; the file only changes when the user saves. The interface chat can read all the customizations, but only edit the open file's.

The server only listens on localhost. Anyone who can reach it can read and change the data.
"""

import argparse
import csv
import datetime as dt
import glob
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import textwrap
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from customize import BACKUPS, FOLDER, ROOT, Page, names, replace, stamp

SEARCH = os.path.join(ROOT, '.search')  # text copies of the data, for the data chat
EXCEL_TYPES = ('.xlsx', '.xlsm')
TYPES = ('.csv',) + EXCEL_TYPES
MODELS = ('haiku', 'opus')  # aliases the claude command resolves to the latest of each

DATA_PROMPT = """You answer questions about a spreadsheet, %(name)s, and edit it when asked. The complete file follows, so you can count, compare, and say when nothing matches.

- Ground every claim in the rows. If nothing matches, say so plainly.
- For any question about which or how many rows mention, contain, or equal something, search with Grep instead of relying on reading. rows.txt holds the same data, one line per cell, as "Row 12 | Column: value" (a long cell spans several lines with the same prefix, so count distinct rows, not lines). Search in content mode with no limit on results, and include obvious synonyms and spellings. Then use your judgment to drop false matches.
- If you state a count, make sure it equals the number of rows you list.
- Row 1 is the header. A row lists only its non-empty cells.
- Whenever you mention a row, link its number, as [12](#row-12); the user can click it to jump there. Name the row too, using its most descriptive column.
- Be brief. Answers are shown as Markdown in a narrow panel: short paragraphs, bullets, small tables.
- Messages may start with a note in [square brackets] from the app, not typed by the user: what is selected in the table, which rows are shown, and what became of your last edit. "These columns" or "this row" means the selection. A single selected cell often means nothing.

To edit the data, write a file called edit.js, with the body of a JavaScript function that changes the table. The app runs it once, after your reply, on the table as it is now; you cannot run it yourself. The user sees the result at once, can undo it, and decides whether to save.

- It gets one variable, rows: an array of arrays of strings, where rows[0] is the header and rows[n - 1] is row n. Change the row arrays in place, and add or remove rows with splice, or return rows.filter(...); avoid copying rows, because the app tracks each one. There is no access to anything else, such as the network or files.
- Find columns by name: const c = rows[0].indexOf('Name'). Throw an error if a column is missing.
- Handle every form the values take, including empty cells. Keep values that you cannot interpret as they are, and say so.
- For edits that need judgment, such as sorting rows into categories, decide each value yourself and write them out by row number, rather than relying on crude keyword rules.
- Change only what was asked, in every row, unless the user means just the selected or shown ones. Rows hidden by a filter count too, so mention it if that could surprise the user.
- Combining columns puts the result in place of the first one and removes the others, skipping empty values and not repeating equal ones, unless asked otherwise. Pick a sensible name and separator.
- The table below is always the current one, including your earlier edits, so row numbers and values in earlier messages may no longer match it. That is expected; do not comment on it.
- Only edit when asked to. If the request is truly ambiguous, ask first; otherwise choose the obvious reading.
- Reply in a sentence or two saying what the edit does and any choices you made. Do not show the code, give counts you have not checked, or say that it is saved; the app reports what changed.

%(rows)s"""

UI_PROMPT = """You modify a small spreadsheet web app at the user's request. The whole app is one page, %(page)s.html in the current directory: plain HTML, CSS, and JavaScript with no build step. It reloads by itself when you finish, and the user sees the result immediately.

- Read the page first; the comment at the top explains how it is organized and which parts must stay.
- Make the smallest change that does what was asked, in the style of the existing code and look. Keep everything in that one file, the only one you can edit.
- This version of the page is only used for %(name)s, so it is fine to tailor it to that file's columns and values.
- Colors and fonts are the variables in <style id="theme">. The chat panels next to the spreadsheet use them too.
- Never change the data as a side effect of an interface change.
- You cannot run the page, so reread your edits carefully. If the page reports an error, the user can send it to you.
- Reply in one or two plain sentences saying what changed and how to use it. No code.

Other files have their own versions of the page in the same directory, named after the file's path. They are: %(others)s.
- To use one of those for this file ("use the sloptable from myfile.csv"), write just its name, without .html, to %(page)s.use. That immediately replaces %(page)s.html with a copy; never copy a page by hand. Write "default" to go back to the original page. If the user wants changes as well, read %(page)s.html again afterwards and edit it. If settings in the copy name columns this file does not have, they are ignored, so leave them unless asked.
- To bring over only part of one, read it and make the same change here.

The open file is %(name)s, with %(n)d rows including the header. Its columns: %(cols)s."""

data_lock = threading.Lock()
ui_lock = threading.Lock()
# Set in main()
data_path = None
sheet = None  # the worksheet to use, if it is an Excel file
page = None  # the interface for this file


def version(path):
    s = os.stat(path)
    return '%d-%d' % (s.st_mtime_ns, s.st_size)


# ---- data ----

def read_data():
    """The table as rows of text, plus, for Excel files, what cannot be edited or kept (see excel.py)."""
    if sheet:
        return excel.read(data_path, sheet)
    with open(data_path, encoding='utf-8-sig', newline='') as f:
        return {'rows': list(csv.reader(f)), 'locked': [], 'fixed': None, 'lost': []}


def read_rows():
    return read_data()['rows']


def data_name():
    return os.path.basename(data_path) + (' › ' + sheet if sheet else '')


def valid_rows(rows):
    return isinstance(rows, list) and all(isinstance(r, list) and all(isinstance(v, str) for v in r) for r in rows)


def write_csv(rows):
    """Save the rows, keeping the file's own BOM, line endings, and final newline."""
    with open(data_path, 'rb') as f:
        old = f.read()
    newline = '\r\n' if b'\r\n' in old else '\n'
    out = io.StringIO(newline='')
    csv.writer(out, lineterminator=newline).writerows(rows)
    text = out.getvalue()
    if old and not old.endswith(b'\n'):
        text = text[:-len(newline)]
    replace(data_path, text.encode('utf-8-sig' if old.startswith(b'\xef\xbb\xbf') else 'utf-8'))


_backed_up = False

def backup_data():
    """Copy the data aside before the first save of each run."""
    global _backed_up
    if not _backed_up:
        os.makedirs(BACKUPS, exist_ok=True)
        stem, ext = os.path.splitext(os.path.basename(data_path))
        shutil.copy2(data_path, os.path.join(BACKUPS, '%s %s%s' % (stem, stamp(), ext)))
        _backed_up = True


def rows_as_text(rows):
    if not rows:
        return '(The file is empty.)'
    head = rows[0]
    out = ['%d rows including the header. Columns: %s.' % (len(rows), ', '.join(head)), '']
    for i, row in enumerate(rows[1:], 2):
        out.append('### Row %d' % i)
        for j, v in enumerate(row):
            if v.strip():
                name = head[j] if j < len(head) and head[j] else 'Column %d' % (j + 1)
                out.append('%s: %s' % (name, v.strip().replace('\n', '\n    ')))
        out.append('')
    return '\n'.join(out)


def search_folder():
    return os.path.join(SEARCH, page.name)  # its own, as several files may be open at once


def write_search_file(rows):
    """Write rows.txt, with lines short enough that the search tool shows them whole."""
    folder = search_folder()
    os.makedirs(folder, mode=0o700, exist_ok=True)
    out = []
    for i, row in enumerate(rows[1:], 2):
        for name, v in zip(rows[0], row):
            for line in textwrap.wrap(v, 300):
                out.append('Row %d | %s: %s\n' % (i, ' '.join(name.split()), line))
    tmp = tempfile.NamedTemporaryFile('w', encoding='utf-8', dir=folder, delete=False)
    with tmp as f:
        f.writelines(out)
    os.replace(tmp.name, os.path.join(folder, 'rows.txt'))


# ---- chats ----

def tool_events(content):
    """The tool calls and their results in a message, for the thinking window."""
    for block in content if isinstance(content, list) else []:
        if block['type'] == 'tool_use':
            yield {'tool': block['name'], 'input': block['input']}
        elif block['type'] == 'tool_result':
            out = block.get('content') or ''
            if not isinstance(out, str):
                out = '\n'.join(x.get('text', '') for x in out)
            yield {'result': out if len(out) < 20000 else out[:20000] + '\n… (cut short)'}


def run_claude(pane, model, message, session, rows=None, context=''):
    """Run one chat turn, yielding events for the browser: session, status, text, edit, error,
    and think, tool, and result for the thinking window.

    rows is the table as shown in the browser, if it has unsaved changes; context is a note
    from the app about what the user has selected.
    """
    rows = rows or read_rows()
    name = data_name()
    if pane == 'data':
        prompt = DATA_PROMPT % {'name': name, 'rows': rows_as_text(rows)}
        opts = ['--tools', 'Grep,Read,Write,Edit', '--permission-mode', 'dontAsk', '--allowedTools', 'Grep', 'Read', 'Edit(./edit.js)']
        cwd = search_folder()
        write_search_file(rows)
        edit = os.path.join(cwd, 'edit.js')
        if os.path.exists(edit):
            os.remove(edit)
        if context:
            message = '[%s]\n\n%s' % (context, message)
    else:
        prompt = UI_PROMPT % {'name': name, 'page': page.name, 'others': ', '.join(n for n in names() if n != page.name) or 'none yet', 'n': len(rows), 'cols': ', '.join(rows[0]) if rows else 'none'}
        edits = ['Edit(./%s.%s)' % (page.name, ext) for ext in ('html', 'use')]  # covers writing too
        opts = ['--tools', 'Read,Edit,Write,Grep', '--permission-mode', 'dontAsk', '--allowedTools', 'Read', 'Grep', *edits]
        cwd = FOLDER

    # The prompt goes in a file because it is far over the size limit for an argument
    with tempfile.NamedTemporaryFile('w', encoding='utf-8', suffix='.txt') as f:
        f.write(prompt)
        f.flush()
        # Restricted and safe modes confine the file tools to cwd and skip personal settings
        cmd = ['claude', '-p', '--restricted', '--safe-mode', '--strict-mcp-config', '--disable-slash-commands',
               '--model', model, '--system-prompt-file', f.name, '--system-prompt-snapshot', 'off',
               '--output-format', 'stream-json', '--verbose', '--include-partial-messages',
               '--settings', '{"showThinkingSummaries": true}', *opts]
        if session:
            cmd += ['--resume', session]
        try:
            proc = subprocess.Popen(cmd, cwd=cwd, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                    stderr=subprocess.STDOUT, text=True, encoding='utf-8')
        except FileNotFoundError:
            yield {'error': 'The claude command was not found. Install Claude Code, then restart sloptable.'}
            return
        try:
            proc.stdin.write(message)
            proc.stdin.close()
            finished, other = False, []
            for line in proc.stdout:
                try:
                    ev = json.loads(line)
                except ValueError:
                    other.append(line)  # plain text here is a startup error
                    continue
                kind = ev.get('type')
                if pane == 'ui' and kind in ('user', 'result'):  # a tool has just run
                    try:
                        page.take_request()
                    except ValueError as e:
                        yield {'error': str(e)}
                if kind == 'stream_event':
                    e = ev['event']
                    block = e.get('content_block') or {}
                    if e['type'] == 'content_block_delta' and e['delta']['type'] == 'text_delta':
                        yield {'text': e['delta']['text']}
                    elif e['type'] == 'content_block_delta' and e['delta'].get('thinking'):
                        yield {'think': e['delta']['thinking']}
                    elif block.get('type') == 'thinking':
                        yield {'think': '\n\n'}
                    elif block.get('type') == 'text':
                        yield {'text': '\n\n'}  # separates text before and after a tool call
                    elif block.get('type') == 'tool_use':
                        yield {'status': 'editing…' if block['name'] in ('Write', 'Edit') else 'searching…' if pane == 'data' else 'reading…'}
                elif kind in ('assistant', 'user'):
                    yield from tool_events(ev['message']['content'])
                elif kind == 'result':
                    finished = True
                    yield {'session': ev.get('session_id')}
                    if ev.get('is_error'):
                        yield {'error': ev.get('result') or '; '.join(ev.get('errors') or []) or 'Claude stopped with an error.'}
            proc.wait()
            if pane == 'data' and finished and os.path.exists(edit):
                with open(edit, encoding='utf-8') as f:
                    yield {'edit': f.read()}
            if not finished:
                yield {'error': ''.join(other).strip() or 'Claude stopped without answering.'}
        finally:
            if proc.poll() is None:
                proc.kill()
            proc.wait()


def ui_turn(*args):
    """An interface turn, on this file's own copy of the page, with a snapshot kept for undo."""
    with ui_lock:
        before = page.begin()
        try:
            yield from run_claude('ui', *args)
        finally:
            page.finish(before)


class Handler(BaseHTTPRequestHandler):

    def do_GET(self):
        path = self.path.split('?')[0]
        if path in ('/', '/sheet/'):
            with open(page.path() if path == '/sheet/' else os.path.join(ROOT, 'index.html'), 'rb') as f:
                self.reply(f.read(), 'text/html; charset=utf-8')
        elif path == '/theme.css':
            self.reply(page.theme(), 'text/css; charset=utf-8')
        elif path == '/api/data':
            with data_lock:
                self.reply({'name': data_name(), 'id': data_path + (' › ' + sheet if sheet else ''), 'version': version(data_path), **read_data()})
        elif path == '/api/version':
            self.reply({'data': version(data_path), 'ui': version(page.path()), 'undo': len(page.snapshots())})
        else:
            self.send_error(404)

    def do_POST(self):
        # Other websites cannot send JSON here without a CORS preflight, which is never granted
        if self.headers.get('Content-Type') != 'application/json':
            self.reply({'error': 'Expected application/json.'}, code=415)
            return
        try:
            body = json.loads(self.rfile.read(int(self.headers.get('Content-Length') or 0)))
        except ValueError:
            self.reply({'error': 'Could not parse the request.'}, code=400)
            return
        if self.path == '/api/data':
            self.save(body)
        elif self.path == '/api/chat':
            self.chat(body)
        elif self.path == '/api/undo':
            with ui_lock:
                self.reply({'ok': page.undo()})
        else:
            self.send_error(404)

    def save(self, body):
        rows = body.get('rows')
        if not valid_rows(rows):
            self.reply({'error': 'rows must be a list of lists of strings.'}, code=400)
            return
        with data_lock:
            # Refuse to overwrite changes the browser has not seen
            if body.get('version') != version(data_path):
                self.reply({'error': 'The file changed on disk.'}, code=409)
                return
            if not sheet:
                backup_data()
                write_csv(rows)
                self.reply({'version': version(data_path)})
                return
            try:
                content = excel.write(data_path, sheet, rows, body.get('rowsFrom'), body.get('colsFrom'))
            except ValueError as e:
                self.reply({'error': str(e)}, code=400)
                return
            backup_data()
            replace(data_path, content)
            saved = read_data()
            # Formulas have no calculated values after saving, so the browser needs their new text
            self.reply({'version': version(data_path), 'locked': saved['locked'], 'lost': saved['lost'],
                        'lockedText': [saved['rows'][r][c] for r, c in saved['locked']]})

    def chat(self, body):
        pane, model, message, session, rows, context = (
            body.get(k) for k in ('pane', 'model', 'message', 'session', 'rows', 'context'))
        if (pane not in ('data', 'ui') or model not in MODELS or not message or not isinstance(message, str)
                or (rows is not None and not valid_rows(rows)) or not isinstance(context or '', str)
                or (session and not re.fullmatch(r'[0-9a-f-]{36}', str(session)))):
            self.reply({'error': 'Bad chat request.'}, code=400)
            return
        # One JSON event per line, sent as they arrive
        self.send_response(200)
        self.send_header('Content-Type', 'application/x-ndjson')
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        events = ui_turn(model, message, session) if pane == 'ui' else run_claude(pane, model, message, session, rows, context)
        connected = True
        for ev in events:
            try:
                if connected:
                    self.wfile.write(json.dumps(ev).encode() + b'\n')
                    self.wfile.flush()
            except (BrokenPipeError, ConnectionResetError):
                connected = False  # page closed: drop an answer, but let an interface edit finish
                if pane == 'data':
                    events.close()
                    break

    def reply(self, content, kind='application/json', code=200):
        if not isinstance(content, bytes):
            content = json.dumps(content).encode()
        self.send_response(code)
        self.send_header('Content-Type', kind)
        self.send_header('Content-Length', str(len(content)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(content)

    def log_message(self, fmt, *args):
        if '/api/version' not in self.path:  # polled constantly
            super().log_message(fmt, *args)


def main():
    global data_path, sheet, page, excel
    p = argparse.ArgumentParser(prog='sloptable', description='Serve a CSV or Excel file as an editable spreadsheet with two Claude chats.')
    p.add_argument('file', nargs='?', help='.csv, .xlsx, or .xlsm file to open (default: the newest in the current folder)')
    p.add_argument('-l', '--like', metavar='OTHER', help='use a copy of the interface made for another file, given by path or name, or "default"')
    p.add_argument('-s', '--sheet', help='worksheet to open in an Excel file (default: the one Excel would show)')
    p.add_argument('-p', '--port', type=int, help='default: the first one free from 8000')
    args = p.parse_args()

    found = [args.file] if args.file else sorted(
        (f for f in glob.glob('*') if f.lower().endswith(TYPES)), key=os.path.getmtime)
    if not found or not os.path.isfile(found[-1]):
        sys.exit('No such file: %s' % args.file if args.file else 'No CSV or Excel file in this folder. Try: sloptable myfile.csv')
    data_path = os.path.abspath(found[-1])
    if data_path.lower().endswith('.xls'):
        sys.exit('Old .xls files are not supported. Save it as .xlsx in Excel first.')
    if data_path.lower().endswith(EXCEL_TYPES):
        try:
            import excel
        except ImportError:
            sys.exit('Excel files need openpyxl: pip install openpyxl')
        names = excel.sheet_names(data_path)
        sheet = args.sheet or names[0]
        if sheet not in names:
            sys.exit('No sheet called %r. The sheets are: %s' % (sheet, ', '.join(names)))
        if len(names) > 1:
            print('Opening sheet %r. Use --sheet for another: %s' % (sheet, ', '.join(n for n in names if n != sheet)))
    read_data()  # fail now, not in the browser, if it cannot be read

    page = Page(data_path)
    if args.like:
        before = page.state()
        try:
            page.use(args.like)
        except ValueError as e:
            sys.exit(str(e))
        page.finish(before)

    for port in [args.port] if args.port is not None else range(8000, 8100):
        try:
            server = ThreadingHTTPServer(('127.0.0.1', port), Handler)
            break
        except OSError as e:
            error = e
    else:
        sys.exit('Could not use port %d: %s' % (port, error.strerror))
    print('%s on http://localhost:%d  (Ctrl-C to stop)' % (data_name(), server.server_port), flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print('\nStopped.')


if __name__ == '__main__':
    main()
