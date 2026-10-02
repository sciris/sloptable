#!/usr/bin/env python
"""
Serve the dashboard, and proxy its chat panel to the Claude Messages API.

Run this via ./serve rather than directly. Adapted from an earlier dashboard.

Two responsibilities:

  1. Static files. index.html fetches sloptable.json, so the dashboard needs a
     real HTTP server -- opening the file directly will not work.

  2. POST /api/chat. The browser cannot read environment variables, so it cannot
     hold an API key without embedding one in page source. Instead the browser
     posts just the conversation here, and this process adds the key from
     ANTHROPIC_API_KEY and forwards to the API. The key never reaches the
     browser, so there is nothing to leak via devtools, localStorage, or a
     screenshare.

The whole base is small enough (roughly 80k tokens, most of it the Notes field)
to put in the system prompt, so there is no retrieval step: the model sees every
record on every turn, which is what lets it count, compare, and say when nothing
matches. That block is marked cache_control, so repeat questions read it from
the prompt cache at a fraction of the input price; it only invalidates when
./update rewrites the JSON.

SECURITY: the data holds names, emails, and notes, and the proxy spends from
your Anthropic account, so keep the port private. Never forward it publicly.
"""

import json
import os
import sys
import urllib.error
import urllib.request
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

ROOT = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(ROOT, 'sloptable.json')

API_URL = 'https://api.anthropic.com/v1/messages'
API_VERSION = '2023-06-01'
# The chat panel's model toggle picks one of these by name: (model ID, max_tokens). Opus
# thinks before it answers, and the thinking counts against max_tokens, so it needs far
# more room; with 2048, a question spanning the whole base can end before any text.
MODELS = {
    'haiku': ('claude-haiku-4-5-20251001', 2048),  # fast and cheap; fine for most lookups
    'opus': ('claude-opus-5-5', 16000),  # slower, better at questions that reason across the whole base
}
DEFAULT_MODEL = 'haiku'

INSTRUCTIONS = """You answer questions about the %s, an Airtable base.

The complete base follows, one entry per record. It is every record, not a search result, so you can reason across all of it -- count things, compare records, spot gaps, and say when nothing matches.

Guidelines:
- Ground every claim in the records. If nothing matches, say so plainly instead of guessing at something plausible.
- Cite records by their exact name so the user can find them in the table.
- Prefer a short answer with specific projects over an exhaustive list, unless the user asks for a full list or a count.
- A record lists only the fields it has values for; a missing field means it is empty in Airtable.
- Answers are rendered as Markdown, so light formatting helps: short paragraphs, bullets, a small table when comparing several projects. Skip top-level headings in a short answer.
- The user is looking at a filterable table of this same data, so skip generic advice about searching and answer the actual question."""

_catalog = {'mtime': None, 'text': None}


def fmt(kind, v):
    """One field value as plain text; attachments keep only their filenames."""
    if kind == 'checkbox':
        return 'yes'
    if kind == 'multipleAttachments':
        return ', '.join(a['filename'] for a in v)
    if isinstance(v, list):
        return ', '.join(v)
    return str(v).strip().replace('\n', '\n    ')  # indent continuation lines under the field


def catalog():
    """Return the base as a text catalog, re-read when the JSON changes."""
    try:
        mtime = os.path.getmtime(DATA)
    except OSError:
        return None
    if _catalog['mtime'] != mtime:
        with open(DATA) as f:
            data = json.load(f)
        fields, records = data['fields'], data['records']
        primary = fields[0]['name']
        lines = ['Exported %s from %s: %d records, %d fields. Dates are ISO (YYYY-MM-DD).' % (
            data.get('generated', '?'), data.get('source', '?'), len(records), len(fields))]
        if data.get('empty_fields'):
            lines.append('Fields empty in every record, so omitted: %s.' % ', '.join(data['empty_fields']))
        lines.append('')
        for r in records:
            vals = r['fields']
            lines.append('### %s' % vals.get(primary, '(untitled)'))
            for f in fields[1:]:
                if f['name'] in vals:
                    lines.append('%s: %s' % (f['name'], fmt(f['type'], vals[f['name']])))
            lines.append('')
        _catalog['mtime'] = mtime
        _catalog['text'] = '\n'.join(lines)
        _catalog['title'] = data.get('title', 'Airtable base')
    return _catalog['text']


class Handler(SimpleHTTPRequestHandler):

    def do_POST(self):
        if self.path.rstrip('/') != '/api/chat':
            self.send_error(404)
            return
        try:
            body = json.loads(self.rfile.read(int(self.headers.get('Content-Length') or 0)))
        except (ValueError, TypeError):
            self.fail(400, 'Could not parse the request body as JSON.')
            return

        key = os.environ.get('ANTHROPIC_API_KEY')
        if not key:
            self.fail(503, 'ANTHROPIC_API_KEY is not set in the environment that is running '
                           './serve, so chat is unavailable. Export it, then restart ./serve.')
            return
        text = catalog()
        if text is None:
            self.fail(503, 'sloptable.json is missing, so there is nothing to ask about. '
                           'Run ./update to build it.')
            return

        model = body.get('model') or DEFAULT_MODEL
        if model not in MODELS:
            self.fail(400, 'Unknown model %r; expected one of: %s.' % (model, ', '.join(MODELS)))
            return

        payload = {
            'model': MODELS[model][0],
            'max_tokens': MODELS[model][1],
            'stream': True,
            # Two blocks so the cache breakpoint sits after the catalog: both are
            # identical turn to turn, so the whole prefix is a cache hit.
            'system': [
                {'type': 'text', 'text': INSTRUCTIONS % _catalog['title']},
                {'type': 'text', 'text': text, 'cache_control': {'type': 'ephemeral'}},
            ],
            'messages': body.get('messages') or [],
        }
        req = urllib.request.Request(
            API_URL, data=json.dumps(payload).encode(), method='POST',
            headers={'content-type': 'application/json',
                     'anthropic-version': API_VERSION,
                     'x-api-key': key})

        try:
            upstream = urllib.request.urlopen(req)
        except urllib.error.HTTPError as e:
            # Pass the API's own message through -- it explains overload, bad
            # keys, and spent credits better than anything invented here.
            detail = e.read().decode('utf-8', 'replace')
            try:
                detail = json.loads(detail)['error']['message']
            except (ValueError, KeyError, TypeError):
                pass
            self.fail(502, 'Claude API error (HTTP %s): %s' % (e.code, detail))
            return
        except urllib.error.URLError as e:
            self.fail(502, 'Could not reach the Claude API: %s' % e.reason)
            return

        # Relay the server-sent event stream verbatim so the panel can render
        # tokens as they arrive instead of waiting for the whole answer.
        self.send_response(200)
        self.send_header('Content-Type', 'text/event-stream')
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        try:
            with upstream:
                while True:
                    chunk = upstream.read(1024)
                    if not chunk:
                        break
                    self.wfile.write(chunk)
                    self.wfile.flush()
        except (BrokenPipeError, ConnectionResetError):
            pass  # the user closed the panel or reloaded mid-answer

    def fail(self, code, message):
        """Send a JSON error the chat panel can display as-is."""
        payload = json.dumps({'error': message}).encode()
        self.send_response(code)
        self.send_header('Content-Type', 'application/json')
        self.send_header('Content-Length', str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)


def main():
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8000
    if not os.environ.get('ANTHROPIC_API_KEY'):
        print('Warning: ANTHROPIC_API_KEY is not set, so the chat panel will report that it is\n'
              '         unavailable. The table view works regardless.\n', file=sys.stderr)
    server = ThreadingHTTPServer(('', port), partial(Handler, directory=ROOT))
    print('Dashboard on http://localhost:%d  (Ctrl-C to stop)' % port)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print('\nStopped.')


if __name__ == '__main__':
    main()
