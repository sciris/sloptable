"""Keep the tests away from real customizations, chats, and backups, and from the real claude command."""

import json
import os
import sys
import threading
import urllib.error
import urllib.request
from http.server import ThreadingHTTPServer

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import chats
import customize
import serve

# Stands in for Claude Code. What it does depends on the message.
CLAUDE = r'''#!%s
import json, sys, time
def say(**ev): print(json.dumps(ev), flush=True)
def text(t): say(type='stream_event', event={'type': 'content_block_delta', 'delta': {'type': 'text_delta', 'text': t}})
message, args = sys.stdin.read(), sys.argv
session = '11111111-1111-4111-8111-111111111111'
if '--resume' in args and 'gone' in message and 'so far' not in message:
    say(type='result', is_error=True, session_id=session, errors=['No conversation found with session ID'])
    sys.exit(1)
say(type='system', subtype='init', session_id=session)
if 'page' in message:
    allowed = [a for a in args if a.startswith('Edit(./') and a.endswith('.html)')][0][7:-1]
    open(allowed, 'a').write('<!-- changed -->')
if 'slow' in message:
    text('Starting')
    time.sleep(30)
if 'edit' in message:
    open('edit.js', 'w').write('rows[1][0] = "x"')
text('You said: ' + message)
say(type='result', is_error=False, session_id=session)
'''


@pytest.fixture(autouse=True)
def folders(tmp_path, monkeypatch):
    for module, name in ((chats, 'FOLDER'), (customize, 'FOLDER'), (customize, 'BACKUPS'), (serve, 'FOLDER'), (serve, 'BACKUPS'), (serve, 'SEARCH')):
        monkeypatch.setattr(module, name, str(tmp_path / 'app' / {'FOLDER': module.__name__.replace('serve', 'customize')}.get(name, name)))
    monkeypatch.setattr(serve, 'opened', {})
    monkeypatch.setattr(serve, 'pages', {})
    command = tmp_path / 'bin' / 'claude'
    command.parent.mkdir()
    command.write_text(CLAUDE % sys.executable)
    command.chmod(0o755)
    monkeypatch.setenv('PATH', str(command.parent), prepend=os.pathsep)


@pytest.fixture
def data(tmp_path):
    """A folder with a data file in it."""
    folder = tmp_path / 'data'
    folder.mkdir()
    (folder / 'people.csv').write_bytes(b'name,city\r\nAda,London\r\nAlan,"Wilmslow, UK"')
    return folder


@pytest.fixture
def call(data):
    """Send the server a request about people.csv; returns the status and the reply."""
    serve.Handler.start = serve.open_file(str(data / 'people.csv'))
    server = ThreadingHTTPServer(('127.0.0.1', 0), serve.Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()

    def call(path, body=None, headers={}, file='people.csv'):
        url = 'http://localhost:%d%s' % (server.server_port, path)
        if file:
            url += ('&' if '?' in path else '?') + 'file=' + str(data / file)
        content = None if body is None else json.dumps(body).encode()
        request = urllib.request.Request(url, content, {'Content-Type': 'application/json', **headers})
        try:
            with urllib.request.urlopen(request, timeout=20) as r:
                status, text = r.status, r.read().decode()
        except urllib.error.HTTPError as e:
            status, text = e.code, e.read().decode()
        try:
            return status, json.loads(text)
        except ValueError:
            return status, text

    yield call
    server.shutdown()
    server.server_close()
