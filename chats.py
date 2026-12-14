"""
A record of each chat, for serve.py, so that the page can show it again later.

Each chat is a file in .chats/, in a folder for its data file. It has one JSON event per line: the
user's messages, what Claude sent back (see run_claude() in serve.py), and notes of what the app
then did. Claude's own memory of a chat is kept by Claude Code, under the session id; if that is
gone, transcript() stands in for it.
"""

import json
import os
import re

from customize import ROOT, stamp

FOLDER = os.path.join(ROOT, '.chats')


class Chat:
    """One chat about a data file, either new or, given an id, an earlier one."""

    def __init__(self, key, pane, id=None):
        self.id = id or stamp()
        self.path = os.path.join(FOLDER, key, '%s %s.jsonl' % (pane, self.id))
        if id and not (re.fullmatch(r'[\d-]+', str(id)) and os.path.exists(self.path)):
            raise ValueError('That chat is no longer there.')

    def add(self, event):
        os.makedirs(os.path.dirname(self.path), mode=0o700, exist_ok=True)
        with open(self.path, 'a', encoding='utf-8') as f:
            f.write(json.dumps(event) + '\n')

    def events(self):
        if not os.path.exists(self.path):
            return []
        with open(self.path, encoding='utf-8') as f:
            return [json.loads(line) for line in f]

    def session(self):
        return next((ev.get('session') or ev['began'] for ev in reversed(self.events()) if ev.get('session') or ev.get('began')), None)

    def transcript(self):
        """The chat as text, without Claude's steps; only the end of it if it is very long."""
        out = []
        for ev in self.events():
            for kind, who in (('user', 'User'), ('text', 'You'), ('note', 'App')):
                if ev.get(kind, '').strip():
                    out.append('%s: %s' % (who, ev[kind].strip()))
        return '\n\n'.join(out)[-30000:]

    def record(self, events):
        """Pass events on, saving them along the way, with pieces of text joined up."""
        text = {}
        try:
            for ev in events:
                kind = next(iter(ev))
                if kind not in text and text:
                    self.add(text)
                    text = {}
                if kind in ('text', 'think'):
                    text = {kind: text.get(kind, '') + ev[kind]}
                elif kind not in ('status', 'chat'):
                    self.add(ev)
                yield ev
        finally:
            if text:
                self.add(text)
            events.close()


def chats(key, pane):
    """The chats about a data file, with the latest first."""
    folder = os.path.join(FOLDER, key)
    out = []
    for name in os.listdir(folder) if os.path.isdir(folder) else []:
        if name.startswith(pane + ' ') and name.endswith('.jsonl'):
            path = os.path.join(folder, name)
            with open(path, encoding='utf-8') as f:
                title = json.loads(f.readline()).get('user', '')
            out.append({'id': name[len(pane) + 1:-6], 'title': title[:200], 'time': os.path.getmtime(path)})
    return sorted(out, key=lambda c: -c['time'])
