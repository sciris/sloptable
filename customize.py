"""
Which spreadsheet page each data file uses, for serve.py.

default.html is the page for every file until its interface is changed. The first change makes a
copy in customizations/, named after the data file's path, and from then on that file uses its
copy. ~/data/my file.csv becomes customizations/data__my_file_csv.html.
"""

import datetime as dt
import os
import re
import shutil
import threading

ROOT = os.path.dirname(os.path.abspath(__file__))
DEFAULT = os.path.join(ROOT, 'default.html')
FOLDER = os.path.join(ROOT, 'customizations')
BACKUPS = os.path.join(ROOT, '.backups')


def stamp():
    return dt.datetime.now().strftime('%Y%m%d-%H%M%S-%f')


def replace(path, content):
    """Write a file in one step, so a crash cannot leave half of it."""
    tmp = path + '.tmp'
    with open(tmp, 'wb') as f:
        f.write(content)
    if os.path.exists(path):
        shutil.copymode(path, tmp)
    os.replace(tmp, path)


def read(path):
    with open(path, 'rb') as f:
        return f.read()


def name_for(data_path):
    """The customization name for a data file: its path, from the home folder if it is in there."""
    path, home = os.path.abspath(data_path), os.path.expanduser('~') + os.sep
    if path.startswith(home):
        path = path[len(home):]
    return re.sub(r'[^\w-]', '_', path.replace(os.sep, '__'))


def names():
    """Every customization, without its .html."""
    return sorted(f[:-5] for f in os.listdir(FOLDER) if f.endswith('.html')) if os.path.isdir(FOLDER) else []


def find(which):
    """The customization for a data file, given by path or just by name; ValueError if there is not exactly one."""
    if which == 'default':
        return None
    have = names()
    if which in have or name_for(which) in have:
        return which if which in have else name_for(which)
    base = re.sub(r'[^\w-]', '_', os.path.basename(which))
    found = [n for n in have if n.split('__')[-1] == base]
    if len(found) == 1:
        return found[0]
    raise ValueError('%s customization for %s. There %s: %s' % (
        'More than one' if found else 'No', which, 'are' if found else 'are these', ', '.join(found or have) or '(none yet)'))


class Page:
    """The page for one data file."""

    def __init__(self, data_path):
        self.name = name_for(data_path)
        self.own = os.path.join(FOLDER, self.name + '.html')
        self.request = os.path.join(FOLDER, self.name + '.use')  # see take_request()
        self.lock = threading.Lock()  # held while the page is being changed

    def path(self):
        return self.own if os.path.exists(self.own) else DEFAULT

    def theme(self):
        """The colors and fonts, for the chats to share: only variables and font imports, so it cannot break them."""
        for path in (self.path(), DEFAULT):
            m = re.search(r'<style id="theme">(.*?)</style>', read(path).decode('utf-8', 'replace'), re.S)
            if m:
                css = re.sub(r'/\*.*?\*/', '', m[1], flags=re.S)
                return '\n'.join(re.findall(r'@import\s+url\([^)]*\)[^;]*;', css) + re.findall(r':root[^{}]*\{[^{}]*\}', css)).encode()
        return b''

    # Each snapshot is the page before one change; an empty one means the default was in use

    def state(self):
        return read(self.own) if os.path.exists(self.own) else b''

    def restore(self, content):
        if content:
            os.makedirs(FOLDER, exist_ok=True)
            replace(self.own, content)
        elif os.path.exists(self.own):
            os.remove(self.own)

    def snapshots(self):
        if not os.path.isdir(BACKUPS):
            return []
        return sorted(os.path.join(BACKUPS, f) for f in os.listdir(BACKUPS) if f.startswith(self.name + ' ') and f.endswith('.html'))

    def snapshot(self, before):
        os.makedirs(BACKUPS, exist_ok=True)
        with open(os.path.join(BACKUPS, '%s %s.html' % (self.name, stamp())), 'wb') as f:
            f.write(before)

    def undo(self):
        """Go back to before the last change; False if there is none."""
        snaps = self.snapshots()
        if snaps:
            self.restore(read(snaps[-1]))
            os.remove(snaps[-1])
        return bool(snaps)

    def use(self, which):
        """Start again from a copy of another file's customization, or from 'default'."""
        source = find(which)
        self.restore(read(os.path.join(FOLDER, source + '.html')) if source else b'')

    def begin(self):
        """Make sure this file has its own page, ready to edit. Returns the state before."""
        before = self.state()
        if not before:
            self.restore(read(DEFAULT))
        return before

    def finish(self, before):
        """Keep a snapshot if the page changed, and drop a copy that is still the default."""
        if self.state() == read(DEFAULT):
            self.restore(b'')
        if self.state() != before:
            self.snapshot(before)

    def take_request(self):
        """Claude asks for another file's customization by writing its name to the .use file."""
        if not os.path.exists(self.request):
            return
        which = read(self.request).decode('utf-8', 'replace').strip()
        os.remove(self.request)
        self.use(which)
        if not self.state():
            self.restore(read(DEFAULT))  # it may go on to edit the page
