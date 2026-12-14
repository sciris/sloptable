import json
import threading
import time

import pytest

import serve


def events(reply):
    """The events of a chat reply, which has one per line."""
    return [json.loads(line) for line in reply.splitlines()]


def chat(call, message, pane='data', **more):
    return events(call('/api/chat', {'pane': pane, 'model': 'haiku', 'message': message, **more})[1])


def find(evs, kind):
    return [ev[kind] for ev in evs if kind in ev]


# ---- files ----

def test_save_changes_only_the_cell(call, data):
    _, d = call('/api/data')
    d['rows'][1][0] = 'Zed'
    assert call('/api/data', {'rows': d['rows'], 'version': d['version']})[0] == 200
    assert (data / 'people.csv').read_bytes() == b'name,city\r\nZed,London\r\nAlan,"Wilmslow, UK"'


def test_save_refuses_to_overwrite_outside_changes(call, data):
    _, d = call('/api/data')
    (data / 'people.csv').write_text('something,else\n')
    assert call('/api/data', {'rows': d['rows'], 'version': d['version']})[0] == 409
    assert (data / 'people.csv').read_text() == 'something,else\n'


def test_page_address(call, data):
    status, html = call(str(data / 'people.csv'), file=None)
    assert status == 200 and '<title>Sloptable</title>' in html
    assert call(str(data / 'nothing.csv'), file=None)[0] == 404


def test_only_data_files_can_be_opened(call, data):
    (data / 'secret.txt').write_text('secret')
    assert call('/api/data', file='secret.txt')[0] == 404
    assert call('/api/data', file=None)[0] == 404


def test_other_websites_are_refused(call):
    assert call('/api/data', headers={'Host': 'example.com'})[0] == 403
    assert call('/api/undo', {}, headers={'Content-Type': 'text/plain'})[0] == 415


def test_read_table_stays_in_the_folder(call, data):
    (data / 'sub').mkdir()
    (data / 'sub' / 'costs.csv').write_text('a\n1\n')
    (data.parent / 'outside.csv').write_text('a\n1\n')
    assert call('/api/table?name=sub/costs.csv')[1] == {'rows': [['a'], ['1']]}
    assert 'error' in call('/api/table?name=../outside.csv')[1]


# ---- saving new files ----

def test_export(call, data):
    assert call('/api/export', {'name': 'new.csv', 'rows': [['a'], ['1,2']]})[0] == 200
    assert (data / 'new.csv').read_text() == 'a\n"1,2"\n'
    assert call('/api/export', {'name': 'report.md', 'text': '# Hi'})[0] == 200
    assert (data / 'report.md').read_text() == '# Hi'


def test_export_asks_before_replacing_or_leaving_the_folder(call, data):
    (data / 'old.csv').write_text('old')
    (data / 'sub').mkdir()
    for name in ('old.csv', 'sub/new.csv'):
        assert 'ask' in call('/api/export', {'name': name, 'rows': [['a']]})[1]
    assert (data / 'old.csv').read_text() == 'old' and not (data / 'sub' / 'new.csv').exists()
    assert call('/api/export', {'name': 'old.csv', 'rows': [['a']], 'sure': True})[0] == 200
    assert (data / 'old.csv').read_text() == 'a\n'


@pytest.mark.parametrize('body', [
    {'name': 'people.csv', 'rows': [['a']], 'sure': True},  # the open file
    {'name': 'x.sh', 'text': 'echo'}, {'name': 'x.md', 'rows': [['a']]}, {'name': 'x.csv', 'text': 'a'}])
def test_export_refuses(call, data, body):
    before = (data / 'people.csv').read_bytes()
    assert 'error' in call('/api/export', body)[1]
    assert (data / 'people.csv').read_bytes() == before


# ---- customizations ----

def test_opening_another_file_offers_the_customization(call, data):
    (data / 'other.csv').write_text('a\n1\n')
    other = {'path': str(data / 'other.csv')}
    assert 'url' in call('/api/open', other)[1]  # nothing to keep yet
    chat(call, 'page', 'ui')
    assert call('/api/open', other)[1]['ask']
    assert 'url' in call('/api/open', {**other, 'keep': True})[1]
    assert call('/sheet/', file='other.csv')[1].endswith('<!-- changed -->')


def test_interface_change_and_undo(call):
    original = call('/sheet/')[1]
    chat(call, 'page', 'ui')
    assert call('/sheet/')[1] == original + '<!-- changed -->'
    assert call('/api/undo', {})[1] == {'ok': True}
    assert call('/sheet/')[1] == original


# ---- chats ----

def test_chat_is_recorded_and_carried_on(call):
    first = chat(call, 'hello')
    assert ''.join(find(first, 'text')) == 'You said: hello'
    id = find(first, 'chat')[0]
    chat(call, 'again', chat=id)
    _, saved = call('/api/chats?pane=data&id=' + id)
    assert find(saved['events'], 'user') == ['hello', 'again']
    assert [c['title'] for c in call('/api/chats?pane=data')[1]['chats']] == ['hello']
    assert call('/api/chats?pane=ui')[1]['chats'] == []


def test_chat_whose_session_is_gone_is_retold(call):
    id = find(chat(call, 'my color is teal'), 'chat')[0]
    evs = chat(call, 'gone', chat=id)
    assert 'my color is teal' in ''.join(find(evs, 'text')) and not find(evs, 'error')


def test_data_chat_returns_an_edit(call):
    assert find(chat(call, 'edit'), 'edit') == ['rows[1][0] = "x"']


@pytest.mark.parametrize('pane', ['data', 'ui'])
def test_stop(call, pane):
    original = call('/sheet/')[1]
    replies = []
    t = threading.Thread(target=lambda: replies.append(chat(call, 'slow page' if pane == 'ui' else 'slow edit', pane)))
    start = time.time()
    t.start()
    while not serve.runs or not next(iter(serve.runs.values()))['proc']:
        assert time.time() - start < 10
        time.sleep(0.05)
    time.sleep(0.5)  # let it make its change
    call('/api/stop', {'chat': next(iter(serve.runs))})
    t.join(10)
    assert find(replies[0], 'stopped') and not find(replies[0], 'edit') and not find(replies[0], 'error')
    assert call('/sheet/')[1] == original and not serve.runs
