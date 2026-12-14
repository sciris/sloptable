import os

import pytest

import customize
from customize import Page, find, name_for


def make(data_path, content=b'<style id="theme">:root { --accent: red; }</style>'):
    page = Page(data_path)
    before = page.state()
    page.restore(content)
    page.finish(before)
    return page


def test_name_for():
    assert name_for(os.path.expanduser('~/data/my file.csv')) == 'data__my_file_csv'
    assert name_for('/srv/a.csv') == '__srv__a_csv'


def test_find():
    make('/one/a.csv')
    make('/two/a.csv')
    make('/two/b.csv')
    assert find('/one/a.csv') == '__one__a_csv'
    assert find('b.csv') == '__two__b_csv'
    assert find('default') is None
    for which in ('a.csv', 'c.csv'):  # more than one, and none
        with pytest.raises(ValueError):
            find(which)


def test_use_makes_a_separate_copy():
    a, b = make('/x/a.csv'), Page('/x/b.csv')
    b.use('/x/a.csv')
    assert b.state() == a.state()
    a.restore(b'changed')
    assert b.state() != a.state()
    b.use('default')
    assert b.path() == customize.DEFAULT


def test_theme_is_only_variables():
    page = make('/x/a.csv', b'<style id="theme">:root { --accent: red; } body { display: none }</style>')
    assert b'--accent: red' in page.theme() and b'body' not in page.theme()
