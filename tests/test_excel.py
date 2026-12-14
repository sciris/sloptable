import datetime as dt
import io

import openpyxl
import pytest
from openpyxl.styles import Font

import excel


@pytest.fixture
def book(tmp_path):
    def make(formula=False):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Data'
        ws.append(['Name', 'Qty', 'When'] + (['Double'] if formula else []))
        for i in range(1, 4):
            ws.append(['item%d' % i, i, dt.datetime(2026, 1, i)] + (['=B%d*2' % (i + 1)] if formula else []))
        ws['A3'].font = Font(bold=True)
        wb.create_sheet('Other')['A1'] = 'keep me'
        path = str(tmp_path / 'book.xlsx')
        wb.save(path)
        return path
    return make


def opened(content):
    return openpyxl.load_workbook(io.BytesIO(content))


def test_edit_keeps_everything_else(book):
    path = book()
    rows = excel.read(path, 'Data')['rows']
    assert rows[1] == ['item1', '1', '1/1/2026']
    rows[1][1], rows[2][2] = '10', '3/4/2027'
    wb = opened(excel.write(path, 'Data', rows))
    assert wb['Data']['B2'].value == 10 and wb['Data']['C3'].value == dt.datetime(2027, 3, 4)
    assert wb['Data']['A3'].font.b and wb['Other']['A1'].value == 'keep me'


def test_formatting_follows_a_moved_row(book):
    path = book()
    rows = excel.read(path, 'Data')['rows']
    ws = opened(excel.write(path, 'Data', [rows[0], rows[2], rows[3]], [0, 2, 3]))['Data']
    assert [c.value for c in ws['A']] == ['Name', 'item2', 'item3'] and ws['A2'].font.b


def test_formulas_are_protected(book):
    path = book(formula=True)
    d = excel.read(path, 'Data')
    assert d['fixed'] and len(d['locked']) == 3
    with pytest.raises(ValueError):  # removing a row would leave the formulas pointing at the wrong ones
        excel.write(path, 'Data', d['rows'][:1] + d['rows'][2:], [0, 2, 3])
    d['rows'][1][3] = '5'
    with pytest.raises(ValueError):
        excel.write(path, 'Data', d['rows'])


def test_create():
    ws = opened(excel.create([['a', 'b', 'c', 'd'], ['5', '2026-01-02', '=1+1', '007']])).active
    assert [c.value for c in ws[2]] == [5, dt.datetime(2026, 1, 2), '=1+1', '007']
    assert ws['C2'].data_type == 's'  # text, not a formula
