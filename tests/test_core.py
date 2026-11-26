import json
from pathlib import Path
import pytest
from openpyxl import Workbook
from xlsx_to_access.core import run, sheets, run_lock


def workbook(path, formula=False):
    book = Workbook()
    s = book.active
    s.title = 'Orders'
    s.append(['ID', '订单-编号', 'Space Name'])
    s.append(['0001', '=1+1' if formula else 2, None])
    s = book.create_sheet('Items')
    s.append(['SKU'])
    s.append(['DEMO'])
    book.save(path)


@pytest.fixture
def setup(tmp_path):
    incoming = tmp_path / 'in'
    incoming.mkdir()
    workbook(incoming / 'demo.xlsx')
    return {'input_dir': str(incoming), 'output_dir': str(tmp_path / 'out'), 'settle_seconds': 0}


def fake(source, destination, hidden):
    mapping = []
    for table, fields, rows, info in sheets(source, hidden):
        info['rows'] = len(list(rows))
        mapping.append(info)
    destination.write_bytes(b'synthetic database stand-in')
    return mapping


def test_multisheet_and_headers(setup):
    rows = []
    for name, fields, values, info in sheets(Path(setup['input_dir']) / 'demo.xlsx'):
        rows.append((name, fields, list(values)))
    assert len(rows) == 2
    assert rows[0][1] == ['ID', '订单-编号', 'Space Name']
    assert rows[0][2] == [['0001', '2', None]]


def test_incremental_tamper_force(setup):
    calls = []
    def builder(*args):
        calls.append(1)
        return fake(*args)
    assert run(setup, builder) == 0
    assert run(setup, builder) == 0
    assert len(calls) == 1
    target = Path(setup['output_dir']) / 'demo.xlsx.accdb'
    target.write_bytes(b'tampered')
    assert run(setup, builder) == 0
    assert len(calls) == 2
    assert run(setup, builder, force=True) == 0
    assert len(calls) == 3


def test_failure_retains_previous(setup):
    assert run(setup, fake) == 0
    output = Path(setup['output_dir'])
    original = (output / 'demo.xlsx.accdb').read_bytes()
    state = (output / '.state.json').read_bytes()
    def broken(source, destination, hidden):
        destination.write_bytes(b'partial')
        raise RuntimeError('simulated failure')
    assert run(setup, broken, force=True) == 1
    assert (output / 'demo.xlsx.accdb').read_bytes() == original
    assert (output / '.state.json').read_bytes() == state
    assert not list(output.glob('.xlsx-stage-*'))


def test_source_race_retains_previous(setup):
    assert run(setup, fake) == 0
    def changed(source, destination, hidden):
        result = fake(source, destination, hidden)
        (Path(setup['input_dir']) / 'demo.xlsx').write_bytes(b'changed')
        return result
    assert run(setup, changed, force=True) == 1
    assert (Path(setup['output_dir']) / 'demo.xlsx.accdb').read_bytes() == b'synthetic database stand-in'


def test_formula_rejected(setup):
    workbook(Path(setup['input_dir']) / 'demo.xlsx', formula=True)
    assert run(setup, fake) == 1
    assert not (Path(setup['output_dir']) / 'demo.xlsx.accdb').exists()


def test_recent_deferred(setup):
    setup['settle_seconds'] = 3600
    assert run(setup, lambda *args: pytest.fail('should defer')) == 0


def test_nested_same_name(setup):
    nested = Path(setup['input_dir']) / 'nested'
    nested.mkdir()
    workbook(nested / 'demo.xlsx')
    setup['recursive'] = True
    assert run(setup, fake) == 0
    assert (Path(setup['output_dir']) / 'nested/demo.xlsx.accdb').exists()


def test_lock(tmp_path):
    with run_lock(tmp_path / 'lock'):
        with pytest.raises(RuntimeError):
            with run_lock(tmp_path / 'lock'):
                pass


def rules_book(path, values):
    book = Workbook()
    sheet = book.active
    sheet.append(['File Name', 'Valid From Date'])
    for value in values:
        sheet.append(value)
    book.save(path)


def read_rules(path):
    for table, fields, values, info in sheets(path):
        yield table, fields, list(values), info


def test_rules_primary_metadata_and_dates(tmp_path):
    from datetime import datetime
    path = tmp_path / 'dates.xlsx'
    rules_book(path, [('a', datetime(2026, 11, 26, 10, 30)),
                      ('b', '2026-01-02'), ('c', '03/04/2026'), ('d', None)])
    table, fields, rows, info = next(read_rules(path))
    assert table == 'Table1'
    assert info['primary_key'] == 'File Name'
    assert rows == [['a', '11/26/2026'], ['b', '01/02/2026'], ['c', '03/04/2026'], ['d', None]]


@pytest.mark.parametrize('values', [
    [('a', '2026-01-01'), ('A', '2026-01-02')],
    [(None, '2026-01-01')], [('   ', '2026-01-01')],
    [('x'*256, '2026-01-01')], [('a', '2026-02-30')],
    [('a', 46000)], [('a', '=TODAY()')],
])
def test_invalid_rules_fail(values, tmp_path):
    path = tmp_path / 'invalid.xlsx'
    rules_book(path, values)
    with pytest.raises(ValueError):
        list(read_rules(path))


def test_prefixed_hyphenated_headers_and_table_order(tmp_path):
    book = Workbook()
    book.active.append(['c-file-name', 'c-valid-from-date'])
    book.active.append(['unique.xlsx', '11-26-2026'])
    hidden = book.create_sheet('Hidden')
    hidden.sheet_state = 'hidden'
    hidden.append(['Other'])
    book.create_sheet('Other').append(['ID'])
    path = tmp_path / 'names.xlsx'
    book.save(path)
    result = list(read_rules(path))
    assert [r[0] for r in result] == ['Table1', 'Table2']
    assert result[0][3]['primary_key'] == 'c-file-name'
    assert result[0][1] == ['c-file-name', 'c-valid-from-date']
    assert result[0][2] == [['unique.xlsx', '11/26/2026']]
    assert result[1][3]['primary_key'] is None


def test_key_failure_keeps_old_output(setup):
    assert run(setup, fake) == 0
    target = Path(setup['output_dir']) / 'demo.xlsx.accdb'
    original = target.read_bytes()
    rules_book(Path(setup['input_dir']) / 'demo.xlsx', [('a', None), ('a', None)])
    assert run(setup, fake) == 1
    assert target.read_bytes() == original


def test_rule_version_rebuilds_previous_schema(setup):
    assert run(setup, fake) == 0
    path = Path(setup['output_dir']) / '.state.json'
    state = json.loads(path.read_text())
    state['demo.xlsx']['signature']['schema'] = 1
    path.write_text(json.dumps(state))
    calls = []
    def builder(*args):
        calls.append(True)
        return fake(*args)
    assert run(setup, builder) == 0
    assert calls == [True]

@pytest.mark.parametrize("headers", [
    ["ID", "id"], ["ID", None, "Name"], ["ID", "A.B"],
    ["ID", "x" * 65], ["ID", " Leading space"], ["ID", "Trailing space "],
])
def test_invalid_headers_are_never_renamed(headers, tmp_path):
    book = Workbook()
    book.active.append(headers)
    path = tmp_path / "bad.xlsx"
    book.save(path)
    with pytest.raises(ValueError):
        list(read_rules(path))


def test_data_under_missing_header_is_not_dropped(tmp_path):
    book = Workbook()
    book.active.append(["ID"])
    book.active.append(["1", "Unexpected"])
    path = tmp_path / "bad.xlsx"
    book.save(path)
    with pytest.raises(ValueError, match="data has no header"):
        list(read_rules(path))
