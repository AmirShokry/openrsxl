"""openrsxl.extended.find / find_header / the search index, against a test
of every value iter_rows(values_only=True) gives (and full mode's cells)"""

import datetime
import io
import math
import re
import warnings

import pytest
from test_extended import ACCESS_CASES, RICH, raw

import openrsxl
import openrsxl.extended as ext
from openrsxl import _native
from openrsxl.extended._search import _UNSET, _Query
from openrsxl.utils.datetime import from_excel

EDGE = raw(
    '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>2</v></c><c r="C1" t="s"><v>3</v></c>'
    '<c r="D1" t="inlineStr"><is><t>Inline Total</t></is></c></row>'
    '<row r="2"><c r="A2" t="b"><v>1</v></c><c r="B2" t="b"><v>0</v></c><c r="C2" t="e"><v>#N/A</v></c>'
    '<c r="D2" s="1"><v>45000</v></c><c r="E2" s="4"><v>45000.5</v></c><c r="F2" s="2"><v>0.25</v></c>'
    '<c r="G2" s="4"><v>0.75</v></c></row>'
    # the last cell of a column wins; -0; an int beyond 2**53; a float
    '<row r="3"><c r="A3"><v>5</v></c><c r="A3"><v>6</v></c><c r="B3"><v>-0</v></c>'
    '<c r="C3"><v>12345678901234567890</v></c><c r="D3"><v>1e-05</v></c><c r="E3"><v>9007199254740993</v></c></row>'
    # a row that does not advance is skipped by read-only iteration
    '<row r="2"><c r="A2"><v>99</v></c></row>'
    # formula with a string result, columns out of order
    '<row r="5"><c r="C5" t="str"><f>A1</f><v>zero</v></c><c r="B5"><v>7</v></c><c r="A5"><v>8</v></c></row>'
    '<row r="7"><c r="XFD7"><v>5</v></c></row>'
)

CASES = dict(ACCESS_CASES, edge=EDGE)

QUERIES = [
    dict(contains="o"),
    dict(contains="TOTAL", case_sensitive=False),
    dict(contains=""),
    dict(regex=r"^t"),
    dict(regex=re.compile("E$"), case_sensitive=False),
    dict(equals="zero"),
    dict(equals=" two "),
    dict(equals="#N/A"),
    dict(contains="="),
    dict(equals=5),
    dict(equals=0),
    dict(equals=6.0),
    dict(between=(100, 500)),
    dict(between=(None, 0)),
    dict(between=(1e-6, None)),
    dict(equals=12345678901234567890),
    dict(between=(9007199254740992, 9007199254740994)),
    dict(equals=True),
    dict(equals=False),
    dict(between=(datetime.datetime(2000, 1, 1), None)),
    dict(equals=from_excel(45000).date()),
    dict(equals=from_excel(45000.5)),
    dict(between=(datetime.date(2023, 3, 15), datetime.date(2023, 3, 15))),
    dict(between=(datetime.time(0), datetime.time(23))),
    dict(between=(datetime.timedelta(0), datetime.timedelta(days=1))),
]

FLAGS = [{}, {"read_all": True}, {"read_merged_cells": True}, {"read_hyperlinks": True}]


def _load(data, data_only=False, rich_text=False, **flags):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return ext.load_workbook(io.BytesIO(data), read_only=True, data_only=data_only, rich_text=rich_text, **flags)


def _key(sheet, row, col, v):
    return (sheet, row, col, type(v).__name__, repr(v))


def _query(kw):
    return _Query(kw.get("equals", _UNSET), kw.get("contains"), kw.get("regex"), kw.get("between"),
                  kw.get("case_sensitive", True))  # fmt: skip


def brute(data, kw, data_only, flags, rich_text=False):
    """every value iter_rows(values_only=True) gives over the sheet's bounds"""
    q = _query(kw)
    try:
        wb = _load(data, data_only, rich_text, exact_dimensions=True, **flags)
    except Exception:
        return None  # (the file does not load with these flags)
    out = []
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        for ws in wb.worksheets:
            if ws.max_row is None:
                continue
            rows = ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column, values_only=True)
            try:
                for r, row in enumerate(rows, 1):
                    for c, v in enumerate(row, 1):
                        if v is not None and q.test(v):
                            out.append(_key(ws.title, r, c, v))
            except Exception as e:
                return e
    return out


def found(wb, **kw):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return [_key(m.sheet, m.row, m.column, m.value) for m in ext.find(wb, **kw)]


@pytest.mark.parametrize("case", sorted(CASES))
@pytest.mark.parametrize("data_only", [False, True])
def test_find_is_a_test_of_every_value(case, data_only, monkeypatch):
    data = CASES[case]
    for flags in FLAGS:
        for kw in QUERIES:
            expected = brute(data, kw, data_only, flags)
            if expected is None:
                continue
            for native in (True, False):
                monkeypatch.setattr(_native, "ENABLED", native and _native._rs is not None)
                for index in (False, True):
                    if isinstance(expected, Exception):
                        # the data error of iteration
                        with pytest.raises(type(expected)):
                            found(_load(data, data_only, **flags), index=index, **kw)
                        continue
                    got = found(_load(data, data_only, **flags), index=index, **kw)
                    assert got == expected, (case, flags, kw, native, index)
            monkeypatch.undo()


def test_rich_text_by_its_text():
    data = CASES["edge"]
    wb = _load(data, rich_text=True)
    for index in (False, True):
        m = ext.find(wb, equals="three", index=index)
        assert [x.coordinate for x in m] == ["C1"]
        assert type(m[0].value).__name__ == "CellRichText" and str(m[0].value) == "three"
    assert found(_load(data, rich_text=True), contains="ree") == brute(data, dict(contains="ree"), False, {}, True)


def test_plain_read_only_worksheets():
    wb = openrsxl.load_workbook(io.BytesIO(RICH), read_only=True)
    for kw in QUERIES[:12]:
        expected = brute(RICH, kw, False, {})
        assert found(wb, index=False, **kw) == expected
        assert found(wb, index=True, **kw) == expected
    assert "_search_idx" in wb["Main"].__dict__


@pytest.mark.parametrize("case", sorted(CASES))
@pytest.mark.parametrize("data_only", [False, True])
def test_full_mode(case, data_only):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            wb = openrsxl.load_workbook(io.BytesIO(CASES[case]), data_only=data_only)
        except Exception:
            pytest.skip("full mode does not load this file (as openpyxl)")
    sizes = [(len(ws._cells), ws.max_row, ws.max_column) for ws in wb.worksheets]
    for kw in QUERIES:
        q = _query(kw)
        expected = sorted(
            (ws.title, r, c, type(cell.value).__name__, repr(cell.value))
            for ws in wb.worksheets
            for (r, c), cell in ws._cells.items()
            if cell.value is not None and q.test(cell.value)
        )
        # (the expectation's _cells.items() materialises cells; a new load)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            fresh = openrsxl.load_workbook(io.BytesIO(CASES[case]), data_only=data_only)
        order = {ws.title: i for i, ws in enumerate(fresh.worksheets)}
        stats = [ws._cells._stats()[1] for ws in fresh.worksheets if hasattr(ws._cells, "_stats")]
        got = found(fresh, **kw)
        assert got == sorted(expected, key=lambda k: (order[k[0]], k[1], k[2])), (case, kw)
        # nothing created or materialised by the search
        assert [(len(ws._cells), ws.max_row, ws.max_column) for ws in fresh.worksheets] == sizes
        assert [ws._cells._stats()[1] for ws in fresh.worksheets if hasattr(ws._cells, "_stats")] == stats


@pytest.mark.parametrize("data_only", [False, True])
def test_read_all_finds_what_full_mode_finds(data_only):
    full = openrsxl.load_workbook(io.BytesIO(RICH), data_only=data_only)
    for kw in QUERIES:
        assert found(_load(RICH, data_only, read_all=True), **kw) == found(full, **kw), kw


# -- API -------------------------------------------------------------------------


def test_match():
    m = ext.find(_load(RICH), contains="has value")[0]
    assert m == ("Main", "B30", 30, 2, "has value")
    assert (m.sheet, m.coordinate, m.row, m.column, m.value, m.column_letter) == (
        "Main", "B30", 30, 2, "has value", "B",
    )  # fmt: skip
    assert isinstance(m, ext.Match) and isinstance(m, tuple)


@pytest.mark.parametrize("index", [False, True])
def test_bounds_limit_and_sheets(index):
    wb = _load(RICH, read_all=True)
    every = ext.find(wb, between=(0, None), index=index)
    assert ext.find(wb, between=(0, None), index=index, limit=7) == every[:7]
    assert ext.find(wb, between=(0, None), index=index, limit=10**9) == every
    area = dict(min_row=3, max_row=10, min_col=2, max_col=4)
    assert ext.find(wb, between=(0, None), index=index, **area) == [
        m for m in every if 3 <= m.row <= 10 and 2 <= m.column <= 4
    ]
    assert ext.find(wb, between=(0, None), index=index, sheets="Main") == [m for m in every if m.sheet == "Main"]
    assert ext.find(wb["Main"], between=(0, None), index=index) == [m for m in every if m.sheet == "Main"]
    other = [s for s in wb.sheetnames if s != "Main"]
    assert ext.find(wb, between=(0, None), index=index, sheets=other) == [m for m in every if m.sheet != "Main"]
    # limit across sheets: the first matches in sheet order
    assert ext.find(wb, between=(0, None), index=index, limit=len(every) - 1) == every[:-1]


def test_limit_stops_the_scan_early(monkeypatch):
    calls = []
    real = _native._rs.SearchScanner if _native.ENABLED else None
    if real is None:
        pytest.skip("native engine")

    class Spy:
        def __init__(self, *a):
            self.s = real(*a)

        def next_batch(self, n):
            calls.append(n)
            return self.s.next_batch(1)

        @property
        def last_row(self):
            return self.s.last_row

    first = ext.find(_load(RICH)["Main"], between=(0, None), index=False)[0]
    monkeypatch.setattr(_native._rs, "SearchScanner", Spy)
    m = ext.find(_load(RICH)["Main"], between=(0, None), limit=1, index=False)
    assert m == [first] and len(calls) == 1  # one row read


def test_query_errors():
    ws = _load(RICH)["Main"]
    with pytest.raises(TypeError, match="exactly one"):
        ext.find(ws)
    with pytest.raises(TypeError, match="exactly one"):
        ext.find(ws, "a", contains="b")
    with pytest.raises(ValueError, match="empty cells"):
        ext.find(ws, None)
    with pytest.raises(ValueError, match="NaN"):
        ext.find(ws, math.nan)
    with pytest.raises(ValueError, match="NaN"):
        ext.find(ws, between=(math.nan, 1))
    with pytest.raises(ValueError, match="at least one bound"):
        ext.find(ws, between=(None, None))
    with pytest.raises(TypeError, match="pair"):
        ext.find(ws, between=5)
    with pytest.raises(TypeError, match="between"):
        ext.find(ws, between=(1, datetime.date(2020, 1, 1)))
    with pytest.raises(TypeError, match="between"):
        ext.find(ws, between=("a", "b"))
    with pytest.raises(TypeError, match="cannot search for a list"):
        ext.find(ws, [1])
    with pytest.raises(TypeError, match="str"):
        ext.find(ws, contains=5)
    with pytest.raises(TypeError, match="regex"):
        ext.find(ws, regex=5)
    with pytest.raises(ValueError, match="limit"):
        ext.find(ws, 5, limit=0)
    with pytest.raises(ValueError, match="min_row"):
        ext.find(ws, 5, min_row=0)
    with pytest.raises(TypeError, match="workbooks"):
        ext.find(ws, 5, sheets="Main")
    with pytest.raises(KeyError):
        ext.find(ws.parent, 5, sheets="nope")
    with pytest.raises(TypeError, match="cannot search"):
        ext.find(42, 5)


def test_find_header():
    data = raw(
        '<row r="1"><c r="A1" t="inlineStr"><is><t>Report</t></is></c></row>'
        '<row r="3"><c r="B3" t="inlineStr"><is><t> Entity No </t></is></c>'
        '<c r="C3" t="inlineStr"><is><t>Full legal name</t></is></c></row>'
        '<row r="4"><c r="B4"><v>1</v></c><c r="C4" t="inlineStr"><is><t>entity no</t></is></c></row>'
        '<row r="20"><c r="B20" t="inlineStr"><is><t>Entity No</t></is></c></row>'
    )
    wb = _load(data)
    for index in (False, True):
        m = ext.find_header(wb, "entity no", index=index)
        assert [x.coordinate for x in m] == ["B3", "C4"]
        assert m[0].column == 2 and m[0].column_letter == "B" and m[0].value == " Entity No "
        assert [x.coordinate for x in ext.find_header(wb, "Entity No", case_sensitive=True, index=index)] == ["B3"]
        assert [x.coordinate for x in ext.find_header(wb, contains="LEGAL", index=index)] == ["C3"]
        assert [x.coordinate for x in ext.find_header(wb, "entity no", header_rows=30, index=index)] == [
            "B3", "C4", "B20",
        ]  # fmt: skip
        assert [x.coordinate for x in ext.find_header(wb, regex=r"^rep", index=index)] == ["A1"]
    with pytest.raises(TypeError, match="str"):
        ext.find_header(wb, 5)
    with pytest.raises(ValueError, match="header_rows"):
        ext.find_header(wb, "x", header_rows=0)


# -- the index -----------------------------------------------------------------------


def test_search_index_flag_and_release():
    wb = _load(RICH)
    ext.find(wb, 5)
    assert "_search_idx" not in wb["Main"].__dict__  # no flag: scans
    ext.find(wb, 5, index=True)
    assert "_search_idx" in wb["Main"].__dict__
    ext.release_search_index(wb)
    assert "_search_idx" not in wb["Main"].__dict__
    for flags in ({"search_index": True}, {"read_all": True}):
        wb = _load(RICH, **flags)
        ext.find(wb, 5)
        assert "_search_idx" in wb["Main"].__dict__
        idx = wb["Main"].__dict__["_search_idx"]
        ext.find(wb, contains="x")
        assert wb["Main"].__dict__["_search_idx"] is idx  # built once
        ext.release_search_index(wb["Main"])
        assert "_search_idx" not in wb["Main"].__dict__
        ext.find(wb, 5, index=False)
        assert "_search_idx" not in wb["Main"].__dict__
    wb = _load(RICH, read_all=True, search_index=False)
    ext.find(wb, 5)
    assert "_search_idx" not in wb["Main"].__dict__


def test_index_after_close():
    wb = _load(RICH, search_index=True)
    expected = ext.find(wb, contains="a")
    wb.close()
    assert ext.find(wb, contains="a") == expected  # served by the index
    with pytest.raises(ValueError):
        ext.find(wb, contains="a", index=False)  # a scan reads the file


def test_index_in_threads():
    import threading

    wb = _load(RICH, search_index=True)
    expected = ext.find(_load(RICH), between=(0, None), index=False)
    got, errors = [], []

    def run():
        try:
            got.append(ext.find(wb, between=(0, None)))
        except Exception as e:  # pragma: no cover - reported below
            errors.append(e)

    threads = [threading.Thread(target=run) for _ in range(4)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    assert errors == [] and all(g == expected for g in got)
