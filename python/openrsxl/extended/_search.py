"""
openrsxl.extended.find / find_header: the cells of a worksheet whose value
matches a query, without a Python object per cell, with an optional search
index per read-only worksheet.

A search sees the value ``iter_rows(values_only=True)`` gives for each
position of the worksheet as loaded (``data_only``, merged cells, link
targets of empty cells ...), over every cell of the sheet. The native
reader rejects cells that cannot match; Python's predicate decides on the
remaining candidates, so the results are those of a test of every value.
"""

import datetime
import math
import re
import threading
import warnings
from array import array
from bisect import bisect_left, bisect_right
from typing import Any, NamedTuple

from openrsxl import _native
from openrsxl.cell.rich_text import CellRichText
from openrsxl.utils.cell import get_column_letter
from openrsxl.utils.datetime import from_excel, to_excel
from openrsxl.worksheet._read_only import ReadOnlyWorksheet as _ReadOnlyWorksheet
from openrsxl.worksheet._reader import WorkSheetParser
from openrsxl.worksheet.worksheet import Worksheet

_UNSET = object()
_LOCK = threading.RLock()
_SHIFT = 16
_COL_MASK = (1 << _SHIFT) - 1
#: rows per native batch (a limit is checked between batches)
_BATCH = 512


class Match(NamedTuple):
    """A matching cell: ``sheet`` (title), ``coordinate`` ("B5"), ``row``,
    ``column`` (1-based) and ``value`` (as ``iter_rows(values_only=True)``
    gives it)."""

    sheet: str
    coordinate: str
    row: int
    column: int
    value: Any

    @property
    def column_letter(self):
        return get_column_letter(self.column)


# -- queries ---------------------------------------------------------------


def _text_of(v):
    if isinstance(v, str):
        return v
    if isinstance(v, CellRichText):
        return str(v)
    return None


def _family(x):
    if isinstance(x, datetime.datetime):
        return "datetime"
    if isinstance(x, datetime.date):
        return "date"
    if isinstance(x, datetime.time):
        return "time"
    if isinstance(x, datetime.timedelta):
        return "timedelta"
    return None


def _as_family(v, family):
    """`v` comparable with values of `family`, or None"""
    if family == "datetime":
        if isinstance(v, datetime.datetime):
            return v
        if isinstance(v, datetime.date):
            return datetime.datetime.combine(v, datetime.time())
    elif family == "date":
        if isinstance(v, datetime.datetime):
            return v.date()
        if isinstance(v, datetime.date):
            return v
    elif family == "time":
        if isinstance(v, datetime.time):
            return v
    elif family == "timedelta":
        if isinstance(v, datetime.timedelta):
            return v
    return None


def _is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _widen(x, direction):
    """float bound for the native pre-filter, one step outwards"""
    if x is None:
        return direction
    try:
        f = float(x)
    except OverflowError:
        return direction
    return math.nextafter(f, direction)


class _Query:
    """
    kind: "text" (``text`` predicate on str values), "number" (``lo`` / ``hi``
    bounds, None = open), "bool" (``value``), or a temporal family (bounds
    of that family).
    """

    def __init__(self, equals, contains, regex, between, case_sensitive, strip=False):
        given = [
            name
            for name, v in (("equals", equals), ("contains", contains), ("regex", regex), ("between", between))
            if v is not _UNSET and v is not None
        ]
        if equals is None:
            raise ValueError("equals=None: empty cells are not searched")
        if len(given) != 1:
            raise TypeError("give exactly one of equals, contains, regex, between")
        how = given[0]
        self.lo = self.hi = self.value = self.text = None
        if how == "equals":
            self._equals(equals, case_sensitive, strip)
        elif how == "contains":
            if not isinstance(contains, str):
                raise TypeError("contains must be a str")
            if case_sensitive:
                self.text = lambda s, x=contains: x in s
            else:
                x = contains.casefold()
                self.text = lambda s: x in s.casefold()
            self.kind = "text"
        elif how == "regex":
            if isinstance(regex, re.Pattern):
                pattern = regex
                if not case_sensitive and not pattern.flags & re.IGNORECASE:
                    pattern = re.compile(pattern.pattern, pattern.flags | re.IGNORECASE)
            elif isinstance(regex, str):
                pattern = re.compile(regex, 0 if case_sensitive else re.IGNORECASE)
            else:
                raise TypeError("regex must be a str or a compiled pattern")
            self.text = lambda s: pattern.search(s) is not None
            self.kind = "text"
        else:
            self._between(between)

    def _equals(self, x, case_sensitive, strip):
        if isinstance(x, str):
            norm = str.strip if strip else None
            if case_sensitive:
                want = norm(x) if norm else x
                self.text = (lambda s: s.strip() == want) if norm else (lambda s: s == want)
            else:
                want = (x.strip() if norm else x).casefold()
                self.text = (lambda s: s.strip().casefold() == want) if norm else (lambda s: s.casefold() == want)
            self.kind = "text"
        elif isinstance(x, bool):
            self.kind = "bool"
            self.value = x
        elif _is_number(x):
            if isinstance(x, float) and math.isnan(x):
                raise ValueError("NaN is never equal to a cell value")
            self.kind = "number"
            self.lo = self.hi = x
        elif _family(x) is not None:
            self.kind = _family(x)
            self.lo = self.hi = x
        else:
            raise TypeError(f"cannot search for a {type(x).__name__}")

    def _between(self, between):
        try:
            lo, hi = between
        except (TypeError, ValueError):
            raise TypeError("between must be a pair (low, high); None for an open end") from None
        bounds = [b for b in (lo, hi) if b is not None]
        if not bounds:
            raise ValueError("between needs at least one bound")
        if all(_is_number(b) for b in bounds):
            if any(isinstance(b, float) and math.isnan(b) for b in bounds):
                raise ValueError("NaN is not a bound")
            self.kind = "number"
        else:
            families = {_family(b) for b in bounds}
            if len(families) != 1 or None in families:
                raise TypeError("between: two numbers, or two dates / datetimes / times / timedeltas (or None)")
            self.kind = families.pop()
        self.lo, self.hi = lo, hi

    # -- the exact test ----------------------------------------------------
    def test(self, v):
        kind = self.kind
        if kind == "text":
            t = _text_of(v)
            return t is not None and self.text(t)
        if kind == "number":
            if not _is_number(v):
                return False
            return (self.lo is None or self.lo <= v) and (self.hi is None or v <= self.hi)
        if kind == "bool":
            return type(v) is bool and v == self.value
        t = _as_family(v, kind)
        if t is None:
            return False
        lo = None if self.lo is None else _as_family(self.lo, kind)
        hi = None if self.hi is None else _as_family(self.hi, kind)
        try:
            return (lo is None or lo <= t) and (hi is None or t <= hi)
        except TypeError:  # naive / aware
            return False

    # -- the native pre-filter ---------------------------------------------
    def sst_test(self, s):
        """the test of a shared string (text queries)"""
        t = _text_of(s)
        return t is not None and self.text(t)

    def native(self):
        """(shared strings test, text, num, dates, bools) for the native
        pre-filters (read-only sheets get a mask instead, see _Ctx)"""
        if self.kind == "text":
            return self.sst_test, True, None, False, False
        if self.kind == "number":
            return None, False, (_widen(self.lo, -math.inf), _widen(self.hi, math.inf)), False, False
        if self.kind == "bool":
            return None, False, None, False, True
        return None, False, None, True, False


# -- positions ---------------------------------------------------------------


def _pack(row, col):
    return (row << _SHIFT) | col


def _unpack(pos):
    return pos >> _SHIFT, pos & _COL_MASK


class _Area:
    def __init__(self, min_row, max_row, min_col, max_col):
        for name, v in (("min_row", min_row), ("max_row", max_row), ("min_col", min_col), ("max_col", max_col)):
            if v is not None and (not isinstance(v, int) or isinstance(v, bool) or v < 1):
                raise ValueError(f"{name} must be a positive int or None")
        self.min_row = min_row or 1
        self.max_row = max_row
        self.min_col = min_col or 1
        self.max_col = max_col

    def native(self):
        return (self.min_row, self.max_row, self.min_col, self.max_col)

    def has(self, row, col):
        return (
            row >= self.min_row
            and (self.max_row is None or row <= self.max_row)
            and col >= self.min_col
            and (self.max_col is None or col <= self.max_col)
        )


# -- streaming worksheets: values as iter_rows(values_only=True) --------------


def _parser(ws, src):
    wb = ws.parent
    return WorkSheetParser(
        src,
        ws._shared_strings,
        data_only=wb.data_only,
        epoch=wb.epoch,
        date_formats=wb._date_formats,
        timedelta_formats=wb._timedelta_formats,
    )


def _python_cells(ws):
    """(position, value) of every cell with a value, as read-only mode's
    iteration places them (rows that do not advance are skipped, the last
    cell of a column wins)"""
    last = None
    with ws._get_source() as src, warnings.catch_warnings():
        warnings.simplefilter("ignore")
        for idx, cells in _parser(ws, src).parse():
            if last is not None and idx <= last:
                continue
            last = idx
            row = {}
            for c in cells:
                row[c["column"]] = c["value"]
            for col, v in row.items():
                if v is not None:
                    yield _pack(idx, col), v


def _links(ws):
    """{position: links} of the cells whose empty value a hyperlink fills"""
    out = {}
    for row, specs in getattr(ws, "_overlay", {}).items():
        for col, spec in specs.items():
            links = spec.get("links")
            if links and row >= 1 and col >= 1:
                out[_pack(row, col)] = links
    return out


class _Merged:
    """Positions read as None because a merged range covers them"""

    def __init__(self, ws):
        self.merge = getattr(ws, "_merge", None)
        self.covered = self.merge.covered_starts() if self.merge is not None else ()

    def hides(self, row, col):
        merge = self.merge
        if merge is None:
            return False
        for i in merge._candidates(row):
            r = merge.ranges[i]
            if r.min_row <= row <= r.max_row and r.min_col <= col <= r.max_col:
                if row == r.min_row and col == r.min_col and i not in self.covered:
                    continue
                return True
        return False


def _linked_values(ws, links, base, merged):
    """{position: value} of the linked cells (empty ones get the target)"""
    from ._streaming import _filled

    out = {}
    for pos, cell_links in links.items():
        row, col = _unpack(pos)
        v = None if merged.hides(row, col) else base.get(pos)
        for _how, link in cell_links:
            if v is None:
                v = _filled(ws, row, col, link)[0]
        out[pos] = v
    return out


class _Ctx:
    """State of one search: the shared strings test, once per string list"""

    def __init__(self, q):
        self.q = q
        self._masks = {}

    def mask(self, strings):
        """(mask, matching indices) of a shared strings list"""
        got = self._masks.get(id(strings))
        if got is None:
            test = self.q.text
            mask = bytes(
                [1 if (t := (s if type(s) is str else _text_of(s))) is not None and test(t) else 0 for s in strings]
            )
            matched = [m.start() for m in re.finditer(b"\x01", mask)]
            # (the list is kept: its id is not reused during the search)
            got = self._masks[id(strings)] = (mask, matched, strings)
        return got[0], got[1]

    def native(self, ws):
        """the native pre-filter arguments for a read-only worksheet"""
        q = self.q
        if q.kind == "text":
            return self.mask(ws._shared_strings)[0], True, None, False, False
        return q.native()


def _scan(ws, ctx, area, limit):
    """[(position, value)] of the matches of a read-only worksheet"""
    q = ctx.q
    links = _links(ws)
    merged = _Merged(ws)
    found = []
    base = {}
    last_row = None
    done = False
    if _native.ENABLED:
        try:
            with ws._get_source() as src:
                scanner = _native._rs.SearchScanner(
                    src,
                    _parser(ws, None),
                    _native.reader_helpers(),
                    *ctx.native(ws),
                    area.native(),
                    list(links),
                )
                while True:
                    batch = scanner.next_batch(_BATCH)
                    if batch is None:
                        break
                    candidates, watched = batch
                    for pos, v in candidates:
                        if q.test(v) and not merged.hides(*_unpack(pos)):
                            found.append((pos, v))
                    base.update(watched)
                    if limit is not None and len(found) >= limit:
                        last_row = scanner.last_row
                        break
            done = True
        except _native.NativeFallback:
            found, base, last_row = [], {}, None
    if not done:
        for pos, v in _python_cells(ws):
            row, col = _unpack(pos)
            if last_row is not None and row > last_row:
                break
            if not area.has(row, col):
                continue
            if pos in links:
                base[pos] = v
            elif q.test(v) and not merged.hides(row, col):
                found.append((pos, v))
                if limit is not None and len(found) >= limit:
                    last_row = row
    for pos, v in _linked_values(ws, links, base, merged).items():
        row, col = _unpack(pos)
        if (last_row is None or row <= last_row) and area.has(row, col) and q.test(v):
            found.append((pos, v))
    return found


# -- the search index ----------------------------------------------------------


def _array(code, data=b""):
    a = array(code)
    a.frombytes(data)
    return a


class _Index:
    """
    The values of a read-only worksheet by kind: shared strings and other
    texts with the positions of their cells, numbers and date serials
    sorted, the remaining values listed. ``base``: the values of the
    linked cells (see _linked_values).
    """

    __slots__ = (
        "strings", "s_ids", "s_off", "s_pos",
        "t_vals", "t_off", "t_pos",
        "ints", "i_pos", "floats", "f_pos",
        "dints", "di_pos", "dfloats", "df_pos",
        "others", "base",
    )  # fmt: skip

    @classmethod
    def native(cls, ws, links):
        with ws._get_source() as src:
            d = _native._rs.search_index(src, _parser(ws, None), _native.reader_helpers(), list(links))
        idx = cls()
        idx.strings = ws._shared_strings
        idx.s_ids = _array("I", d["sst_ids"])
        idx.s_off = _array("Q", d["sst_off"])
        idx.s_pos = _array("Q", d["sst_pos"])
        idx.t_vals = d["txt_vals"]
        idx.t_off = _array("Q", d["txt_off"])
        idx.t_pos = _array("Q", d["txt_pos"])
        idx.ints = _array("q", d["int_vals"])
        idx.i_pos = _array("Q", d["int_pos"])
        idx.floats = _array("d", d["float_vals"])
        idx.f_pos = _array("Q", d["float_pos"])
        idx.dints = _array("q", d["dint_vals"])
        idx.di_pos = _array("Q", d["dint_pos"])
        idx.dfloats = _array("d", d["dfloat_vals"])
        idx.df_pos = _array("Q", d["dfloat_pos"])
        idx.others = d["others"]
        idx.base = dict(d["watched"])
        return idx

    @classmethod
    def python(cls, ws, links):
        texts, ints, floats, others, base = {}, [], [], [], {}
        for pos, v in _python_cells(ws):
            if pos in links:
                base[pos] = v
            elif type(v) is str:
                texts.setdefault(v, []).append(pos)
            elif type(v) is int and -(2**63) <= v < 2**63:
                ints.append((v, pos))
            elif type(v) is float and not math.isnan(v):
                floats.append((v, pos))
            else:
                others.append((pos, v))
        idx = cls()
        idx.strings = []
        idx.s_ids, idx.s_off, idx.s_pos = _array("I"), _array("Q", bytes(8)), _array("Q")
        idx.t_vals = list(texts)
        idx.t_off = array("Q", [0])
        idx.t_pos = array("Q")
        for positions in texts.values():
            idx.t_pos.extend(positions)
            idx.t_off.append(len(idx.t_pos))
        ints.sort()
        floats.sort()
        idx.ints = array("q", [v for v, _ in ints])
        idx.i_pos = array("Q", [p for _, p in ints])
        idx.floats = array("d", [v for v, _ in floats])
        idx.f_pos = array("Q", [p for _, p in floats])
        idx.dints, idx.di_pos, idx.dfloats, idx.df_pos = _array("q"), _array("Q"), _array("d"), _array("Q")
        idx.others = others
        idx.base = base
        return idx

    def matches(self, ctx, epoch):
        """[(position, value)] of the indexed cells (linked cells excluded)"""
        q = ctx.q
        out = []
        if q.kind == "text":
            # shared strings: the matching ones of the workbook, looked up
            # in the sheet's (sorted) ids, or the sheet's ids tested
            mask, matched = ctx.mask(self.strings)
            ids, off, pos, strings = self.s_ids, self.s_off, self.s_pos, self.strings
            if len(matched) * 8 < len(ids):
                n = len(ids)
                for i in matched:
                    k = bisect_left(ids, i)
                    if k < n and ids[k] == i:
                        s = strings[i]
                        out.extend((p, s) for p in pos[off[k] : off[k + 1]])
            else:
                for k, i in enumerate(ids):
                    if mask[i]:
                        s = strings[i]
                        out.extend((p, s) for p in pos[off[k] : off[k + 1]])
            test = q.text
            off, pos = self.t_off, self.t_pos
            for k, s in enumerate(self.t_vals):
                if test(s):
                    out.extend((p, s) for p in pos[off[k] : off[k + 1]])
        elif q.kind == "number":
            for vals, positions in ((self.ints, self.i_pos), (self.floats, self.f_pos)):
                a = 0 if q.lo is None else bisect_left(vals, q.lo)
                b = len(vals) if q.hi is None else bisect_right(vals, q.hi)
                out.extend(zip(positions[a:b], vals[a:b]))
        elif q.kind in ("datetime", "date", "time"):
            window = _date_window(q, epoch)
            for vals, positions in ((self.dints, self.di_pos), (self.dfloats, self.df_pos)):
                a = bisect_left(vals, window[0])
                b = bisect_right(vals, window[1])
                for p, v in zip(positions[a:b], vals[a:b]):
                    v = from_excel(v, epoch)
                    if q.test(v):
                        out.append((p, v))
        test = q.test
        out.extend((p, v) for p, v in self.others if test(v))
        return out


def _date_window(q, epoch):
    """serials of the date / time cells that may match a temporal query"""
    if q.kind == "time":
        return (0.0, 1.0)  # times are the serials in [0, 1)
    try:
        # (2 days of margin: the 1900 leap year bug, rounding)
        lo = -math.inf if q.lo is None else to_excel(q.lo, epoch) - 2
        hi = math.inf if q.hi is None else to_excel(q.hi, epoch) + 3
    except Exception:
        return (-math.inf, math.inf)
    if lo != lo or hi != hi:  # NaN (unexpected types)
        return (-math.inf, math.inf)
    return (lo, hi)


def _index_of(ws, build):
    idx = ws.__dict__.get("_search_idx")
    if idx is None and build:
        with getattr(ws, "_lock", _LOCK):
            idx = ws.__dict__.get("_search_idx")
            if idx is None:
                links = _links(ws)
                if _native.ENABLED:
                    try:
                        idx = _Index.native(ws, links)
                    except _native.NativeFallback:
                        idx = None
                if idx is None:
                    idx = _Index.python(ws, links)
                ws._search_idx = idx
    return idx


def _indexed(ws, idx, ctx, area):
    q = ctx.q
    merged = _Merged(ws)
    found = []
    for pos, v in idx.matches(ctx, ws.parent.epoch):
        row, col = _unpack(pos)
        if area.has(row, col) and not merged.hides(row, col):
            found.append((pos, v))
    for pos, v in _linked_values(ws, _links(ws), idx.base, merged).items():
        row, col = _unpack(pos)
        if area.has(row, col) and q.test(v):
            found.append((pos, v))
    return found


# -- full mode -------------------------------------------------------------------


def _full(ws, q, area):
    store = ws._cells
    items = None
    if hasattr(store, "_search_candidates"):
        items = store._search_candidates(*q.native())
    if items is None:
        items = ((r, c, cell.value) for (r, c), cell in list(store.items()))
    return [(_pack(r, c), v) for r, c, v in items if area.has(r, c) and q.test(v)]


# -- public API --------------------------------------------------------------------


def _sheets(target, sheets):
    if isinstance(target, (Worksheet, _ReadOnlyWorksheet)):
        if sheets is not None:
            raise TypeError("sheets= is for workbooks")
        return [target]
    worksheets = getattr(target, "worksheets", None)
    if worksheets is None:
        raise TypeError(f"cannot search a {type(target).__name__}")
    if sheets is None:
        return [ws for ws in worksheets if isinstance(ws, (Worksheet, _ReadOnlyWorksheet))]
    names = [sheets] if isinstance(sheets, str) else list(sheets)
    out = []
    for name in names:
        ws = target[name]  # KeyError for an unknown sheet, as wb[name]
        if not isinstance(ws, (Worksheet, _ReadOnlyWorksheet)):
            raise TypeError(f"{name!r} is not a worksheet")
        out.append(ws)
    return out


def _search(target, q, area, sheets, limit, index):
    if limit is not None and (not isinstance(limit, int) or isinstance(limit, bool) or limit < 1):
        raise ValueError("limit must be a positive int or None")
    result = []
    ctx = _Ctx(q)
    for ws in _sheets(target, sheets):
        need = None if limit is None else limit - len(result)
        if need is not None and need <= 0:
            break
        if isinstance(ws, _ReadOnlyWorksheet):
            use = index
            if use is None:
                ext = getattr(ws, "_ext", None)
                use = bool(getattr(ext, "search_index", False)) or "_search_idx" in ws.__dict__
            if use:
                found = _indexed(ws, _index_of(ws, True), ctx, area)
            else:
                found = _scan(ws, ctx, area, need)
        elif isinstance(ws, Worksheet):
            found = _full(ws, q, area)
        else:  # pragma: no cover - filtered by _sheets
            continue
        found.sort(key=lambda m: m[0])
        if need is not None:
            del found[need:]
        title = ws.title
        for pos, v in found:
            row, col = _unpack(pos)
            result.append(Match(title, f"{get_column_letter(col)}{row}", row, col, v))
    return result


def find(
    target,
    equals=_UNSET,
    *,
    contains=None,
    regex=None,
    between=None,
    case_sensitive=True,
    min_row=None,
    max_row=None,
    min_col=None,
    max_col=None,
    sheets=None,
    limit=None,
    index=None,
):
    """
    The cells of a worksheet (or of the worksheets of a workbook) whose
    value matches, as a list of ``Match(sheet, coordinate, row, column,
    value)`` in sheet order, then row by row.

    Give exactly one query:

    :param equals: a str (the whole text; ``case_sensitive``), a number
        (int / float cells equal to it, ``5`` matches ``5.0``; not
        booleans), a bool, or a date / datetime / time / timedelta (a date
        matches the datetimes of that day)
    :param contains: text containing this str (``case_sensitive``)
    :param regex: text in which this regular expression (``re`` syntax, str
        or compiled) is found (``re.search``; ``case_sensitive=False`` adds
        ``re.IGNORECASE``)
    :param between: ``(low, high)``, inclusive, None for an open end: two
        numbers (int / float cells), or two dates / datetimes / times /
        timedeltas (cells of that kind)
    :param case_sensitive: for text queries (default True)

    The value of a cell is the one ``iter_rows(values_only=True)`` gives
    for it: formula text (``"=SUM(A1:A3)"``) with ``data_only=False``, the
    saved result with ``data_only=True``; None for the cells a merged range
    covers (``read_merged_cells``), the link target for empty linked cells
    (``read_hyperlinks``). Text queries match str values, also error values
    (``"#N/A"``) and formula text; rich text (``rich_text=True``) by its
    plain text. Every cell of the sheet is searched, also outside the
    sheet's ``<dimension>``.

    :param min_row: / ``max_row`` / ``min_col`` / ``max_col``: only these
        rows / columns (1-based, inclusive)
    :param sheets: (workbook) a sheet name or a list of names
    :param limit: at most this many matches (the first ones); the scan of
        a read-only sheet stops early
    :param index: (read-only worksheets) True: use the sheet's search
        index, built by the first search (one pass) and kept until
        ``release_search_index``; False: scan the sheet; None (default):
        the index if ``load_workbook(..., search_index=True)`` (or
        ``read_all=True``) or if it was built already. Full-mode worksheets
        are searched in memory, without index.

    Read-only worksheets are read in one native pass per search (cells
    that cannot match are rejected without creating Python objects); with
    the index, a search costs a lookup (exact text, numbers) or a pass over
    the distinct texts of the sheet.
    """
    q = _Query(equals, contains, regex, between, case_sensitive)
    return _search(target, q, _Area(min_row, max_row, min_col, max_col), sheets, limit, index)


def find_header(
    target,
    equals=_UNSET,
    *,
    contains=None,
    regex=None,
    case_sensitive=False,
    header_rows=10,
    sheets=None,
    limit=None,
    index=None,
):
    """
    Header cells: text cells of the first ``header_rows`` rows (default
    10) matching the query, as ``find`` (``Match.column`` /
    ``Match.column_letter`` is the column under the header). ``equals``
    compares the text without leading / trailing whitespace; text queries
    are case-insensitive by default. Example::

        m = find_header(ws, "Entity No")[0]
        for (value,) in ws.iter_rows(min_row=m.row + 1, min_col=m.column,
                                     max_col=m.column, values_only=True):
            ...
    """
    if not isinstance(header_rows, int) or isinstance(header_rows, bool) or header_rows < 1:
        raise ValueError("header_rows must be a positive int")
    if equals is not _UNSET and not isinstance(equals, str):
        raise TypeError("find_header: equals must be a str")
    q = _Query(equals, contains, regex, None, case_sensitive, strip=True)
    return _search(target, q, _Area(None, header_rows, None, None), sheets, limit, index)


def release_search_index(obj):
    """Free the search index of a read-only worksheet (or of every worksheet
    of a workbook); the next indexed search builds it again"""
    sheets = getattr(obj, "_sheets", None)
    for ws in [obj] if sheets is None else sheets:
        d = getattr(ws, "__dict__", None)
        if d is not None:
            d.pop("_search_idx", None)
