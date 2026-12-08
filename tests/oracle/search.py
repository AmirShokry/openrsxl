"""
openrsxl.extended.find against a test of every value: for a file, queries
built from its own values (texts, numbers, dates, booleans), with and
without the search index, with and without the streaming features.
"""

import datetime
import hashlib
import io
import warnings

#: values sampled from a file to build its queries
SAMPLE = 3000
#: matches compared per query (find(..., limit=MAX_MATCHES)): the first ones
MAX_MATCHES = 200_000


def _src(src):
    return io.BytesIO(src) if isinstance(src, bytes) else src


def _load(src, data_only, **flags):
    import openrsxl.extended as ext

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return ext.load_workbook(_src(src), read_only=True, data_only=data_only, **flags)


def _values(wb):
    """(sheet, row, column, value) of every value iter_rows(values_only=True)
    gives over each sheet's bounds"""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        for ws in wb.worksheets:
            if not hasattr(ws, "iter_rows") or ws.max_row is None:
                continue
            rows = ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column, values_only=True)
            for r, row in enumerate(rows, 1):
                for c, v in enumerate(row, 1):
                    if v is not None:
                        yield ws.title, r, c, v


class _Digest:
    """count, hash and first items of a sequence of matches (memory-light:
    queries can match millions of cells)"""

    def __init__(self):
        self.n = 0
        self.h = hashlib.blake2b(digest_size=16)
        self.first = []

    def add(self, item):
        self.n += 1
        self.h.update(repr(item).encode("utf-8", "surrogatepass") + b"\x00")
        if len(self.first) < 3:
            self.first.append(item)

    def key(self):
        return self.n, self.h.digest()


def queries_for(sample):
    """queries built from sampled values"""
    from openrsxl.cell.rich_text import CellRichText

    texts = [str(v) for v in sample if isinstance(v, (str, CellRichText)) and str(v).strip()]
    numbers = [v for v in sample if isinstance(v, (int, float)) and not isinstance(v, bool) and v == v]
    dates = [v for v in sample if isinstance(v, (datetime.datetime, datetime.date))]
    out = [dict(regex=r"\d"), dict(between=(0, None)), dict(equals=True)]
    for t in texts[:: max(1, len(texts) // 2)][:2]:
        out.append(dict(equals=t))
        out.append(dict(contains=t[len(t) // 3 : len(t) // 3 + 3].upper(), case_sensitive=False))
    for n in numbers[:: max(1, len(numbers) // 2)][:2]:
        out.append(dict(equals=n))
        out.append(dict(between=(n - 10, n + 10)))
    if dates:
        d = dates[0]
        out.append(dict(between=(d, None)))
        out.append(dict(equals=d.date() if isinstance(d, datetime.datetime) else d))
    return out


def compare_search(src, limit=20):
    """Return a list of differences (empty = identical)."""
    import openrsxl.extended as ext
    from openrsxl.extended._search import _UNSET, _Query

    diffs = []
    for data_only in (False, True):
        for flags in ({}, {"read_all": True}):
            try:
                wb = _load(src, data_only, exact_dimensions=True, **flags)
                sample = []
                for item in _values(wb):
                    sample.append(item[3])
                    if len(sample) >= SAMPLE:
                        break
            except Exception:
                continue  # (load / data errors: the other oracles)
            queries = queries_for(sample)
            compiled = [
                _Query(q.get("equals", _UNSET), q.get("contains"), q.get("regex"), q.get("between"),
                       q.get("case_sensitive", True))
                for q in queries
            ]  # fmt: skip
            expected = [_Digest() for _ in queries]
            try:
                for sheet, r, c, v in _values(_load(src, data_only, exact_dimensions=True, **flags)):
                    for i, q in enumerate(compiled):
                        if q.test(v) and expected[i].n < MAX_MATCHES:
                            expected[i].add((sheet, r, c, type(v).__name__, repr(v)))
            except Exception:
                continue
            indexed = _load(src, data_only, **flags)
            for i, query in enumerate(queries):
                for index in (False, True):
                    wb = indexed if index else _load(src, data_only, **flags)
                    got = _Digest()
                    try:
                        with warnings.catch_warnings():
                            warnings.simplefilter("ignore")
                            for m in ext.find(wb, index=index, limit=MAX_MATCHES, **query):
                                got.add((m.sheet, m.row, m.column, type(m.value).__name__, repr(m.value)))
                        g = None
                    except Exception as e:
                        g = f"{type(e).__name__}: {e}"
                    e = expected[i]
                    if g is not None or got.key() != e.key():
                        g = g or f"{got.n} matches, first {got.first}"
                        diffs.append(
                            f"data_only={data_only} flags={flags} index={index} {query}: "
                            f"expected {e.n} matches, first {e.first}; got {g}"
                        )
                        if len(diffs) >= limit:
                            return diffs
    return diffs
