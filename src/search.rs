//! openrsxl.extended search: the cells of a worksheet that may match a
//! query, and a search index, without a Python object per cell.
//!
//! The values are those `iter_rows(values_only=True)` yields at each
//! position (read-only mode's row logic: rows that do not advance are
//! skipped, the last cell of a column wins). The native side only rejects
//! cells that cannot match (a number for a text query, a shared string
//! whose text was rejected by Python's predicate ...); the exact test of
//! the remaining candidates is Python's, so results are exact by
//! construction. Positions are packed `row << 16 | column`.

use std::collections::{HashMap, HashSet};

use pyo3::prelude::*;
use pyo3::types::{PyBytes, PyDict, PyList};

use crate::pysource::PyFileSource;
use crate::sheet::{fallback_err, CellRec, Helpers, Item, Settings, SheetError, SheetParser, Val};
use crate::NativeFallback;

const COL_BITS: u32 = 16;
const MAX_COL: i64 = (1 << COL_BITS) - 1;
const MAX_ROW: i64 = 1 << 46;
/// integers whose magnitude reaches 2**53 are not exact as f64
const EXACT_INT: u64 = 1 << 53;

fn pack(row: i64, col: i64) -> PyResult<u64> {
    if !(1..=MAX_ROW).contains(&row) || !(1..=MAX_COL).contains(&col) {
        return Err(NativeFallback::new_err("position outside the packed range"));
    }
    Ok(((row as u64) << COL_BITS) | col as u64)
}

fn native_err(py: Python<'_>, e: SheetError) -> PyErr {
    let e = fallback_err(py, e);
    if e.is_instance_of::<NativeFallback>(py) {
        e
    } else {
        NativeFallback::new_err(format!("native reader error: {}", e))
    }
}

fn new_parser(
    py: Python<'_>,
    source: Py<PyAny>,
    parser: &Bound<'_, PyAny>,
    helpers: &Bound<'_, PyDict>,
) -> PyResult<SheetParser<PyFileSource>> {
    let h = Helpers::from_dict(helpers)?;
    let st = Settings::from_parser(parser)?;
    // warnings and row dimensions are not needed: throw-away containers
    Ok(SheetParser::new(
        py,
        PyFileSource::new(source),
        h,
        st,
        PyList::empty(py).unbind(),
        PyDict::new(py).unbind(),
    ))
}

/// The cells of a row as read-only mode's _get_row places them: the last
/// cell of each column (file order otherwise kept).
fn last_per_column(recs: Vec<CellRec>) -> Vec<CellRec> {
    if recs.windows(2).all(|w| w[0].column < w[1].column) {
        return recs;
    }
    let mut last: HashMap<i64, usize> = HashMap::with_capacity(recs.len());
    for (i, c) in recs.iter().enumerate() {
        last.insert(c.column, i);
    }
    let mut keep: Vec<usize> = last.into_values().collect();
    keep.sort_unstable();
    let mut slots: Vec<Option<CellRec>> = recs.into_iter().map(Some).collect();
    keep.into_iter().map(|i| slots[i].take().unwrap()).collect()
}

/// Rows in the order read-only iteration yields them: a row whose index
/// does not advance is skipped (openpyxl's `counter <= idx`).
struct Rows {
    parser: SheetParser<PyFileSource>,
    last_idx: i64,
    done: bool,
}

impl Rows {
    fn next(&mut self, py: Python<'_>) -> PyResult<Option<(i64, Vec<CellRec>)>> {
        if self.done {
            return Ok(None);
        }
        loop {
            match self.parser.next_item(py).map_err(|e| native_err(py, e))? {
                Item::Eof => {
                    self.done = true;
                    return Ok(None);
                }
                Item::Element(..) => {}
                Item::Row(idx, recs) => {
                    if idx <= self.last_idx {
                        continue;
                    }
                    self.last_idx = idx;
                    // (warnings are replayed by iteration, not by search)
                    self.parser.actions.bind(py).call_method0("clear")?;
                    return Ok(Some((idx, last_per_column(recs))));
                }
            }
        }
    }
}

/// Which compact values may match a query (Python tests the candidates).
struct Query {
    /// per shared string: 1 if Python's predicate accepted its text
    mask: Option<Vec<u8>>,
    /// inline strings, formulas, errors (str values)
    text: bool,
    /// numbers within [lo, hi] (bounds already widened by Python)
    num: Option<(f64, f64)>,
    /// dates / times converted natively
    dates: bool,
    bools: bool,
}

impl Query {
    fn wants(&self, v: &Val) -> bool {
        match v {
            Val::None => false,
            Val::Sst(i) => match &self.mask {
                Some(m) => m.get(*i as usize).is_none_or(|b| *b != 0),
                None => false,
            },
            Val::Int(i) => match self.num {
                Some((lo, hi)) => {
                    i.unsigned_abs() >= EXACT_INT || (lo <= *i as f64 && *i as f64 <= hi)
                }
                None => false,
            },
            Val::Float(f) => match self.num {
                Some((lo, hi)) => lo <= *f && *f <= hi,
                None => false,
            },
            Val::Bool(_) => self.bools,
            Val::Text(_) | Val::Shared { .. } => self.text,
            Val::DateInt(_) | Val::DateFloat(_) => self.dates,
            // any other Python value: let Python decide
            Val::Py(_) => true,
        }
    }
}

/// Bounds of the positions searched (inclusive; None: unbounded).
#[derive(Clone, Copy)]
struct Area {
    min_row: i64,
    max_row: Option<i64>,
    min_col: i64,
    max_col: Option<i64>,
}

impl Area {
    fn has_col(&self, c: i64) -> bool {
        c >= self.min_col && self.max_col.is_none_or(|m| c <= m)
    }
}

/// Streaming search of one worksheet:
/// `SearchScanner(source, parser, helpers, mask, text, num, dates, bools,
/// area, watch)`; `next_batch(rows)` returns `(candidates, watched)` -
/// lists of `(packed position, value)` - for the next `rows` rows, or None
/// at the end. `watch`: packed positions whose value is always returned
/// (in `watched`, not in `candidates`) - cells whose value the features
/// change (hyperlinks fill empty cells).
#[pyclass]
pub struct SearchScanner {
    rows: Rows,
    query: Query,
    area: Area,
    watch: HashSet<u64>,
}

#[pymethods]
impl SearchScanner {
    #[new]
    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (source, parser, helpers, mask, text, num, dates, bools, area, watch))]
    fn new(
        py: Python<'_>,
        source: Py<PyAny>,
        parser: &Bound<'_, PyAny>,
        helpers: &Bound<'_, PyDict>,
        mask: Option<Vec<u8>>,
        text: bool,
        num: Option<(f64, f64)>,
        dates: bool,
        bools: bool,
        area: (i64, Option<i64>, i64, Option<i64>),
        watch: Vec<u64>,
    ) -> PyResult<Self> {
        Ok(SearchScanner {
            rows: Rows {
                parser: new_parser(py, source, parser, helpers)?,
                last_idx: i64::MIN,
                done: false,
            },
            query: Query {
                mask,
                text,
                num,
                dates,
                bools,
            },
            area: Area {
                min_row: area.0,
                max_row: area.1,
                min_col: area.2,
                max_col: area.3,
            },
            watch: watch.into_iter().collect(),
        })
    }

    /// index of the last row read (every row up to it has been reported)
    #[getter]
    fn last_row(&self) -> i64 {
        self.rows.last_idx
    }

    #[allow(clippy::type_complexity)]
    fn next_batch(
        &mut self,
        py: Python<'_>,
        rows: usize,
    ) -> PyResult<Option<(Py<PyList>, Py<PyList>)>> {
        let found = PyList::empty(py);
        let watched = PyList::empty(py);
        let mut n = 0;
        while n < rows {
            let Some((idx, recs)) = self.rows.next(py)? else {
                break;
            };
            if self.area.max_row.is_some_and(|m| idx > m) {
                self.rows.done = true;
                break;
            }
            n += 1;
            if idx < self.area.min_row {
                continue;
            }
            for c in recs {
                if !self.area.has_col(c.column) {
                    continue;
                }
                let pos = pack(idx, c.column)?;
                let watch = !self.watch.is_empty() && self.watch.contains(&pos);
                if watch || self.query.wants(&c.val) {
                    let v = self.rows.parser.val_to_py(py, c.val)?;
                    if watch {
                        watched.append((pos, v))?;
                    } else {
                        found.append((pos, v))?;
                    }
                }
            }
        }
        if n == 0 {
            return Ok(None);
        }
        Ok(Some((found.unbind(), watched.unbind())))
    }
}

fn bytes_of<T: Copy, const N: usize>(
    py: Python<'_>,
    v: &[T],
    f: impl Fn(T) -> [u8; N],
) -> Py<PyBytes> {
    let mut out = Vec::with_capacity(v.len() * N);
    for x in v {
        out.extend_from_slice(&f(*x));
    }
    PyBytes::new(py, &out).unbind()
}

/// Groups of positions by key, in key order: (keys, offsets, positions) -
/// the positions of keys[i] are positions[offsets[i]..offsets[i + 1]].
fn grouped<K: Ord + Copy>(mut v: Vec<(K, u64)>) -> (Vec<K>, Vec<u64>, Vec<u64>) {
    v.sort_unstable_by(|a, b| a.0.cmp(&b.0).then(a.1.cmp(&b.1)));
    let mut keys = Vec::new();
    let mut offsets = vec![0u64];
    let mut positions = Vec::with_capacity(v.len());
    for (k, pos) in v {
        if keys.last() != Some(&k) {
            if !keys.is_empty() {
                offsets.push(positions.len() as u64);
            }
            keys.push(k);
        }
        positions.push(pos);
    }
    if !keys.is_empty() {
        offsets.push(positions.len() as u64);
    }
    (keys, offsets, positions)
}

/// Text of a str value (inline strings, formula text, errors), natively.
fn text_of(p: &SheetParser<PyFileSource>, v: &Val) -> Option<String> {
    match v {
        Val::Text(s) => Some(s.clone()),
        Val::Shared { master, dest } => match &p.masters[*master as usize] {
            crate::sheet::Shared::Native(t) => t.translate(*dest).ok(),
            crate::sheet::Shared::Py(_) => None,
        },
        _ => None,
    }
}

/// The search index of a worksheet, in one pass:
/// `search_index(source, parser, helpers, watch)` -> dict of
/// * `sst_ids` (u32) / `sst_off` / `sst_pos`: the shared strings used, the
///   positions of shared string `sst_ids[i]` are
///   `sst_pos[sst_off[i]:sst_off[i + 1]]` (u64 arrays)
/// * `txt_vals` (list of distinct str) / `txt_off` / `txt_pos`: the other
///   str values (inline strings, formula text, string results, errors)
/// * `int_vals` / `int_pos`, `float_vals` / `float_pos`: numbers sorted by
///   (value, position) (i64 / f64 / u64; NaN is in `others`)
/// * `dint_vals` / `dint_pos`, `dfloat_vals` / `dfloat_pos`: the serials of
///   the date / time cells converted natively, sorted
/// * `others`: [(position, value)] of the other values
/// * `watched`: [(position, value)] of the `watch` positions (only there)
#[pyfunction]
pub fn search_index<'py>(
    py: Python<'py>,
    source: Py<PyAny>,
    parser: &Bound<'py, PyAny>,
    helpers: &Bound<'py, PyDict>,
    watch: Vec<u64>,
) -> PyResult<Bound<'py, PyDict>> {
    let mut rows = Rows {
        parser: new_parser(py, source, parser, helpers)?,
        last_idx: i64::MIN,
        done: false,
    };
    let n_sst = rows.parser.st.shared_len;
    let watch: HashSet<u64> = watch.into_iter().collect();
    let mut sst: Vec<(u32, u64)> = Vec::new();
    let mut texts: HashMap<String, u32> = HashMap::new();
    let mut text_list: Vec<String> = Vec::new();
    let mut txt: Vec<(u32, u64)> = Vec::new();
    let mut ints: Vec<(i64, u64)> = Vec::new();
    let mut floats: Vec<(OrdF64, u64)> = Vec::new();
    let mut dints: Vec<(i64, u64)> = Vec::new();
    let mut dfloats: Vec<(OrdF64, u64)> = Vec::new();
    let others = PyList::empty(py);
    let watched = PyList::empty(py);
    while let Some((idx, recs)) = rows.next(py)? {
        for c in recs {
            let pos = pack(idx, c.column)?;
            if !watch.is_empty() && watch.contains(&pos) {
                watched.append((pos, rows.parser.val_to_py(py, c.val)?))?;
                continue;
            }
            match c.val {
                Val::None => {}
                Val::Sst(i) if (i as usize) < n_sst => sst.push((i, pos)),
                Val::Int(i) => ints.push((i, pos)),
                Val::Float(f) if !f.is_nan() => floats.push((OrdF64(f), pos)),
                Val::DateInt(i) => dints.push((i, pos)),
                Val::DateFloat(f) if !f.is_nan() => dfloats.push((OrdF64(f), pos)),
                ref v @ (Val::Text(_) | Val::Shared { .. }) => match text_of(&rows.parser, v) {
                    Some(t) => {
                        let id = match texts.get(&t) {
                            Some(id) => *id,
                            None => {
                                let id = text_list.len() as u32;
                                texts.insert(t.clone(), id);
                                text_list.push(t);
                                id
                            }
                        };
                        txt.push((id, pos));
                    }
                    None => others.append((pos, rows.parser.val_to_py(py, c.val)?))?,
                },
                v => others.append((pos, rows.parser.val_to_py(py, v)?))?,
            }
        }
    }
    drop(texts);
    let d = PyDict::new(py);
    let (ids, off, positions) = grouped(sst);
    d.set_item("sst_ids", bytes_of(py, &ids, u32::to_ne_bytes))?;
    d.set_item("sst_off", bytes_of(py, &off, u64::to_ne_bytes))?;
    d.set_item("sst_pos", bytes_of(py, &positions, u64::to_ne_bytes))?;
    // distinct texts in first-seen order: ids are their indices
    let (ids, off, positions) = grouped(txt);
    let vals = PyList::empty(py);
    for id in &ids {
        vals.append(text_list[*id as usize].as_str())?;
    }
    d.set_item("txt_vals", vals)?;
    d.set_item("txt_off", bytes_of(py, &off, u64::to_ne_bytes))?;
    d.set_item("txt_pos", bytes_of(py, &positions, u64::to_ne_bytes))?;
    for (name, mut v) in [("int", ints), ("dint", dints)] {
        v.sort_unstable();
        d.set_item(
            format!("{name}_vals"),
            bytes_of(py, &v, |x| x.0.to_ne_bytes()),
        )?;
        d.set_item(
            format!("{name}_pos"),
            bytes_of(py, &v, |x| x.1.to_ne_bytes()),
        )?;
    }
    for (name, mut v) in [("float", floats), ("dfloat", dfloats)] {
        v.sort_unstable();
        d.set_item(
            format!("{name}_vals"),
            bytes_of(py, &v, |x| x.0 .0.to_ne_bytes()),
        )?;
        d.set_item(
            format!("{name}_pos"),
            bytes_of(py, &v, |x| x.1.to_ne_bytes()),
        )?;
    }
    d.set_item("others", others)?;
    d.set_item("watched", watched)?;
    Ok(d)
}

/// f64 without NaN, totally ordered
#[derive(Clone, Copy)]
struct OrdF64(f64);
impl PartialEq for OrdF64 {
    fn eq(&self, other: &Self) -> bool {
        self.cmp(other).is_eq()
    }
}
impl Eq for OrdF64 {}
impl PartialOrd for OrdF64 {
    fn partial_cmp(&self, other: &Self) -> Option<std::cmp::Ordering> {
        Some(self.cmp(other))
    }
}
impl Ord for OrdF64 {
    fn cmp(&self, other: &Self) -> std::cmp::Ordering {
        self.0.total_cmp(&other.0)
    }
}

pub fn register(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_class::<SearchScanner>()?;
    m.add_function(wrap_pyfunction!(search_index, m)?)?;
    Ok(())
}
