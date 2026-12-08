"""openrsxl.extended.load_workbook: openpyxl's load_workbook + opt-in features"""

import types
from warnings import warn

from openrsxl.packaging.relationship import RelationshipList, get_dependents, get_rels_path
from openrsxl.reader.excel import KEEP_VBA, ExcelReader
from openrsxl.worksheet.print_settings import PrintArea, PrintTitles

from ._streaming import FLAGS, ReadOnlyWorksheet, _Options

#: names of openrsxl 0.4 -> their names now (DeprecationWarning)
_RENAMED = {
    "formula_and_value": "read_formulas",
    "read_dimensions": "read_row_column_dimensions",
    "reopen": "reopen_after_close",
}
#: public flag -> _Options attribute, where they differ
_INTERNAL = {new: old for old, new in _RENAMED.items()}


class _ExtendedReader(ExcelReader):

    def __init__(self, *args, options=None, only=None, skip_invalid_defined_names=False, **kw):
        super().__init__(*args, **kw)
        self._ext = options or _Options()
        # names of the sheets that get the features (None: all); the others
        # are plain read-only worksheets, their XML is not scanned at load
        self._only = only
        self._skip_names = skip_invalid_defined_names

    def read_workbook(self):
        super().read_workbook()
        if self._skip_names:
            self.parser.assign_names = types.MethodType(_assign_names, self.parser)

    def read_worksheets(self):
        if not self.read_only:
            return super().read_worksheets()
        for sheet, rel in self.parser.find_sheets():
            if rel.target not in self.valid_files:
                continue
            if "chartsheet" in rel.Type:
                self.read_chartsheet(sheet, rel)
                continue
            rels_path = get_rels_path(rel.target)
            rels = RelationshipList()
            if rels_path in self.valid_files:
                rels = get_dependents(self.archive, rels_path)
            options = self._ext if self._only is None or sheet.name in self._only else _Options()
            ws = ReadOnlyWorksheet(self.wb, sheet.name, rel.target, self.shared_strings, options)
            ws.sheet_state = sheet.state
            self.wb._sheets.append(ws)
            ws._ext_bind(self.archive, rels)


def load_workbook(
    filename,
    read_only=False,
    keep_vba=KEEP_VBA,
    data_only=False,
    keep_links=True,
    rich_text=False,
    *,
    read_all=False,
    read_formulas=None,
    read_comments=None,
    read_hyperlinks=None,
    read_merged_cells=None,
    read_row_column_dimensions=None,
    read_sheet_properties=None,
    read_data_validations=None,
    read_conditional_formatting=None,
    read_tables=None,
    create_empty_cells=None,
    exact_dimensions=None,
    random_access=None,
    reopen_after_close=None,
    search_index=None,
    skip_invalid_defined_names=False,
    formula_and_value=None,
    read_dimensions=None,
    reopen=None,
):
    """Open the given filename and return the workbook

    Same as ``openpyxl.load_workbook``, plus opt-in features for read-only
    (streaming) workbooks, ``read_only=True``. Each one adds what openpyxl's
    full mode offers, with the same names and types. ``read_only=True,
    read_all=True`` is full mode's workbook, streamed; any flag can be
    turned off on its own (``read_all=True, read_comments=False``).

    How ``data_only`` and ``read_formulas`` combine::

        data_only    read_formulas  cell.value     cell.formula  cell.cached_value
        False        off            formula        -             -
        True         off            saved result   -             -
        False        True           formula        formula       saved result
        True         True           saved result   formula       saved result

    (formula: as openpyxl returns it - ``"=SUM(A1:A3)"``, an
    ``ArrayFormula`` or a ``DataTableFormula`` - None in ``cell.formula``
    for a cell without one; saved result: the value Excel stored, as
    openpyxl's ``data_only=True``; "-": the attribute does not exist.)

    :param read_all: every flag below (except ``skip_invalid_defined_names``);
        a flag given explicitly wins
    :param read_formulas: ``cell.formula`` and ``cell.cached_value``, see
        above - formulas and their saved results in one pass
    :param read_comments: ``cell.comment``
    :param read_hyperlinks: ``cell.hyperlink``
    :param read_merged_cells: ``ws.merged_cells``; cells covered by a merged
        range are ``MergedCell`` objects
    :param read_row_column_dimensions: ``ws.row_dimensions`` /
        ``ws.column_dimensions`` (heights, widths, hidden, outline levels)
    :param read_sheet_properties: ``ws.sheet_properties``, ``views``,
        ``freeze_panes``, ``sheet_format``, ``print_options``,
        ``page_margins``, ``page_setup``, ``HeaderFooter``, ``auto_filter``,
        ``protection``, ``row_breaks``, ``col_breaks``, ``scenarios``,
        print titles / area
    :param read_data_validations: ``ws.data_validations``
    :param read_conditional_formatting: ``ws.conditional_formatting``
    :param read_tables: ``ws.tables``
    :param create_empty_cells: every empty position of a row is a cell like
        the one full mode creates when it is accessed - ``coordinate``,
        ``row``, ``column``, value None, default style, None for the enabled
        features - instead of read-only mode's shared, coordinate-less
        ``EmptyCell``; created on the fly, nothing is kept
    :param exact_dimensions: ``min_row``, ``max_row``, ``min_column``,
        ``max_column``, ``ws.dimensions`` - and so the rows and columns of
        ``iter_rows()`` - from the cells present (every cell of the file,
        also one with a style only, and the cells the enabled features
        create), as full mode, instead of the sheet's ``<dimension>``
        element; computed by a scan of the sheet at load time
    :param random_access: ``ws.cell()`` and ``ws[...]`` (cells, ranges,
        columns, rows) without reading the sheet again on every call: the
        first one builds a store of the sheet's cells (one streaming pass),
        later calls - and ``iter_rows`` - are served from it; the same cell
        objects as ``iter_rows``. Ranges, rows, columns and ``iter_rows``
        hold every position of their bounds, as full mode (also after the
        last row of the file, where read-only mode stops). ``ws._cells`` is a read-only mapping
        {(row, column): cell} of the cells full mode keeps.
        ``openrsxl.extended.release_cells(ws)`` frees the store; nothing is
        built until the first random access
    :param reopen_after_close: a workbook closed with ``close()`` reopens
        its file (the path, or the file object it was loaded from) when it
        is used again, as full mode stays usable after ``close()``; the
        shared strings are kept
    :param search_index: ``openrsxl.extended.find`` / ``find_header`` use
        a search index per sheet: the first search of a sheet builds it
        (one pass), later searches are lookups; kept until
        ``release_search_index``. Without it every search reads the sheet
        (``find(..., index=True / False)`` decides per call)

    :param skip_invalid_defined_names: (any mode; not part of ``read_all``)
        a print titles defined name that openpyxl cannot parse (eg.
        ``#N/A``) is skipped with a warning instead of failing the load

    A flag left unset (None) follows ``read_all``; True / False enable /
    disable it whatever ``read_all`` is. The flags need ``read_only=True``:
    full mode already reads everything, so without it they have no effect
    and a flag set to True gives a warning - except ``read_formulas=True``,
    which full mode cannot do (ValueError). Without any flag the result is
    exactly openpyxl's.

    The names of openrsxl 0.4 still work, with a DeprecationWarning:
    ``formula_and_value`` (``read_formulas``), ``read_dimensions``
    (``read_row_column_dimensions``), ``reopen`` (``reopen_after_close``).

    Example::

        wb = load_workbook("book.xlsx", read_only=True, read_formulas=True,
                           read_comments=True, read_merged_cells=True)
        for row in wb.active.iter_rows():
            for cell in row:
                cell.value, cell.formula, cell.cached_value, cell.comment

        # full mode's workbook, streamed: every feature
        wb = load_workbook("book.xlsx", read_only=True, read_all=True)

        # every feature except cells at empty positions
        wb = load_workbook("book.xlsx", read_only=True, read_all=True,
                           create_empty_cells=False)

    Rows are streamed as in read-only mode (memory does not grow with the
    number of cells) and every value is what openpyxl's full mode returns
    for the same file. ``cell.value`` follows ``data_only`` as in openpyxl;
    the attribute of a disabled feature does not exist (AttributeError);
    ``iter_rows(values_only=True)`` yields values only (merged cells are
    None, link targets fill empty linked cells, as in full mode).

    Warnings of a sheet's data (eg. unsupported extensions) are reported by
    its first complete pass only, as full mode reports them once per load.

    Limitations (docs/COMPATIBILITY.md): rows / columns and cell positions
    are those of read-only mode (the sheet's ``<dimension>``, unless
    ``exact_dimensions``); iterating or accessing a position does not
    create a cell or extend the sheet as full mode does; errors in
    cell data that make full mode fail at load time are raised while
    iterating; images, charts, drawings and pivot tables are not streamed.
    """
    given = dict(
        read_formulas=read_formulas,
        read_comments=read_comments,
        read_hyperlinks=read_hyperlinks,
        read_merged_cells=read_merged_cells,
        read_row_column_dimensions=read_row_column_dimensions,
        read_sheet_properties=read_sheet_properties,
        read_data_validations=read_data_validations,
        read_conditional_formatting=read_conditional_formatting,
        read_tables=read_tables,
        create_empty_cells=create_empty_cells,
        exact_dimensions=exact_dimensions,
        random_access=random_access,
        reopen_after_close=reopen_after_close,
        search_index=search_index,
    )
    deprecated = dict(formula_and_value=formula_and_value, read_dimensions=read_dimensions, reopen=reopen)
    for old, value in deprecated.items():
        if value is None:
            continue
        new = _RENAMED[old]
        if given[new] is not None:
            raise TypeError(f"load_workbook() got both {old!r} and {new!r} (the new name of {old!r})")
        warn(f"{old!r} is deprecated, use {new!r}", DeprecationWarning, stacklevel=2)
        given[new] = value
    if given["read_formulas"] and not read_only:
        raise ValueError("read_formulas=True requires read_only=True")
    if not read_only:
        on = (["read_all"] if read_all else []) + [k for k, v in given.items() if v]
        if on:
            warn(
                f"{', '.join(on)} need read_only=True: without it the workbook is openpyxl's full mode, "
                "which already has these features",
                stacklevel=2,
            )
    options = _Options(**{_INTERNAL.get(k, k): bool(read_all) if v is None else v for k, v in given.items()})
    streaming = read_only and options.any()
    if not streaming and not skip_invalid_defined_names:
        # exactly openpyxl
        reader = ExcelReader(filename, read_only, keep_vba, data_only, keep_links, rich_text)
    else:
        reader = _ExtendedReader(
            filename,
            read_only,
            keep_vba,
            data_only,
            keep_links,
            rich_text,
            options=options if streaming else None,
            skip_invalid_defined_names=skip_invalid_defined_names,
        )
    reader.read()
    if streaming and options.reopen:
        reader.wb._ext_source = filename
    return reader.wb


def _assign_names(self):
    """WorkbookParser.assign_names; a print titles definition openpyxl
    cannot parse (ValueError, eg. #N/A) is skipped with a warning"""
    for idx, names in self.defined_names.by_sheet().items():
        if idx == "global":
            self.wb.defined_names = names
            continue

        try:
            sheet = self.wb._sheets[idx]
        except IndexError:
            warn(f"Defined names for sheet index {idx} cannot be located")
            continue

        for name, defn in names.items():
            reserved = defn.is_reserved
            if reserved is None:
                sheet.defined_names[name] = defn

            elif reserved == "Print_Titles":
                try:
                    titles = PrintTitles.from_string(defn.value)
                except ValueError:
                    warn(f"Print titles cannot be set to Defined name: {defn.value}.")
                    continue
                sheet._print_rows = titles.rows
                sheet._print_cols = titles.cols
            elif reserved == "Print_Area":
                try:
                    sheet._print_area = PrintArea.from_string(defn.value)
                except TypeError:
                    warn(f"Print area cannot be set to Defined name: {defn.value}.")
                    continue


open = load_workbook


def _load_for(filename, sheets, keep_links=True, **flags):
    """Read-only workbook with the features `flags` bound only on the sheets
    named in `sheets` (None: all) - for openrsxl.extended.llm, which reads
    the metadata of the sheets it compresses only"""
    options = _Options(**flags)
    only = None if sheets is None else set([sheets] if isinstance(sheets, str) else sheets)
    if not any(getattr(options, k) for k in FLAGS):
        # exactly openpyxl, as load_workbook
        reader = ExcelReader(filename, True, KEEP_VBA, False, keep_links, False)
    else:
        reader = _ExtendedReader(filename, True, KEEP_VBA, False, keep_links, False, options=options, only=only)
    reader.read()
    return reader.wb
