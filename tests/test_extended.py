"""
openrsxl.extended streaming features against the oracle (openpyxl's full
mode), on synthetic workbooks covering each feature and its edge cases.
"""

import collections.abc
import io
import itertools
import zipfile

import openpyxl
import pytest
from fixtures import DEFAULT_STYLES, MAIN, make_xlsx, sheet_xml
from openpyxl.utils import get_column_letter
from oracle.compare import norm
from oracle.extended import ACCESS_FLAGS as ACCESS_NAMES
from oracle.extended import ALL_FLAGS, compare_extended

import openrsxl
import openrsxl.extended as ext

FLAG_NAMES = list(ALL_FLAGS)


def add_files(data, files):
    """Add/replace parts of an xlsx package"""
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for item in src.infolist():
            if item.filename not in files:
                z.writestr(item, src.read(item.filename))
        for name, content in files.items():
            z.writestr(name, content)
    return out.getvalue()


def openpyxl_book(build):
    wb = openpyxl.Workbook()
    build(wb)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


# -- workbooks written by openpyxl ------------------------------------------


def _rich(wb):
    from openpyxl.comments import Comment
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Border, Font, PatternFill, Protection, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.formula import ArrayFormula
    from openpyxl.worksheet.table import Table

    thick = Side(style="thick", color="FF0000")
    thin = Side(style="thin")
    ws = wb.active
    ws.title = "Main"
    for r in range(1, 40):
        for c in range(1, 12):
            if (r * c) % 3:
                ws.cell(r, c, r * 100 + c)
    ws["A1"] = "title"
    ws["A1"].border = Border(top=thick, left=thick)
    ws["A1"].font = Font(bold=True)
    ws["C2"].border = Border(bottom=thin, right=thick)
    ws.merge_cells("A1:C2")  # start and end cell with borders
    ws["E1"].protection = Protection(locked=False)
    ws["E1"].border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.merge_cells("E1:Z30")  # large merge (representative styles)
    ws.merge_cells("A5:A9")  # single column
    ws.merge_cells("B12:H12")  # single row
    ws["B12"].fill = PatternFill("solid", fgColor="00FF00")
    ws["A20"] = "=SUM(A21:A25)"
    ws["B20"] = "=A20*2"
    ws["C20"] = ArrayFormula("C20:C22", "=A21:A23*2")
    ws["D20"] = '="text"'
    # hyperlinks: on values, empty cells, merged start / inside, outside data
    ws["A30"].hyperlink = "https://example.com/a"
    ws["B30"] = "has value"
    ws["B30"].hyperlink = "https://example.com/b"
    ws["A1"].hyperlink = "https://example.com/merged"
    ws["AC50"].hyperlink = "#Main!A1"
    ws["AD51"].hyperlink = "=not a formula?"
    # comments: normal, on empty cell, outside data
    ws["D3"].comment = Comment("hello", "me")
    ws["AE60"].comment = Comment("far away", "you", width=300, height=50)
    ws["A30"].comment = Comment("with link", "x")
    ws.freeze_panes = "B2"
    ws.print_title_rows = "1:2"
    ws.print_area = "A1:K39"
    ws.row_dimensions[3].height = 30
    ws.row_dimensions[4].hidden = True
    ws.column_dimensions["B"].width = 25
    ws.column_dimensions["D"].hidden = True
    ws.protection.sheet = True
    ws.auto_filter.ref = "A14:K39"
    dv = DataValidation(type="list", formula1='"a,b,c"')
    dv.add("K1:K10")
    ws.add_data_validation(dv)
    ws.conditional_formatting.add(
        "A14:K39", CellIsRule(operator="greaterThan", formula=["1000"], font=Font(color="FF0000"))
    )
    ws.sheet_properties.tabColor = "1072BA"

    ws2 = wb.create_sheet("Table")
    ws2.append(["a", "b", "c"])
    for i in range(10):
        ws2.append([i, i * 2, f"=A{i + 2}+B{i + 2}"])
    ws2.add_table(Table(displayName="T1", ref="A1:C11"))
    ws2["E5"].hyperlink = "https://example.com/t"
    ws2.merge_cells("E1:F2")
    ws2["E1"] = "merged"
    wb.create_sheet("Empty")


RICH = openpyxl_book(_rich)


@pytest.mark.parametrize("data_only", [False, True])
def test_rich_all_flags(data_only):
    assert compare_extended(RICH, data_only=data_only) == []


@pytest.mark.parametrize("flag", FLAG_NAMES)
def test_rich_single_flag(flag):
    assert compare_extended(RICH, flags={flag: True}) == []


def test_rich_flag_pairs():
    for a, b in itertools.combinations(
        ["read_formulas", "read_comments", "read_hyperlinks", "read_merged_cells", "create_empty_cells"], 2
    ):
        assert compare_extended(RICH, flags={a: True, b: True}) == [], (a, b)


# -- API -----------------------------------------------------------------------


def test_defaults_are_openpyxl():
    wb = ext.load_workbook(io.BytesIO(RICH), read_only=True)
    ws = wb["Main"]
    assert type(ws) is openrsxl.worksheet._read_only.ReadOnlyWorksheet
    c = ws["A20"]
    assert type(c) is openrsxl.cell.read_only.ReadOnlyCell
    assert not hasattr(c, "formula")
    assert not hasattr(ws, "merged_cells")


def test_disabled_features_raise_attribute_error():
    wb = ext.load_workbook(io.BytesIO(RICH), read_only=True, read_comments=True)
    c = wb["Main"]["A20"]
    assert c.comment is None
    with pytest.raises(AttributeError, match="formula"):
        _ = c.formula
    with pytest.raises(AttributeError, match="hyperlink"):
        _ = c.hyperlink
    assert c.value == "=SUM(A21:A25)"


def test_read_formulas_types():
    wb = ext.load_workbook(io.BytesIO(RICH), read_only=True, read_formulas=True)
    ws = wb["Main"]
    c = ws["A20"]
    assert c.formula == "=SUM(A21:A25)" and c.value == c.formula and c.data_type == "f"
    assert c.cached_value is None  # openpyxl saved no cached values
    assert type(ws["C20"].formula).__name__ == "ArrayFormula"
    v = ws["B4"]
    assert v.formula is None and v.cached_value == v.value == 402
    empty = ws["ZZ999"]
    assert empty.value is None and empty.formula is None and empty.cached_value is None
    wb2 = ext.load_workbook(io.BytesIO(RICH), read_only=True, data_only=True, read_formulas=True)
    c = wb2["Main"]["A20"]
    assert c.value is None and c.data_type == "n" and c.formula == "=SUM(A21:A25)"


def test_read_formulas_requires_read_only():
    with pytest.raises(ValueError, match="read_formulas=True requires read_only=True"):
        ext.load_workbook(io.BytesIO(RICH), read_formulas=True)


def test_full_mode_flags_are_noops_with_a_warning():
    import warnings

    with pytest.warns(UserWarning, match="read_comments, read_merged_cells, create_empty_cells need read_only=True"):
        wb = ext.load_workbook(io.BytesIO(RICH), read_comments=True, read_merged_cells=True, create_empty_cells=True)
    assert type(wb["Main"]).__name__ == "Worksheet"
    # flags turned off, or none: no warning
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        ext.load_workbook(io.BytesIO(RICH), read_comments=False, random_access=False)
        ext.load_workbook(io.BytesIO(RICH), skip_invalid_defined_names=True)


def test_signature_extends_openpyxl():
    import inspect

    base = inspect.signature(openpyxl.load_workbook).parameters
    sig = inspect.signature(ext.load_workbook).parameters
    assert list(sig)[: len(base)] == list(base)
    assert sig["read_all"].kind is inspect.Parameter.KEYWORD_ONLY
    assert sig["read_all"].default is False
    for name in FLAG_NAMES + list(ACCESS_NAMES):
        assert sig[name].kind is inspect.Parameter.KEYWORD_ONLY
        assert sig[name].default is None  # unset: follows read_all
    assert ext.open is ext.load_workbook


def _enabled(wb):
    from openrsxl.extended._load import _INTERNAL

    opt = getattr(wb["Main"], "_ext", None)
    return {f for f in FLAG_NAMES + list(ACCESS_NAMES) if getattr(opt, _INTERNAL.get(f, f), False)}


EVERY = set(FLAG_NAMES) | set(ACCESS_NAMES)


@pytest.mark.parametrize(
    "kw, expected",
    [
        ({}, set()),
        ({"read_all": True}, EVERY),
        ({"read_all": True, "read_comments": False}, EVERY - {"read_comments"}),
        (
            {"read_all": True, "create_empty_cells": False, "read_formulas": False},
            EVERY - {"create_empty_cells", "read_formulas"},
        ),
        ({"read_all": True, "random_access": False}, EVERY - {"random_access"}),
        ({"read_all": False, "read_tables": True}, {"read_tables"}),
        ({"read_comments": True, "read_hyperlinks": False}, {"read_comments"}),
        ({"exact_dimensions": True}, {"exact_dimensions"}),
        ({"read_all": True, **{f: False for f in EVERY}}, set()),
    ],
)
def test_read_all_and_explicit_flags(kw, expected):
    wb = ext.load_workbook(io.BytesIO(RICH), read_only=True, **kw)
    assert _enabled(wb) == expected
    if not expected:
        assert type(wb["Main"]) is openrsxl.worksheet._read_only.ReadOnlyWorksheet


def test_read_all_is_every_flag():
    assert compare_extended(RICH, flags={"read_all": True}) == []
    a = ext.load_workbook(io.BytesIO(RICH), read_only=True, read_all=True)
    b = ext.load_workbook(io.BytesIO(RICH), read_only=True, **ALL_FLAGS, **dict.fromkeys(ACCESS_NAMES, True))
    assert [[repr(c) for c in r] for r in a["Main"].iter_rows()] == [
        [repr(c) for c in r] for r in b["Main"].iter_rows()
    ]


def test_read_all_in_full_mode_is_a_noop():
    with pytest.warns(UserWarning, match="read_all need read_only=True"):
        wb = ext.load_workbook(io.BytesIO(RICH), read_all=True)
    assert type(wb["Main"]).__name__ == "Worksheet"
    with pytest.raises(ValueError):
        ext.load_workbook(io.BytesIO(RICH), read_all=True, read_formulas=True)


def test_create_empty_cells_not_before_a1():
    # rows / columns < 1 (iter_rows(min_row=-1)): full mode has no cell there,
    # read-only mode's EmptyCell stays
    ro = openpyxl.load_workbook(io.BytesIO(RICH), read_only=True)["Main"]
    ws = ext.load_workbook(io.BytesIO(RICH), read_only=True, create_empty_cells=True)["Main"]
    kw = dict(min_row=-1, max_row=2, max_col=3)
    names = [[type(c).__name__ for c in r] for r in ws.iter_rows(**kw)]
    assert names[:2] == [["EmptyCell"] * 3] * 2
    assert [[getattr(c, "coordinate", None) for c in r] for r in ws.iter_rows(**kw)][2:] == [
        ["A1", "B1", "C1"],
        ["A2", "B2", "C2"],
    ]
    assert len(list(ro.iter_rows(**kw))) == len(names)


def test_create_empty_cells():
    # full mode creates a Cell (coordinate, default style) when an empty
    # position is accessed; read-only mode yields the shared EmptyCell
    from oracle.compare import norm  # (ArrayFormula objects have no __eq__, as in openpyxl)

    plain = ext.load_workbook(io.BytesIO(RICH), read_only=True)["Main"]
    wb = ext.load_workbook(io.BytesIO(RICH), read_only=True, create_empty_cells=True)
    ws = wb["Main"]
    full = openrsxl.load_workbook(io.BytesIO(RICH))["Main"]
    n_styles = len(wb._cell_styles)
    empty = 0
    for prow, row in zip(plain.iter_rows(), ws.iter_rows()):
        assert len(prow) == len(row)  # read-only mode's row shape
        for p, c in zip(prow, row):
            if type(p).__name__ != "EmptyCell":
                assert c.coordinate == p.coordinate and norm(c.value) == norm(p.value)
                continue
            assert type(c).__name__ == "ReadOnlyCell" and c.parent is ws
            if (c.row, c.column) in full._cells:
                continue  # eg. a MergedCell: merges are off here (the oracle covers them)
            empty += 1
            f = full.cell(c.row, c.column)  # created on access
            assert (c.coordinate, c.value, c.data_type, c.is_date, c.has_style) == (
                f.coordinate,
                None,
                "n",
                False,
                False,
            )
            for attr in ("number_format", "font", "fill", "border", "alignment", "protection"):
                # (full mode's StyleProxy compares its target: left operand)
                assert getattr(f, attr) == getattr(c, attr), attr
            with pytest.raises(AttributeError):
                _ = c.formula  # disabled features do not exist
    assert empty > 100
    assert len(wb._cell_styles) == n_styles  # the style registry is untouched
    assert norm(list(ws.iter_rows(values_only=True))) == norm(list(plain.iter_rows(values_only=True)))
    # single cells, inside and beyond the rows of the file
    assert type(plain["A3"]).__name__ == "EmptyCell"
    assert ws["A3"].coordinate == "A3" and ws["A3"] is not ws["A3"]  # new objects, nothing kept
    far = ws.cell(1000, 100)
    assert (far.coordinate, far.value, far.row, far.column) == ("CV1000", None, 1000, 100)
    # rows keep read-only mode's shape: none after the last row of the file
    assert len(list(ws.iter_rows(max_row=500))) == len(list(plain.iter_rows(max_row=500))) == 60
    # with the cell features: their attributes exist, all None
    ws = ext.load_workbook(
        io.BytesIO(RICH),
        read_only=True,
        create_empty_cells=True,
        **dict.fromkeys(["read_formulas", "read_comments", "read_hyperlinks"], True),
    )["Main"]
    c = ws["A3"]
    assert (c.formula, c.cached_value, c.comment, c.hyperlink) == (None, None, None, None)


def test_values_only_with_merges():
    wb = ext.load_workbook(io.BytesIO(RICH), read_only=True, read_merged_cells=True)
    rows = list(wb["Main"].iter_rows(min_row=1, max_row=2, max_col=4, values_only=True))
    assert rows[0][:3] == ("title", None, None)


def test_reiteration_is_stable():
    wb = ext.load_workbook(io.BytesIO(RICH), read_only=True, **ALL_FLAGS)
    ws = wb["Main"]
    from oracle.compare import norm

    first = [[(type(c).__name__, norm(c.value), getattr(c, "_style_id", None)) for c in r] for r in ws.iter_rows()]
    second = [[(type(c).__name__, norm(c.value), getattr(c, "_style_id", None)) for c in r] for r in ws.iter_rows()]
    assert first == second
    n = len(wb._cell_styles)
    list(ws.iter_rows())
    assert len(wb._cell_styles) == n


# -- raw XML fixtures ----------------------------------------------------------

SHEET_RELS = (
    "xl/worksheets/_rels/sheet1.xml.rels",
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/x" TargetMode="External"/>'
    "</Relationships>",
)


def raw(sheet_data, before="", after="", rels=True):
    data = make_xlsx(raw_sheets=[sheet_xml(sheet_data, before=before, after=after)])
    if rels:
        data = add_files(data, dict([SHEET_RELS]))
    return data


CELLS = (
    '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" s="3"><v>1</v></c><c r="C1"><f>B1*2</f><v>2</v></c></row>'
    '<row r="2" ht="30" customHeight="1"><c r="A2"><f t="shared" ref="A2:A4" si="0">B1+1</f><v>2</v></c><c r="B2" s="6"><v>3.5</v></c></row>'
    '<row r="3"><c r="A3"><f t="shared" si="0"/><v>3</v></c></row>'
    '<row r="4" hidden="1"><c r="A4"><f t="shared" si="0"/><v>4</v></c><c r="D4" t="str"><f t="array" ref="D4:D5">B1:B2</f><v>x</v></c></row>'
    '<row r="6"><c r="A6"><f t="dataTable" ref="A6:B7" dt2D="0" dtr="1" r1="A1"/><v>9</v></c></row>'
)

RAW_CASES = {
    "plain": raw(CELLS),
    "dimension_small": raw(CELLS, before='<dimension ref="A1:B2"/>'),
    "no_dimension_links_outside": raw(
        CELLS,
        after='<hyperlinks><hyperlink ref="H20" r:id="rId1"/><hyperlink ref="A1" location="Sheet1!B2" display="x"/></hyperlinks>',
    ),
    "link_range": raw(
        CELLS,
        before='<dimension ref="A1:D6"/>',
        after='<mergeCells count="1"><mergeCell ref="B2:C3"/></mergeCells><hyperlinks><hyperlink ref="A1:C4" r:id="rId1" tooltip="tip"/></hyperlinks>',
    ),
    "link_merged_inside": raw(
        CELLS,
        before='<dimension ref="A1:D6"/>',
        after='<mergeCells count="1"><mergeCell ref="B2:C3"/></mergeCells><hyperlinks><hyperlink ref="C3" location="Sheet1!A1"/></hyperlinks>',
    ),
    "links_same_cell": raw(
        CELLS,
        after='<hyperlinks><hyperlink ref="E1" location="first"/><hyperlink ref="E1" r:id="rId1"/><hyperlink ref="E1:F1" location="range"/></hyperlinks>',
    ),
    "overlapping_merges": raw(
        CELLS,
        before='<dimension ref="A1:D6"/>',
        after='<mergeCells count="3"><mergeCell ref="A1:B3"/><mergeCell ref="B2:D4"/><mergeCell ref="C4:C6"/></mergeCells>',
    ),
    "merge_outside_data": raw(
        CELLS, before='<dimension ref="A1:D6"/>', after='<mergeCells count="1"><mergeCell ref="X10:Z40"/></mergeCells>'
    ),
    "merge_formula_cells": raw(CELLS, after='<mergeCells count="1"><mergeCell ref="A2:B4"/></mergeCells>'),
    "dims_and_props": raw(
        CELLS,
        before='<sheetPr><tabColor rgb="FF00FF00"/><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:D6"/>'
        '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>'
        '<sheetFormatPr defaultRowHeight="15" baseColWidth="10"/><cols><col min="1" max="3" width="20" customWidth="1" style="3"/></cols>',
        after='<sheetProtection sheet="1" objects="1"/><autoFilter ref="A1:B4"/>'
        '<dataValidations count="1"><dataValidation type="whole" sqref="A1:A4"><formula1>1</formula1><formula2>9</formula2></dataValidation></dataValidations>'
        '<printOptions gridLines="1"/><pageMargins left="0.5" right="0.5" top="1" bottom="1" header="0.3" footer="0.3"/>'
        '<pageSetup orientation="landscape"/><headerFooter><oddHeader>&amp;CTitle</oddHeader></headerFooter>'
        '<rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks>',
    ),
    "row_attrs": raw(
        '<row r="1" spans="1:3"><c r="A1"><v>1</v></c></row><row ht="20" customHeight="1"><c><v>2</v></c></row>'
        '<row r="5" s="3" customFormat="1" x14ac:dyDescent="0.25" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"><c r="A5"><v>5</v></c></row>'
    ),
    "cells_without_coordinates": raw(
        '<row><c><v>1</v></c><c s="3"><v>2</v></c></row><row><c/><c s="6"><v>3</v></c></row>',
        after='<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>',
    ),
    "empty_sheet_with_features": raw(
        "",
        after='<mergeCells count="1"><mergeCell ref="B2:C3"/></mergeCells><hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>',
    ),
    "comment_like_in_sheetdata": raw(
        '<!-- note --><row r="1"><c r="A1"><v>1</v></c></row>',
        after='<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>',
    ),
    "prefixed_main_ns": make_xlsx(
        raw_sheets=[
            f'<x:worksheet xmlns:x="{MAIN}"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row></x:sheetData><x:mergeCells><x:mergeCell ref="A1:B2"/></x:mergeCells></x:worksheet>'
        ]
    ),
    "attr_syntax": raw(
        '<row r = \' 2\'\n\tht="1&#50;" customHeight=\'1\' spans="1:2"><c r="A2" s = "3"><v>1</v></c><c\nr="B2"\ts="6"/></row>'
        '<row r="3.0" thickBot="1"><c r="C3" s="1"><v>2</v></c></row><row r="+4" x="a&amp;b&lt;&#x41;"/>',
        after='<mergeCells count="2"><mergeCell ref="A2:B3"/><mergeCell ref="C3:D4"/></mergeCells>',
    ),
    "odd_coordinates": raw(
        '<row r="1"><c r="a1" s="3"><v>1</v></c><c r="b1"><v>2</v></c></row>',
        after='<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>',
    ),
    "cdata_in_sheetdata": raw(
        '<row r="1"><c r="A1" t="inlineStr"><is><t><![CDATA[<c r="Z9" s="5">]]></t></is></c></row>',
        after='<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>',
    ),
    "fake_tags_in_text": raw(
        '<row r="1"><c r="A1" t="inlineStr"><is><t>&lt;c r="B1" s="5"&gt;</t></is></c><c r="B1" s="3"/></row>',
        after='<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>',
    ),
    "self_closing_sheetdata_tail": raw(
        "",
        after='<hyperlinks><hyperlink ref="B2" location="x"/></hyperlinks><dataValidations count="1"><dataValidation sqref="A1"/></dataValidations>',
    ),
    "errors_and_bools": raw(
        '<row r="1"><c r="A1" t="e"><f>1/0</f><v>#DIV/0!</v></c><c r="B1" t="b"><f>TRUE()</f><v>1</v></c><c r="C1" s="1"><f>TODAY()</f><v>45000</v></c><c r="D1" t="str"><f>"a"</f><v>a</v></c><c r="E1" t="inlineStr"><is><t>inline</t></is></c></row>'
    ),
}


@pytest.mark.parametrize("data_only", [False, True])
@pytest.mark.parametrize("case", sorted(RAW_CASES))
def test_raw_cases(case, data_only):
    assert compare_extended(RAW_CASES[case], data_only=data_only) == []


def test_comment_on_merged_cell_warns():
    def build(wb):
        from openpyxl.comments import Comment

        ws = wb.active
        ws["B2"].comment = Comment("lost", "me")
        ws["A1"] = 1

    data = openpyxl_book(build)
    # merge after writing: comment sits on a merged cell
    data = add_files(
        data,
        {
            "xl/worksheets/sheet1.xml": zipfile.ZipFile(io.BytesIO(data))
            .read("xl/worksheets/sheet1.xml")
            .replace(b"</sheetData>", b'</sheetData><mergeCells count="1"><mergeCell ref="A1:C3"/></mergeCells>')
        },
    )
    assert compare_extended(data) == []
    with pytest.warns(UserWarning, match="merged range but has a comment"):
        ext.load_workbook(io.BytesIO(data), read_only=True, read_comments=True, read_merged_cells=True)


# -- random workbooks ------------------------------------------------------------


def _random_book(seed):
    import random

    from openpyxl.comments import Comment
    from openpyxl.styles import Border, Protection, Side

    rnd = random.Random(seed)
    sides = [None, Side(style="thin"), Side(style="thick", color="FF0000")]

    def build(wb):
        ws = wb.active
        nrows, ncols = rnd.randint(1, 30), rnd.randint(1, 12)
        for _ in range(rnd.randint(0, 120)):
            r, c = rnd.randint(1, nrows), rnd.randint(1, ncols)
            kind = rnd.random()
            if kind < 0.4:
                ws.cell(r, c, rnd.randint(-5, 500))
            elif kind < 0.6:
                ws.cell(r, c, rnd.choice(["x", "", " y ", "=A1", "#REF!"]))
            elif kind < 0.8:
                ws.cell(r, c, f"=SUM(A1:B{rnd.randint(1, 9)})")
            else:
                ws.cell(r, c).border = Border(
                    left=rnd.choice(sides), right=rnd.choice(sides), top=rnd.choice(sides), bottom=rnd.choice(sides)
                )
                if rnd.random() < 0.3:
                    ws.cell(r, c).protection = Protection(locked=False)
        coords = lambda: (rnd.randint(1, nrows + 3), rnd.randint(1, ncols + 3))
        for _ in range(rnd.randint(0, 6)):
            r, c = coords()
            ws.cell(r, c).hyperlink = rnd.choice(["https://e.com/" + str(r), f"#Sheet!A{r}"])
        for _ in range(rnd.randint(0, 4)):
            r, c = coords()
            ws.cell(r, c).comment = Comment(f"c{r}", "a")
        merges = []
        for _ in range(rnd.randint(0, 6)):
            r, c = coords()
            merges.append(
                f"{ws.cell(r, c).coordinate}:{ws.cell(r + rnd.randint(0, 12), c + rnd.randint(0, 12)).coordinate}"
            )
        return merges

    holder = {}

    def b(wb):
        holder["merges"] = build(wb)

    data = openpyxl_book(b)
    # merges are inserted in the XML (openpyxl would drop the covered cells
    # when writing, real files keep values / styles / links under merges)
    sheet = zipfile.ZipFile(io.BytesIO(data)).read("xl/worksheets/sheet1.xml")
    if holder["merges"]:
        mc = "".join(f'<mergeCell ref="{m}"/>' for m in holder["merges"]).encode()
        sheet = sheet.replace(b"</sheetData>", b"</sheetData><mergeCells>" + mc + b"</mergeCells>", 1)
        if b"</sheetData>" not in sheet:
            sheet = sheet.replace(b"<sheetData/>", b"<sheetData/><mergeCells>" + mc + b"</mergeCells>", 1)
    return add_files(data, {"xl/worksheets/sheet1.xml": sheet})


@pytest.mark.parametrize("seed", range(60))
def test_random_books(seed):
    data = _random_book(seed)
    assert compare_extended(data, data_only=bool(seed % 2)) == []


def _sig(c):
    from oracle.compare import norm

    if c is None or not hasattr(c, "data_type"):
        return norm(c)
    return (
        type(c).__name__,
        norm(c.value),
        c.data_type,
        norm(getattr(c, "formula", None)),
        norm(getattr(c, "cached_value", None)),
        norm(getattr(c, "hyperlink", None)),
        repr(getattr(c, "comment", None)),
        tuple(c._style) if hasattr(c, "_style") else tuple(getattr(c, "style_array", ())),
    )


@pytest.mark.parametrize("seed", range(12))
def test_sub_rectangles(seed):
    import random

    rnd = random.Random(seed)
    data = RICH if seed == 0 else _random_book(seed + 1000)
    try:
        wb = ext.load_workbook(io.BytesIO(data), read_only=True, **ALL_FLAGS)
    except AttributeError:
        return  # overlapping merges: openpyxl fails as well (oracle tests)
    ws = wb.worksheets[0]
    full = [list(r) for r in ws.iter_rows()]
    full_v = [list(r) for r in ws.iter_rows(values_only=True)]
    if not full:
        return
    for _ in range(15):
        r0 = rnd.randint(1, len(full))
        r1 = rnd.randint(r0, len(full))
        c0 = rnd.randint(1, len(full[0]))
        c1 = rnd.randint(c0, len(full[0]))
        sub = list(ws.iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1))
        assert [[_sig(c) for c in r] for r in sub] == [[_sig(c) for c in r[c0 - 1 : c1]] for r in full[r0 - 1 : r1]]
        sub_v = list(ws.iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1, values_only=True))
        assert [[_sig(c) for c in r] for r in sub_v] == [[_sig(c) for c in r[c0 - 1 : c1]] for r in full_v[r0 - 1 : r1]]
        assert _sig(ws.cell(r0, c0)) == _sig(full[r0 - 1][c0 - 1])


@pytest.mark.parametrize("case", sorted(RAW_CASES) + ["rich"] + [f"random{i}" for i in range(20)])
def test_prescan_matches_python_scan(case):
    from oracle.compare import norm

    from openrsxl.extended import _streaming as S

    if case == "rich":
        data = RICH
    elif case.startswith("random"):
        data = _random_book(int(case[6:]) + 500)
    else:
        data = RAW_CASES[case]
    wb = ext.load_workbook(io.BytesIO(data), read_only=True)
    ws = wb.worksheets[0]
    corners = {(r, c) for r in range(1, 12) for c in range(1, 8)}
    native = S._scan(ws, want_rows=True, corners=corners)
    python = S._python_scan(ws, corners)
    for attr in ("row_dimensions", "column_dimensions", "_corner_styles"):
        assert getattr(native, attr) == getattr(python, attr), attr
    for attr in (
        "merged_cells",
        "hyperlinks",
        "formatting",
        "tables",
        "views",
        "sheet_properties",
        "print_options",
        "page_margins",
        "page_setup",
        "HeaderFooter",
        "auto_filter",
        "data_validations",
        "sheet_format",
        "row_breaks",
        "col_breaks",
        "scenarios",
        "protection",
        "legacy_drawing",
    ):
        assert norm(getattr(native, attr, None)) == norm(getattr(python, attr, None)), attr


def test_cell_errors_raised_while_iterating():
    # full mode fails in load_workbook; streaming (openpyxl read-only and
    # openrsxl.extended) fails while iterating, with the same error
    data = raw(
        '<row r="1"><c r="$A$1" s="3"><v>1</v></c></row>',
        after='<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>',
    )
    with pytest.raises(ValueError):
        openpyxl.load_workbook(io.BytesIO(data))

    def err(lib, **kw):
        wb = lib.load_workbook(io.BytesIO(data), read_only=True, **kw)
        try:
            list(wb.active.iter_rows())
        except Exception as e:
            return type(e).__name__, str(e)

    expected = err(openpyxl)
    assert expected is not None
    assert err(ext, **ALL_FLAGS) == expected


def test_merged_start_cell():
    import copy

    from openrsxl.worksheet.merge import MergedCellRange

    wb = ext.load_workbook(io.BytesIO(RICH), read_only=True, read_merged_cells=True)
    ws = wb["Main"]
    full = openpyxl.load_workbook(io.BytesIO(RICH))["Main"]
    rng = {r.coord: r for r in ws.merged_cells}["A1:C2"]
    assert isinstance(rng, MergedCellRange) and type(rng).__name__ == "MergedCellRange"
    c = rng.start_cell
    exp = {r.coord: r for r in full.merged_cells}["A1:C2"].start_cell
    assert c.coordinate == "A1" and c.value == exp.value == "title"
    # borders of the range: top/left of A1, bottom/right of C2
    assert c.border.top.style == exp.border.top.style == "thick"
    assert c.border.right.style == exp.border.right.style == "thick"
    assert c.border.bottom.style == exp.border.bottom.style == "thin"
    assert rng.start_cell is c  # cached
    assert next(ws.iter_rows(min_row=1, max_row=1, max_col=1))[0].border == c.border
    # created when the file has no top-left cell
    assert {r.coord: r for r in ws.merged_cells}["B12:H12"].start_cell.value is None
    assert str(copy.copy(rng)) == "A1:C2" and copy.copy(rng).start_cell.value == "title"


@pytest.mark.parametrize("flag", FLAG_NAMES)
def test_disabled_features_do_not_exist_on_any_cell(flag):
    # empty and merged cells have the attributes of the enabled features
    # only, as the other cells (MergedCell: openpyxl's own, which always has
    # hyperlink / comment, as in full mode)
    features = {"read_formulas": ("formula", "cached_value"), "read_hyperlinks": ("hyperlink",)}
    features["read_comments"] = ("comment",)
    ws = ext.load_workbook(io.BytesIO(RICH), read_only=True, **{"read_merged_cells": True, flag: True})["Main"]
    expected = {a for f, names in features.items() if f == flag for a in names}
    every = {"formula", "cached_value", "hyperlink", "comment"}
    for row in ws.iter_rows(max_row=80, max_col=35):
        for c in row:
            has = {a for a in every if hasattr(c, a)}
            if type(c).__name__ == "MergedCell":
                assert has == expected | {"hyperlink", "comment"}, (flag, c)
            else:
                assert has == expected, (flag, type(c).__name__, has)


def _many_merges(wb):
    # merged ranges of a few shapes, their corner cells cycling through a few
    # styles (repeated templates), large ranges of the same representative
    # shape but different sizes, and overlapping ranges
    from openpyxl.styles import Border, Protection, Side

    sides = [None, Side(style="thin"), Side(style="thick", color="FF0000")]
    ws = wb.active
    shapes = [(1, 2), (2, 1), (2, 3), (1, 1), (9, 9), (12, 9), (3, 30)]
    row = 1
    for k in range(60):
        h, w = shapes[k % len(shapes)]
        top, end = sides[k % 3], sides[(k // 3) % 3]
        start = ws.cell(row, 2, f"m{k}")
        if top is not None:
            start.border = Border(top=top, left=top)
        if k % 4 == 0:
            start.protection = Protection(locked=False)
        if end is not None:
            ws.cell(row + h - 1, 2 + w - 1).border = Border(bottom=end, right=end)
        ws.merge_cells(start_row=row, start_column=2, end_row=row + h - 1, end_column=2 + w - 1)
        row += h + (k % 2)
    ws.merge_cells("AH1:AJ3")
    ws.merge_cells("AI2:AK4")  # overlaps the previous one
    ws["AH1"].border = Border(top=sides[2])
    ws.cell(5, 34).hyperlink = "https://example.com/m"


MANY_MERGES = openpyxl_book(_many_merges)

_MERGE_STYLES = DEFAULT_STYLES.replace(
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>',
    '<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>'
    '<border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/><diagonal/></border>'
    '<border><left/><right style="thick"><color rgb="FFFF0000"/></right><top/>'
    '<bottom style="thick"><color rgb="FFFF0000"/></bottom><diagonal/></border></borders>',
).replace(
    '<cellXfs count="7">',
    '<cellXfs count="10">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1"/>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyProtection="1">'
    '<protection locked="0"/></xf>',
)


def _raw_merges():
    # the corner cells of merged ranges styled independently of each other,
    # as Excel writes them (openpyxl's merge_cells re-formats them on save):
    # styles 0, 7 (thin), 8 (thick right / bottom), 9 (thin, unlocked)
    shapes = [(1, 2), (2, 1), (2, 3), (1, 1), (9, 9), (12, 9), (3, 30), (4, 4)]
    starts, ends = [None, 7, 8, 9], ["absent", 0, 7, 8]
    cells, refs, row = {}, [], 1
    for k in range(64):
        h, w = shapes[k % len(shapes)]
        s, e = starts[k % 4], ends[(k // 4) % 4]
        attr = f' s="{s}"' if s is not None else ""
        cells.setdefault(row, {})[2] = f'<c r="B{row}"{attr} t="n"><v>{k}</v></c>'
        end_row, end_col = row + h - 1, 2 + w - 1
        if e != "absent" and (end_row, end_col) != (row, 2):
            ref = f"{get_column_letter(end_col)}{end_row}"
            cells.setdefault(end_row, {})[end_col] = f'<c r="{ref}" s="{e}"/>'
        refs.append(f"B{row}:{get_column_letter(end_col)}{end_row}")
        row = end_row + 1 + (k % 2)
    data = "".join(f'<row r="{r}">' + "".join(cs[c] for c in sorted(cs)) + "</row>" for r, cs in sorted(cells.items()))
    merges = f'<mergeCells count="{len(refs)}">' + "".join(f'<mergeCell ref="{r}"/>' for r in refs) + "</mergeCells>"
    return make_xlsx(raw_sheets=[sheet_xml(data, after=merges)], styles=_MERGE_STYLES)


RAW_MERGES = _raw_merges()


@pytest.mark.parametrize("data_only", [False, True])
@pytest.mark.parametrize("flags", [{"read_merged_cells": True}, None])
def test_merged_range_templates(flags, data_only):
    assert compare_extended(MANY_MERGES, data_only=data_only, flags=flags) == []
    assert compare_extended(RAW_MERGES, data_only=data_only, flags=flags) == []


def _rels(*targets):
    body = "".join(
        f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"'
        f' Target="{target}" TargetMode="External"/>'
        for rid, target in targets
    )
    return (
        SHEET_RELS[0],
        '<?xml version="1.0" encoding="UTF-8"?><Relationships'
        f' xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{body}</Relationships>',
    )


@pytest.mark.parametrize(
    "rels",
    [
        # the first relationship of an Id wins, as RelationshipList.get
        [("rId1", "https://example.com/first"), ("rId1", "https://example.com/second"), ("rId2", "https://x.org")],
        # a link to a missing relationship: the same KeyError at load time
        [("rId2", "https://x.org")],
    ],
)
def test_hyperlink_relationships(rels):
    links = '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B1" r:id="rId2"/></hyperlinks>'
    data = add_files(raw(CELLS, after=links, rels=False), dict([_rels(*rels)]))
    assert compare_extended(data, flags={"read_hyperlinks": True}) == []
    assert compare_extended(data) == []


# -- access options: exact_dimensions, random_access, reopen_after_close -------

ACCESS = dict(exact_dimensions=True, random_access=True)
ACCESS_FLAGS = {
    "all": dict(ALL_FLAGS, **ACCESS),
    "none": dict(ACCESS),
    "empty_cells": dict(ACCESS, create_empty_cells=True),
    "merged_links": dict(ACCESS, read_merged_cells=True, read_hyperlinks=True),
    # the <dimension>'s bounds: iter_rows stops at the last row as without store
    "random_only": dict(random_access=True),
    "random_merged": dict(random_access=True, read_merged_cells=True, create_empty_cells=True),
}
ACCESS_CASES = dict(
    RAW_CASES,
    rich=RICH,
    many_merges=MANY_MERGES,
    raw_merges=RAW_MERGES,
    loose_dimension=raw(
        CELLS + '<row r="9" ht="20" customHeight="1"/>',
        before='<dimension ref="A1:H30"/>',
        after='<mergeCells count="1"><mergeCell ref="F11:G12"/></mergeCells>',
    ),
)


@pytest.mark.parametrize("data_only", [False, True])
@pytest.mark.parametrize("flags", sorted(ACCESS_FLAGS))
@pytest.mark.parametrize("case", sorted(ACCESS_CASES))
def test_access_options(case, flags, data_only):
    """bounds, ws.cell(), ws[...], ws._cells against full mode (oracle)"""
    assert compare_extended(ACCESS_CASES[case], data_only=data_only, flags=ACCESS_FLAGS[flags]) == []


@pytest.mark.parametrize("seed", range(0, 60, 3))
def test_access_options_random_books(seed):
    data = _random_book(seed)
    for flags in ACCESS_FLAGS.values():
        assert compare_extended(data, data_only=bool(seed % 2), flags=flags) == []


# the bounds of the notes that motivated exact_dimensions: a <dimension>
# larger than the cells (styled cells count, empty rows do not)
LOOSE = raw(
    '<row r="1"><c r="A1"><v>1</v></c><c r="G1" s="3"/></row><row r="166"><c r="B166" t="s"><v>0</v></c></row>'
    '<row r="1000" ht="20" customHeight="1"/>',
    before='<dimension ref="A1:XFC1023"/>',
    rels=False,
)


def _bounds(ws):
    return (ws.min_row, ws.min_column, ws.max_row, ws.max_column)


def test_exact_dimensions_from_cells():
    full = openpyxl.load_workbook(io.BytesIO(LOOSE)).active
    plain = ext.load_workbook(io.BytesIO(LOOSE), read_only=True).active
    ws = ext.load_workbook(io.BytesIO(LOOSE), read_only=True, exact_dimensions=True).active
    assert (plain.max_row, plain.max_column) == (1023, 16383)
    assert _bounds(ws) == _bounds(full) == (1, 1, 166, 7)
    rows = list(ws.iter_rows(values_only=True))
    assert len(rows) == 166 and {len(r) for r in rows} == {7}
    assert rows[0] == (1, None, None, None, None, None, None) and rows[165][1] == "zero"
    assert ws.calculate_dimension() == "A1:G166"


def test_exact_dimensions_empty_sheet():
    data = raw("", before='<dimension ref="A1:P1001"/>', rels=False)
    full = openpyxl.load_workbook(io.BytesIO(data)).active
    ws = ext.load_workbook(io.BytesIO(data), read_only=True, exact_dimensions=True).active
    assert _bounds(ws) == _bounds(full) == (1, 1, 1, 1)
    assert list(ws.iter_rows()) == list(full.iter_rows()) == []
    assert list(ws.values) == []


@pytest.mark.parametrize("case", ["plain", "cells_without_coordinates", "attr_syntax", "odd_coordinates"])
def test_exact_dimensions_python_scan(case, monkeypatch):
    """the pure Python pre-scan computes the same bounds"""
    from openrsxl import _native

    data = RAW_CASES[case]
    native = ext.load_workbook(io.BytesIO(data), read_only=True, exact_dimensions=True).active
    monkeypatch.setattr(_native, "ENABLED", False)
    python = ext.load_workbook(io.BytesIO(data), read_only=True, exact_dimensions=True).active
    assert _bounds(native) == _bounds(python)


def _counting(ws, monkeypatch):
    calls = []
    real = ws._ext_base_rows

    def counted(*a, **kw):
        calls.append(a)
        return real(*a, **kw)

    monkeypatch.setattr(ws, "_ext_base_rows", counted)
    return calls


def test_random_access_reads_the_sheet_once(monkeypatch):
    ws = ext.load_workbook(io.BytesIO(RICH), read_only=True, random_access=True, read_merged_cells=True)["Main"]
    calls = _counting(ws, monkeypatch)
    first = ws.cell(2, 3)
    for r in range(1, 40):
        for c in range(1, 12):
            ws.cell(r, c)
    ws["A1:D20"], ws["B"], ws[5], ws["C7"]
    list(ws.iter_rows(min_row=3, max_row=9, values_only=True))
    assert len(calls) == 1
    assert ws.cell(2, 3) is first is ws["C2"]
    ext.release_cells(ws)
    assert ws.cell(2, 3) is not first and len(calls) == 2
    ext.release_cells(ws.parent)
    assert "_ra" not in ws.__dict__


def test_random_access_cells_view():
    full = openpyxl.load_workbook(io.BytesIO(RICH))["Main"]
    ws = ext.load_workbook(io.BytesIO(RICH), read_only=True, random_access=True, read_all=True)["Main"]
    view = ws._cells
    assert isinstance(view, collections.abc.Mapping) and not isinstance(view, dict)
    assert set(view) == set(full._cells) and len(view) == len(full._cells) and bool(view)
    assert view.get((1, 1)) is ws.cell(1, 1) and view[(1, 1)].value == full._cells[(1, 1)].value
    assert view.get((5000, 1)) is None and (5000, 1) not in view and "A1" not in view
    with pytest.raises(KeyError):
        view[(5000, 1)]
    with pytest.raises(TypeError):
        view.get([1, 1])
    assert max(r for r, _ in view) == full.max_row and max(c for _, c in view) == full.max_column
    assert [k for k, _ in view.items()] == sorted(view)  # row order
    with pytest.raises(TypeError):
        view[(1, 1)] = None


def test_access_options_off_is_read_only_mode():
    off = dict.fromkeys(ACCESS_NAMES, False)
    plain = ext.load_workbook(io.BytesIO(RICH), read_only=True, read_all=True, **off)["Main"]
    ref = openpyxl.load_workbook(io.BytesIO(RICH), read_only=True)["Main"]
    for name in ("_cells", "iter_cols", "columns"):
        assert not hasattr(plain, name) and not hasattr(ref, name)
    assert (plain.max_row, plain.max_column) == (ref.max_row, ref.max_column)


@pytest.mark.parametrize("source", ["bytes", "path"])
def test_reopen_after_close(source, tmp_path):
    path = tmp_path / "book.xlsx"
    path.write_bytes(RICH)

    def src():
        return io.BytesIO(RICH) if source == "bytes" else str(path)

    def values(rows):
        return [tuple(norm(v) for v in r) for r in rows]

    expected = values(ext.load_workbook(src(), read_only=True)["Main"].values)
    # without reopen_after_close: openpyxl's error
    for lib in (openpyxl, ext):
        wb = lib.load_workbook(src(), read_only=True)
        wb.close()
        with pytest.raises(ValueError, match="already closed"):
            list(wb["Main"].values)
    wb = ext.load_workbook(src(), read_only=True, reopen_after_close=True, random_access=True, read_merged_cells=True)
    ws = wb["Main"]
    rows = ws.iter_rows(values_only=True)
    first = next(rows)
    wb.close()
    assert values([first, *rows]) == expected  # a pass started before close() goes on
    assert values(ws.values) == expected  # a new pass reopens the file
    wb.close()
    assert norm(ws.cell(2, 2).value) == expected[1][1]  # (store built after a close)
    wb.close()
    assert values(ws.values) == expected and [str(r) for r in ws.merged_cells] != []
    wb.close()
    if source == "path":
        assert wb._archive.fp is None
        path.unlink()  # closed: the file can be removed on Windows too


def _cell_state(c):
    if type(c).__name__ == "EmptyCell":
        return "EmptyCell"
    sty = getattr(c, "style_array", None) or c._style
    return (type(c).__name__, c.coordinate, norm(c.value), tuple(sty))


def test_threads_share_a_streaming_workbook():
    """iter_rows, random access and merged start cells from several threads
    on one workbook: the results of a single thread"""
    import sys
    import threading

    def results(wb):
        ws = wb["Main"]
        out = [tuple(str(_cell_state(c)) for c in row) for row in ws.iter_rows()]
        out.append(tuple(str(_cell_state(ws.cell(r, c))) for r in range(1, 45) for c in range(1, 14)))
        out.append(tuple(str(_cell_state(r.start_cell)) for r in ws.merged_cells))
        return out

    kw = dict(read_only=True, read_all=True, random_access=True, exact_dimensions=True)
    single = ext.load_workbook(io.BytesIO(RICH), **kw)
    expected = results(single)
    old = sys.getswitchinterval()
    sys.setswitchinterval(1e-6)
    try:
        for _ in range(3):
            wb = ext.load_workbook(io.BytesIO(RICH), **kw)
            got, errors = [], []

            def run():
                try:
                    got.append(results(wb))
                except Exception as e:  # pragma: no cover - reported below
                    errors.append(e)

            threads = [threading.Thread(target=run) for _ in range(4)]
            for t in threads:
                t.start()
            for t in threads:
                t.join()
            assert errors == [] and len(got) == 4
            assert all(g == expected for g in got)
            # merged styles registered once
            assert len(wb._cell_styles) == len(single._cell_styles)
    finally:
        sys.setswitchinterval(old)


EXT_WARNING = raw(
    CELLS,
    after='<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}">'
    '<x14:dataValidations xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" count="0"/>'
    "</ext></extLst>",
    rels=False,
)


@pytest.mark.parametrize(
    "flags", [dict(read_row_column_dimensions=True), dict(random_access=True), dict(create_empty_cells=True)]
)
def test_sheet_warnings_once_per_sheet(flags):
    import warnings

    def messages(load, passes):
        with warnings.catch_warnings(record=True) as w:
            warnings.simplefilter("always")
            ws = load().active
            for _ in range(passes):
                list(ws.iter_rows())
        return [str(x.message) for x in w if "extension is not supported" in str(x.message)]

    full = messages(lambda: openpyxl.load_workbook(io.BytesIO(EXT_WARNING)), 0)
    plain = messages(lambda: openpyxl.load_workbook(io.BytesIO(EXT_WARNING), read_only=True), 3)
    got = messages(lambda: ext.load_workbook(io.BytesIO(EXT_WARNING), read_only=True, **flags), 3)
    assert len(full) == 1 and len(plain) == 3  # (read-only mode: every pass)
    assert got == full


def _titles_book(titles):
    return add_files(
        make_xlsx(sheets=[CELLS]),
        {
            "xl/workbook.xml": f'<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="{MAIN}" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'
            f'<definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">{titles}</definedName>'
            '<definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$B$2</definedName>'
            '<definedName name="other" localSheetId="0">Sheet1!$A$1</definedName></definedNames></workbook>'
        },
    )


INVALID_TITLES = _titles_book("#N/A")


@pytest.mark.parametrize("read_only", [False, True])
def test_skip_invalid_defined_names(read_only):
    import warnings

    with pytest.raises(Exception) as exp:
        openpyxl.load_workbook(io.BytesIO(INVALID_TITLES), read_only=read_only)
    with pytest.raises(type(exp.value)):
        ext.load_workbook(io.BytesIO(INVALID_TITLES), read_only=read_only)
    with warnings.catch_warnings(record=True) as w:
        warnings.simplefilter("always")
        wb = ext.load_workbook(io.BytesIO(INVALID_TITLES), read_only=read_only, skip_invalid_defined_names=True)
    assert [str(x.message) for x in w] == ["Print titles cannot be set to Defined name: #N/A."]
    ws = wb.active
    # what openpyxl reads without the invalid definition
    valid = _titles_book("Sheet1!$1:$1")
    ref = openpyxl.load_workbook(io.BytesIO(valid), read_only=read_only).active
    assert getattr(ws, "_print_rows", None) is None and getattr(ws, "_print_cols", None) is None
    assert ref._print_rows is not None
    assert str(ws._print_area) == str(ref._print_area) and list(ws.defined_names) == list(ref.defined_names)
    assert next(ws.iter_rows(values_only=True))[:2] == ("zero", 1)


def test_random_access_iter_rows_every_row_of_the_bounds():
    """random_access: iter_rows gives every row of its bounds, as full mode,
    also after the last row of the file (read-only mode stops there)"""
    data = raw('<row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="B3"><v>3</v></c></row>', rels=False)
    full = openpyxl.load_workbook(io.BytesIO(data)).active
    exp = [tuple(c.value for c in r) for r in full.iter_rows(min_row=1, max_row=6, min_col=1, max_col=2)]
    plain = ext.load_workbook(io.BytesIO(data), read_only=True, create_empty_cells=True).active
    assert len(list(plain.iter_rows(min_row=1, max_row=6, min_col=1, max_col=2))) == 3  # read-only mode
    for store in (False, True):
        ws = ext.load_workbook(io.BytesIO(data), read_only=True, random_access=True, create_empty_cells=True).active
        if store:
            ws.cell(1, 1)
        rows = list(ws.iter_rows(min_row=1, max_row=6, min_col=1, max_col=2))
        assert [tuple(c.value for c in r) for r in rows] == exp and len(rows) == 6
        assert [c.coordinate for c in rows[5]] == ["A6", "B6"]
        assert list(ws.iter_rows(min_row=5, max_row=6, max_col=2, values_only=True)) == [(None, None)] * 2
        assert len(ws["A1:B6"]) == 6


# -- names of openrsxl 0.4 -----------------------------------------------------


@pytest.mark.parametrize(
    "old, new",
    [
        ("formula_and_value", "read_formulas"),
        ("read_dimensions", "read_row_column_dimensions"),
        ("reopen", "reopen_after_close"),
    ],
)
def test_old_flag_names_still_work(old, new):
    with pytest.warns(DeprecationWarning, match=f"'{old}' is deprecated, use '{new}'"):
        wb = ext.load_workbook(io.BytesIO(RICH), read_only=True, **{old: True})
    assert _enabled(wb) == {new}
    with pytest.warns(DeprecationWarning):
        wb = ext.load_workbook(io.BytesIO(RICH), read_only=True, read_all=True, **{old: False})
    assert _enabled(wb) == EVERY - {new}
    with pytest.raises(TypeError, match="got both"):
        ext.load_workbook(io.BytesIO(RICH), read_only=True, **{old: True, new: True})


def test_unknown_flag_is_a_type_error():
    with pytest.raises(TypeError, match="unexpected keyword argument 'read_comment'"):
        ext.load_workbook(io.BytesIO(RICH), read_only=True, read_comment=True)


def test_old_names_in_full_mode():
    with pytest.raises(ValueError, match="read_formulas=True requires read_only=True"):
        with pytest.warns(DeprecationWarning):
            ext.load_workbook(io.BytesIO(RICH), formula_and_value=True)
