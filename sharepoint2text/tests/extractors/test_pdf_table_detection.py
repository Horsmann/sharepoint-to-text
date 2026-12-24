"""Check PDF table detection at cell and column boundaries."""

from unittest import TestCase

from pypdf import PageObject, PdfWriter
from pypdf.generic import (
    DecodedStreamObject,
    DictionaryObject,
    NameObject,
    RectangleObject,
)

from sharepoint2text.parsing.extractors.pdf.tables.pdf_layout import Fragment, Rule
from sharepoint2text.parsing.extractors.pdf.tables.table_extractor import (
    _cell_text,
    _extra_cuts,
    _visible_layout,
    extract_page_tables,
)

tc = TestCase()


def test_extra_cuts_partition_a_single_pass_of_fragments() -> None:
    """Assign shared edges to the next band and exclude outer boundaries."""
    parts = [
        Fragment(x, y, 5, 10, "1", 0)
        for y in (10, 30, 50)
        for x in (-20, 0, 25, 50, 75, 100)
    ]
    parts.extend(Fragment(15, y, 5, 10, "A", 1) for y in (10, 30, 50))
    parts.extend(Fragment(10, y, 30, 10, "Title", 0) for y in (0, 60))
    tc.assertEqual([7, 57], _extra_cuts(iter(parts), [0, 50, 100], 0, 60))


def test_cell_text_normalizes_isolated_fragments() -> None:
    """Preserve Unicode composition and cleanup in every reading direction."""
    tc.assertEqual("", _cell_text([]))
    for direction in (-1, 0, 1):
        with tc.subTest(direction=direction):
            part = Fragment(0, 10, 5, 10, "  e\u0301\xadX  ", direction)
            tc.assertEqual("éX", _cell_text([part]))


def _cropped_page(operations: bytes) -> PageObject:
    """Build a cropped PDF page with a Helvetica text resource."""
    page = PdfWriter().add_blank_page(width=200, height=200)
    page.cropbox = RectangleObject([11, 20, 160, 180])
    font = DictionaryObject(
        {
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        }
    )
    page[NameObject("/Resources")] = DictionaryObject(
        {NameObject("/Font"): DictionaryObject({NameObject("/F1"): font})}
    )
    content = DecodedStreamObject()
    content.set_data(operations)
    page[NameObject("/Contents")] = content
    return page


def test_cropped_table_preserves_visible_rows() -> None:
    """Recover both rows when the crop removes the left border by one point."""
    page = _cropped_page(
        b"10 172 m 160 172 l 10 156 m 160 156 l 10 140 m 160 140 l "
        b"10 140 m 10 172 l 80 140 m 80 172 l 160 140 m 160 172 l S "
        b"BT /F1 10 Tf 20 160 Td (Item) Tj 70 0 Td (Code) Tj "
        b"-70 -16 Td (Hat) Tj 70 0 Td (001) Tj ET"
    )
    tables = extract_page_tables(page)
    tc.assertEqual(1, len(tables))
    tc.assertEqual([["Item", "Code"], ["Hat", "001"]], tables[0].rows)


def test_crop_intersects_rule_segments() -> None:
    """Keep positive lengths on crop edges and exclude point contacts and outside lines."""
    page = _cropped_page(
        b"BT /F1 10 Tf 30 60 Td (Text) Tj ET "
        b"0 20 m 190 20 l 50 180 m 190 180 l 0 90 m 11 90 l 20 19 m 40 19 l "
        b"11 190 m 11 0 l 160 0 m 160 50 l 60 180 m 60 200 l 161 30 m 161 90 l S"
    )
    _, horizontal, vertical = _visible_layout(page)
    tc.assertEqual([Rule(20, 11, 160), Rule(180, 50, 160)], horizontal)
    tc.assertEqual([Rule(11, 20, 180), Rule(160, 20, 50)], vertical)


def test_crop_intersects_oriented_fragments() -> None:
    """Clip word boxes in reading direction and preserve partially visible text."""
    page = _cropped_page(
        b"BT /F1 10 Tf 1 0 0 1 157 175 Tm (ABC) Tj "
        b"0 1 -1 0 165 177 Tm (DEF) Tj 0 -1 1 0 6 23 Tm (GHI) Tj "
        b"1 0 0 1 160 90 Tm (Outside) Tj 1 0 0 1 30 10 Tm (Below) Tj ET"
    )
    parts, _, _ = _visible_layout(page)
    tc.assertEqual(
        [
            Fragment(157, 175, 3, 5, "ABC", 0),
            Fragment(160, 177, 3, 5, "DEF", 1),
            Fragment(11, 23, 3, 5, "GHI", -1),
        ],
        parts,
    )
