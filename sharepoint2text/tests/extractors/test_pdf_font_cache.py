"""Verify document-local reuse of PDF table fonts."""

from io import BytesIO
from unittest import TestCase
from unittest.mock import patch

from pypdf import PdfWriter
from pypdf.generic import ArrayObject, DictionaryObject, NameObject, NumberObject

from sharepoint2text.parsing.extractors.pdf.pdf_extractor import read_pdf
from sharepoint2text.parsing.extractors.pdf.tables import pdf_layout
from sharepoint2text.parsing.extractors.pdf.tables.table_extractor import (
    extract_page_tables,
)
from sharepoint2text.parsing.models import Table
from sharepoint2text.tests.extractors.test_pdf_table_detection import _cropped_page
from sharepoint2text.tests.extractors.test_table_improvements import _GRID, _TEXT

tc = TestCase()


def _font(glyph: str) -> DictionaryObject:
    """Map the H in Hat to the specified Type 1 glyph."""
    encoding = DictionaryObject(
        {
            NameObject("/Differences"): ArrayObject(
                [NumberObject(ord("H")), NameObject(glyph)]
            )
        }
    )
    return DictionaryObject(
        {
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
            NameObject("/Encoding"): encoding,
        }
    )


def _report(glyph: str) -> BytesIO:
    """Reuse a font under two names, then rebind the first name to another font."""
    writer = PdfWriter()
    shared = writer._add_object(_font(glyph))
    other = writer._add_object(_font("/B"))
    for alias, reference in (("/F1", shared), ("/F2", shared), ("/F1", other)):
        page = writer.add_page(
            _cropped_page(_GRID + _TEXT.replace(b"/F1", alias.encode()))
        )
        page["/Resources"][NameObject("/Font")] = DictionaryObject(
            {NameObject(alias): reference}
        )
    stream = BytesIO()
    writer.write(stream)
    return stream


def test_layout_builds_each_shared_font_once() -> None:
    """Resolve aliases by reference and keep same-name font subsets distinct."""
    stream = _report("/C")
    with patch.object(
        pdf_layout, "_layout_font", wraps=pdf_layout._layout_font
    ) as build:
        (document,) = read_pdf(stream)

    first, second, third = document.units
    cat = Table(rows=[["Item", "Code"], ["Cat", "001"]])
    tc.assertEqual([cat], first.tables)
    tc.assertEqual([cat], second.tables)
    tc.assertEqual([Table(rows=[["Item", "Code"], ["Bat", "001"]])], third.tables)
    tc.assertEqual(2, build.call_count)


def test_font_numbers_are_local_to_each_pdf() -> None:
    """Decode identical object numbers with the current document's glyph map."""
    (first,) = read_pdf(_report("/C"))
    (second,) = read_pdf(_report("/R"))

    tc.assertEqual(
        [Table(rows=[["Item", "Code"], ["Cat", "001"]])], first.units[0].tables
    )
    tc.assertEqual(
        [Table(rows=[["Item", "Code"], ["Rat", "001"]])], second.units[0].tables
    )


def test_direct_and_invalid_font_resources_stay_out_of_cache() -> None:
    """Decode inline font dictionaries locally and ignore malformed entries."""
    page = _cropped_page(_GRID + _TEXT)
    fonts = page["/Resources"]["/Font"]
    fonts[NameObject("/F1")] = _font("/C")
    fonts[NameObject("/Invalid")] = NumberObject(0)
    cache: pdf_layout.FontCache = {}

    tables = extract_page_tables(page, font_cache=cache)

    tc.assertEqual([Table(rows=[["Item", "Code"], ["Cat", "001"]])], tables)
    tc.assertEqual({}, cache)
