"""Verify page-scoped PDF parsing and direct text extraction."""

from io import BytesIO
from unittest import TestCase
from unittest.mock import ANY, patch

from pypdf import PageObject, PdfWriter
from pypdf.generic import (
    ArrayObject,
    ContentStream,
    DecodedStreamObject,
    NameObject,
    NullObject,
)

from sharepoint2text.parsing.extractors.pdf.pdf_extractor import read_pdf
from sharepoint2text.parsing.models import ContentUnit, Table
from sharepoint2text.tests.extractors.test_pdf_table_detection import _cropped_page

tc = TestCase()


def _table_pdf() -> BytesIO:
    """Put the grid and text in separate streams and append a blank page."""
    page = _cropped_page(
        b"10 120 m 160 120 l 10 104 m 160 104 l 10 88 m 160 88 l "
        b"10 88 m 10 120 l 80 88 m 80 120 l 160 88 m 160 120 l S"
    )
    text = DecodedStreamObject()
    text.set_data(
        b"BT /F1 10 Tf 20 108 Td (Item) Tj 70 0 Td (Code) Tj "
        b"-70 -16 Td (Hat) Tj 70 0 Td (001) Tj ET"
    )
    writer = PdfWriter()
    page = writer.add_page(page)
    page[NameObject("/Contents")] = ArrayObject(
        [page.raw_get("/Contents"), writer._add_object(text)]
    )
    writer.add_blank_page(width=200, height=200)
    stream = BytesIO()
    writer.write(stream)
    return stream


def test_text_and_table_share_one_parse() -> None:
    """Parse a multi-stream page once while preserving text and table boundaries."""
    stream = _table_pdf()
    with patch.object(
        ContentStream,
        "_parse_content_stream",
        autospec=True,
        side_effect=ContentStream._parse_content_stream,
    ) as parse:
        (document,) = read_pdf(stream)

    first, blank = document.units
    tc.assertEqual("Item Code\nHat 001", first.text)
    tc.assertEqual([Table(rows=[["Item", "Code"], ["Hat", "001"]])], first.tables)
    tc.assertEqual(ContentUnit(number=2, kind="page"), blank)
    parse.assert_called_once()


def test_null_contents_keep_an_empty_page() -> None:
    """Treat an explicit null content stream like a missing stream."""
    writer = PdfWriter()
    page = writer.add_page(_cropped_page(b""))
    page[NameObject("/Contents")] = NullObject()
    stream = BytesIO()
    writer.write(stream)

    (document,) = read_pdf(stream)

    tc.assertEqual([ContentUnit(number=1, kind="page")], document.units)


def test_page_text_uses_no_spatial_visitor() -> None:
    """Extract raw page text once without collecting unused visitor positions."""
    writer = PdfWriter()
    writer.add_page(_cropped_page(b"BT /F1 10 Tf 20 108 Td (Hello) Tj ET"))
    stream = BytesIO()
    writer.write(stream)

    with patch.object(
        PageObject, "extract_text", autospec=True, side_effect=PageObject.extract_text
    ) as extract:
        (document,) = read_pdf(stream)

    tc.assertEqual([ContentUnit(number=1, kind="page", text="Hello")], document.units)
    extract.assert_called_once_with(ANY)
