"""Exercise Numbers routing and extraction using synthetic IWA records."""

import io
import struct
from unittest import TestCase
from zipfile import ZipFile

import sharepoint2text as sp
from sharepoint2text import ExtractedDocument
from sharepoint2text.parsing.extractors.osx.numbers_extractor import read_numbers
from sharepoint2text.tests.extractors.utils import (
    read_file_to_file_like,
)

tc = TestCase()


def _varint(value: int) -> bytes:
    """Encode a nonnegative protobuf integer."""
    if value < 128:
        return bytes([value])
    return bytes([128 | (value & 127)]) + _varint(value >> 7)


def _field(number: int, value: bytes | int) -> bytes:
    """Encode an integer or length-delimited protobuf field."""
    if isinstance(value, int):
        return _varint(number * 8) + _varint(value)
    return _varint(number * 8 + 2) + _varint(len(value)) + value


def _ref(number: int, identifier: int) -> bytes:
    """Encode a reference to another archive object."""
    return _field(number, _field(1, identifier))


def _record(identifier: int, kind: int, data: bytes) -> bytes:
    """Wrap one archive record in a literal Snappy chunk."""
    info = _field(1, kind) + _field(3, len(data))
    header = _field(1, identifier) + _field(2, info)
    raw = _varint(len(header)) + header + data
    block = _varint(len(raw)) + bytes([60 << 2, len(raw) - 1]) + raw
    return b"\0" + len(block).to_bytes(3, "little") + block


def _row(version: int) -> bytes:
    """Encode a shared string, a gap and a decimal with word offsets."""
    cells = struct.pack("<BB6xII", version, 3, 8, 1)
    cells += struct.pack("<BB6xI", 5, 2, 1) + ((6175 << 113) | 125).to_bytes(
        16, "little"
    )
    return (
        _field(1, 1)
        + _field(6, cells)
        + _field(7, struct.pack("<3H", 0, 65535, 4))
        + _field(8, 1)
    )


def _workbook(media: bool = True, version: int = 5) -> bytes:
    """Build two sheets, a sparse table, a cached chart and an image."""
    sheet = _field(1, b"Sales") + _ref(2, 4) + _ref(2, 8) + _ref(2, 9)
    store = _field(3, _field(1, _field(1, 0) + _ref(2, 6))) + _ref(4, 7)
    model = _field(4, store) + _field(6, 2) + _field(7, 3) + _field(8, b"Q1")
    points = _field(1, struct.pack("<Bd", 9, 12.5)) + _field(1, b"")
    cache = _field(1, b"Total") + _field(2, b"A") + _field(2, b"B") + _field(3, points)
    index = (
        _record(1, 1, _ref(1, 2) + _ref(1, 3))
        + _record(2, 2, sheet)
        + _record(3, 2, _field(1, b"Empty"))
        + _record(4, 6000, _ref(2, 5))
        + _record(5, 6001, model)
        + _record(6, 6002, _field(5, _row(version)))
        + _record(7, 6005, _field(3, _field(1, 1) + _field(3, b"Item")))
        + _record(8, 5021, _field(10000, _field(7, cache)))
        + _record(9, 3005, _ref(12, 11))
        + _record(10, 11006, _field(4, _field(1, 11) + _field(4, b"logo.png")))
    )
    stream = io.BytesIO()
    with ZipFile(stream, "w") as package:
        package.writestr("Index/Document.iwa", index)
        if media:
            package.writestr("Data/logo.png", b"image")
    return stream.getvalue()


def test_numbers_document__1() -> None:
    """Preserve sheet order, sparse cells, chart points and embedded media."""
    (book,) = sp.read_bytes(_workbook(), filename="Sales.NUMBERS")
    tc.assertEqual("numbers", book.format)
    tc.assertEqual("application/vnd.apple.numbers", book.source.media_type)
    tc.assertEqual("Sales.NUMBERS", book.source.filename)
    sales, empty = book.units
    tc.assertEqual((1, "sheet", "Sales"), (sales.number, sales.kind, sales.title))
    tc.assertEqual("Sales\nQ1\nItem\t\t12.5", sales.text)
    tc.assertEqual(
        [sp.Table(name="Q1", rows=[[None, None, None], ["Item", None, 12.5]])],
        sales.tables,
    )
    tc.assertEqual(
        [
            {
                "categories": ["A", "B"],
                "series": [{"name": "Total", "values": [12.5, None]}],
            }
        ],
        sales.properties["numbers.charts"],
    )
    (logo,) = sales.images
    tc.assertEqual(
        (1, "logo.png", "image/png", b"image"),
        (logo.number, logo.filename, logo.media_type, logo.data),
    )
    tc.assertEqual(
        sp.ContentUnit(number=2, kind="sheet", title="Empty", text="Empty"), empty
    )


def test_numbers_document__2() -> None:
    path = "sharepoint2text/tests/resources/osx_formats/numbers_sample.numbers"
    doc: ExtractedDocument = next(
        read_numbers(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual("numbers", doc.format)
    tc.assertEqual("application/vnd.apple.numbers", doc.source.media_type)
    tc.assertEqual(3, len(doc.units))


def test_numbers_skip_missing_media() -> None:
    """Route by MIME and skip reading missing image data when requested."""
    data = _workbook(media=False)
    (book,) = sp.read_bytes(
        data, mime_type="application/vnd.apple.numbers", ignore_images=True
    )
    tc.assertEqual([], list(book.iter_images()))
    tc.assertEqual("Sales\nQ1\nItem\t\t12.5\nEmpty", book.full_text)


def test_numbers_invalid_input() -> None:
    """Report invalid packages, broken media and unknown cell versions."""
    for data in (b"", b"bad", _workbook(media=False), _workbook(version=4)):
        with tc.subTest(data=data), tc.assertRaises(sp.ExtractionFailedError) as raised:
            list(sp.read_bytes(data, extension="numbers"))
        tc.assertEqual("Failed to extract Numbers file", str(raised.exception))


def test_numbers_zip_limits() -> None:
    """Honor the caller's archive size limit."""
    limits = sp.ZipBombLimits(max_single_uncompressed_bytes=1)
    with tc.assertRaises(sp.ExtractionZipBombError):
        list(sp.read_bytes(_workbook(), extension="numbers", zip_bomb_limits=limits))


def test_numbers_cell_results() -> None:
    """Distinguish empty cells, errors, dates, booleans, durations and currency."""
    from sharepoint2text.parsing.extractors.osx._numbers_table import _cell

    currency = ((1 << 127) | (6176 << 113) | 42).to_bytes(16, "little")
    for kind, payload, expected in (
        (0, b"", None),
        (5, struct.pack("<d", 86400), "2001-01-02T00:00:00"),
        (6, struct.pack("<d", 0), False),
        (6, struct.pack("<d", 1), True),
        (7, struct.pack("<d", 0.5), 0.5),
        (8, b"", "#ERROR!"),
        (10, currency, -42),
    ):
        with tc.subTest(kind=kind, payload=payload):
            result = _cell(struct.pack("<BB6xI", 5, kind, 0) + payload, 0, {})
            tc.assertIs(type(expected), type(result))
            tc.assertEqual(expected, result)
