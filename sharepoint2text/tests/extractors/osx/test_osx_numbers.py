"""Exercise Numbers routing and extraction using synthetic and real workbooks."""

import io
import struct
from dataclasses import replace
from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

import sharepoint2text as sp
from sharepoint2text.parsing.extractors.osx.numbers import read_numbers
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


_YEARLY_SHEET = sp.ContentUnit(
    number=1,
    kind="sheet",
    title="Blatt 1",
    text=(
        "Blatt 1\nTabelle 1\n"
        "Jahr\t2026-01-01T00:00:00\t2026-02-01T00:00:00\t2026-03-01T00:00:00"
        "\t2026-04-01T00:00:00\t2026-05-01T00:00:00\t2026-06-01T00:00:00"
        "\t2026-07-01T00:00:00\t2026-08-01T00:00:00\t2026-09-01T00:00:00"
        "\t2026-10-01T00:00:00\t2026-11-01T00:00:00\t2026-12-01T00:00:00\n"
        "2020\t1\t2\t3\t4\t5\t6\t7\t8\t9\t10\t11\t12\n"
        "2021\t13\t14\t15\t16\t17\t18\t19\t20\t21\t22\t23\t24\n"
        "2022\t25\t26\t27\t28\t29\t30\t31\t32\t33\t34\t35\t36"
    ),
    tables=[
        sp.Table(
            name="Tabelle 1",
            rows=[
                [
                    "Jahr",
                    "2026-01-01T00:00:00",
                    "2026-02-01T00:00:00",
                    "2026-03-01T00:00:00",
                    "2026-04-01T00:00:00",
                    "2026-05-01T00:00:00",
                    "2026-06-01T00:00:00",
                    "2026-07-01T00:00:00",
                    "2026-08-01T00:00:00",
                    "2026-09-01T00:00:00",
                    "2026-10-01T00:00:00",
                    "2026-11-01T00:00:00",
                    "2026-12-01T00:00:00",
                ],
                [2020, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12],
                [2021, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24],
                [2022, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36],
                *[[None] * 13 for _ in range(16)],
            ],
        )
    ],
    properties={
        "numbers.charts": [
            {
                "categories": [
                    "Januar",
                    "Februar",
                    "März",
                    "April",
                    "Mai",
                    "Juni",
                    "Juli",
                    "August",
                    "September",
                    "Oktober",
                    "November",
                    "Dezember",
                ],
                "series": [
                    {
                        "name": "2020",
                        "values": [float(value) for value in range(1, 13)],
                    },
                    {
                        "name": "2021",
                        "values": [float(value) for value in range(13, 25)],
                    },
                    {
                        "name": "2022",
                        "values": [float(value) for value in range(25, 37)],
                    },
                ],
            }
        ]
    },
)

_SERIES_SHEET = sp.ContentUnit(
    number=2,
    kind="sheet",
    title="Blatt 2",
    text="Blatt 2\nTabelle 1\n\tSerie 1\tSerie 2\n\t10\t11\n\t23\t34\n\t3\t2\n\t2\t4",
    tables=[
        sp.Table(
            name="Tabelle 1",
            rows=[
                [None, "Serie 1", "Serie 2", None, None],
                [None, 10, 11, None, None],
                [None, 23, 34, None, None],
                [None, 3, 2, None, None],
                [None, 2, 4, None, None],
                *[[None] * 5 for _ in range(5)],
            ],
        )
    ],
    properties={
        "numbers.charts": [
            {
                "categories": ["", "", "", ""],
                "series": [
                    {"name": "Serie 1", "values": [10.0, 23.0, 3.0, 2.0]},
                    {"name": "Serie 2", "values": [11.0, 34.0, 2.0, 4.0]},
                ],
            }
        ]
    },
)

_PRICE_SHEET = sp.ContentUnit(
    number=3,
    kind="sheet",
    title="Blatt 3",
    text="Blatt 3\nTabelle 1\n\tPrice\tValue\n\t10\t15\n\t3\n\t4\n\t5",
    tables=[
        sp.Table(
            name="Tabelle 1",
            rows=[
                [None] * 5,
                [None] * 5,
                [None, "Price", "Value", None, None],
                [None, 10, 15, None, None],
                [None, 3, None, None, None],
                [None, 4, None, None, None],
                [None, 5, None, None, None],
                [None] * 5,
                [None] * 5,
                [None] * 5,
            ],
        )
    ],
)


def test_numbers_document__2() -> None:
    """Verify every sheet, table, cached chart and embedded image in the sample."""
    path = "sharepoint2text/tests/resources/osx_formats/numbers_sample.numbers"
    (doc,) = read_numbers(file_like=read_file_to_file_like(path=path), path=path)
    tc.assertEqual("numbers", doc.format)
    tc.assertEqual("application/vnd.apple.numbers", doc.source.media_type)
    tc.assertEqual("numbers_sample.numbers", doc.source.filename)
    tc.assertEqual(".numbers", doc.source.extension)
    tc.assertEqual(str(Path(path).resolve()), doc.source.path)
    tc.assertEqual(str(Path(path).parent.resolve()), doc.source.folder)
    tc.assertIsNone(doc.source.encoding)
    tc.assertEqual(sp.DocumentMetadata(), doc.metadata)
    tc.assertEqual([], doc.attachments)
    tc.assertEqual({}, doc.properties)
    tc.assertEqual([], doc.tables_of_contents)
    tc.assertEqual(3, len(doc.units))
    yearly, series, prices = doc.units
    tc.assertEqual(_YEARLY_SHEET, yearly)
    filename = "Bildschirmfoto 2026-12-26 um 09.31.37-16.png"
    with ZipFile(path) as package:
        image = sp.ImageAsset(
            number=1,
            filename=filename,
            media_type="image/png",
            data=package.read(f"Data/{filename}"),
        )
    tc.assertEqual(replace(_SERIES_SHEET, images=[image]), series)
    tc.assertEqual(_PRICE_SHEET, prices)
    expected_text = f"{_YEARLY_SHEET.text}\n{_SERIES_SHEET.text}\n{_PRICE_SHEET.text}"
    tc.assertEqual(expected_text, doc.full_text)


def test_numbers_skip_missing_media() -> None:
    """Route by MIME and skip reading missing image data when requested."""
    data = _workbook(media=False)
    (book,) = sp.read_bytes(
        data,
        mime_type="application/vnd.apple.numbers",
        options=sp.ExtractionOptions(include_images=False),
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
        list(
            sp.read_bytes(
                _workbook(),
                extension="numbers",
                options=sp.ExtractionOptions(zip_bomb_limits=limits),
            )
        )


def test_numbers_cell_results() -> None:
    """Distinguish empty cells, errors, dates, booleans, durations and currency."""
    from sharepoint2text.parsing.extractors.osx.shared._table import _cell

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
