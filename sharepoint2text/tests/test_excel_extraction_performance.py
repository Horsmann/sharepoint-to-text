"""Verify sparse Excel rows and targeted OfficeArt record scanning."""

import struct
from collections.abc import Iterator, Sequence
from io import BytesIO
from pathlib import Path
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.worksheet._read_only import ReadOnlyWorksheet

from sharepoint2text import read_bytes, read_file
from sharepoint2text.parsing.extractors.ms_legacy import xls_extractor

tc = TestCase()


def test_formatting_does_not_expand_every_excel_row() -> None:
    """Keep internal gaps and whitespace while reading rows at their actual width."""
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", "Label"])
    sheet.append([0, "  "])
    sheet["C4"] = False
    sheet["XFD5"].number_format = "0.00"
    stream = BytesIO()
    book.save(stream)

    widths: list[int] = []
    iter_rows = ReadOnlyWorksheet.iter_rows

    def observe_rows(
        worksheet: ReadOnlyWorksheet, *, values_only: bool
    ) -> Iterator[Sequence[object]]:
        """Record the widths emitted by openpyxl before extraction trims cells."""
        for row in iter_rows(worksheet, values_only=values_only):
            widths.append(len(row))
            yield row

    with patch.object(ReadOnlyWorksheet, "iter_rows", observe_rows):
        (document,) = read_bytes(stream, extension="xlsx")

    (unit,) = document.units
    tc.assertEqual(
        [
            ["ID", "Label", "Unnamed: 2"],
            [0, "  ", None],
            [None, None, None],
            [None, None, False],
        ],
        unit.tables[0].rows,
    )
    tc.assertEqual(
        "Sheet\nID Label Unnamed: 2\n 0                 \n                   \n              False",
        unit.text,
    )
    tc.assertEqual([2, 2, 0, 3, 16384], widths)


def test_excel_uses_real_cells_when_dimensions_are_stale() -> None:
    """Read values past an understated range and pad short rows just once."""
    book = Workbook()
    book.active.append(["Key", "Value"])
    book.active.append(["x", 1])
    book.active["B3"] = 2
    stream = BytesIO()
    book.save(stream)
    edited = BytesIO()
    with ZipFile(stream) as source, ZipFile(edited, "w") as target:
        for name in source.namelist():
            data = source.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(b'ref="A1:B3"', b'ref="A1:A1"')
            target.writestr(name, data)

    (document,) = read_bytes(edited, extension="xlsx")
    (unit,) = document.units
    tc.assertEqual([["Key", "Value"], ["x", 1], [None, 2]], unit.tables[0].rows)
    tc.assertEqual("Sheet\nKey Value\n  x     1\n        2", unit.text)


def test_image_free_xls_never_unpacks_an_image_record() -> None:
    """Avoid interpreting unrelated workbook data as OfficeArt headers."""
    path = Path(__file__).parent / "resources/legacy_ms/mwe.xls"
    with patch.object(
        xls_extractor, "_RECORD_HEADER", wraps=xls_extractor._RECORD_HEADER
    ) as header:
        (document,) = read_file(path)

    tc.assertEqual([], list(document.iter_images()))
    tc.assertEqual([["colA", "colB"], [1, 2]], document.units[0].tables[0].rows)
    tc.assertEqual(0, header.unpack_from.call_count)


def test_xls_recovers_after_invalid_records_and_skips_embedded_signatures() -> None:
    """Skip truncated headers, invalid lengths and apparent records inside images."""
    header = struct.Struct("<HHI")
    png = 0xF01E
    jpeg = 0xF01D
    single_uid = bytes(17)
    double_uid = bytes(33)
    nested = header.pack(0, jpeg, 20) + single_uid + b"bad"
    payload = b"start" + nested
    data = (
        b"\x1e\xf0"
        + header.pack(0, png, 0)
        + header.pack(0, jpeg, 0xFFFFFFFF)
        + header.pack(0, png, len(single_uid))
        + single_uid
        + header.pack(0, png, len(single_uid) + len(payload))
        + single_uid
        + payload
        + header.pack(0x46B0, jpeg, len(double_uid) + 3)
        + double_uid
        + b"end"
        + b"\x00\x00\x1e\xf0"
    )
    tc.assertEqual(
        [(png, payload), (jpeg, b"end")], list(xls_extractor._iter_blips(data))
    )
