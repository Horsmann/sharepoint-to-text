"""Verify XLSB extraction."""

import struct
from io import BytesIO
from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

import sharepoint2text as sp
from sharepoint2text.parsing.extractors.ms_modern.xlsx_extractor import read_xlsx
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None

RESOURCES = Path(__file__).parents[2] / "resources"


def test_read_xlsb() -> None:
    """Test that XLSB extraction preserves worksheets, rows, and cell positions."""
    path = "sharepoint2text/tests/resources/modern_ms/excel/excel.xlsb"
    result: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertListEqual(
        ["Sheet1", "Sheet2", "Sheet3"], [sheet.title for sheet in result.units]
    )
    tc.assertEqual(3, len(list(result.iter_tables())))

    sheet = result.units[0]
    tc.assertEqual((11, 52), sheet.tables[0].dimensions)
    tc.assertEqual("Atable", sheet.tables[0].rows[0][0])
    tc.assertEqual("Btable", sheet.tables[0].rows[0][2])
    tc.assertEqual("Zparam", sheet.tables[0].rows[0][18])
    tc.assertEqual(1.01, sheet.tables[0].rows[1][18])
    tc.assertEqual(1.0, sheet.tables[0].rows[2][2])
    tc.assertListEqual([], result.units[1].tables[0].rows)
    tc.assertListEqual([], result.units[2].tables[0].rows)

    full_text = result.full_text
    tc.assertTrue(full_text.startswith("Sheet1\nAtable"))
    tc.assertIn("Sheet2", full_text)
    tc.assertIn("Sheet3", full_text)


def test_binary_excel_comment_relationship() -> None:
    """Read BrtCommentAuthor, BrtBeginComment and BrtCommentText on the second sheet."""
    body = struct.pack("<IIIII", 0, 2, 2, 27, 27) + bytes(16)
    author = struct.pack("<I", 3) + "Sam".encode("utf-16le")
    text = struct.pack("<BI", 0, 5) + "Check".encode("utf-16le")
    records = b"".join(
        struct.pack("<HB", tag, len(payload)) + payload
        for tag, payload in [
            (0x4F8, author),
            (0x4FB, body),
            (0x4FD, text),
            (0x4FC, b""),
        ]
    )
    data = BytesIO()
    rel = (
        b'<Relationship Id="comment" Type="http://schemas.openxmlformats.org/'
        b'officeDocument/2006/relationships/comments" Target="../comments7.bin"/></Relationships>'
    )
    with (
        ZipFile(RESOURCES / "modern_ms/excel/excel.xlsb") as source,
        ZipFile(data, "w") as archive,
    ):
        for path in source.namelist():
            content = source.read(path)
            if path == "xl/worksheets/_rels/sheet2.bin.rels":
                content = content.replace(b"</Relationships>", rel)
            archive.writestr(path, content)
        archive.writestr("xl/comments7.bin", records)
    (doc,) = sp.read_bytes(data, extension="xlsb")
    tc.assertEqual([], doc.units[0].annotations)
    tc.assertEqual(
        [sp.Annotation("comment", "Check", "Sam", "AB3")], doc.units[1].annotations
    )
    tc.assertEqual([], doc.units[2].annotations)
