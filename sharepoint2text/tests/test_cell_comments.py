"""Verify cell comments remain separate from workbook values."""

import io
import struct
from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

import pytest
from openpyxl import Workbook
from openpyxl.comments import Comment

import sharepoint2text as sp

tc = TestCase()
RESOURCES = Path(__file__).parent / "resources"


@pytest.mark.parametrize("extension", ["xlsx", "xlsm"])
def test_excel_sheet_comments(extension: str) -> None:
    """Keep authored comments on the owning sheet even for an empty cell."""
    wb = Workbook()
    wb.active.title = "Summary"
    sheet = wb.create_sheet("Sales")
    sheet["A1"] = "Name"
    sheet["A2"] = "Ann"
    sheet["A2"].comment = Comment("Review", "Sam")
    sheet["AB4"].comment = Comment("Missing", "Jo")
    data = io.BytesIO()
    wb.save(data)
    for enabled in (False, True):
        with tc.subTest(enabled=enabled):
            (doc,) = sp.read_bytes(
                data,
                extension=extension,
                extract_annotations=enabled,
                ignore_images=True,
            )
            tc.assertEqual([], doc.units[0].annotations)
            tc.assertEqual(
                [
                    sp.Annotation("comment", "Review", "Sam", "A2"),
                    sp.Annotation("comment", "Missing", "Jo", "AB4"),
                ],
                doc.units[1].annotations,
            )
            tc.assertEqual([["Name"], ["Ann"]], doc.units[1].tables[0].rows)
            suffix = (
                "\n[Comment: A2 (Sam): Review]\n[Comment: AB4 (Jo): Missing]"
                if enabled
                else ""
            )
            tc.assertEqual("Sales\nName\n Ann" + suffix, doc.units[1].text)


def test_open_document_comments_keep_cell_data_clean() -> None:
    """Keep original dates, cell addresses and comments out of table values."""
    path = RESOURCES / "open_office/spreadsheet_ods/sample_spreadsheet.ods"
    (doc,) = sp.read_file(path)
    unit = doc.units[0]
    tc.assertEqual("Widget A", unit.tables[0].rows[1][0])
    tc.assertEqual(["A2", "A8"], [note.target for note in unit.annotations])
    (annotated,) = sp.read_file(path, extract_annotations=True)
    tc.assertEqual(unit.tables, annotated.units[0].tables)
    tc.assertEqual(
        "Sales Data\nProduct\tQ1\tQ2\tQ3\tQ4\tTotal\nWidget A\t1500\t1800\t2100\t2400\t7800"
        "\nWidget B\t800\t950\t1100\t1250\t4100\nWidget C\t2200\t2500\t2800\t3100\t10600"
        "\nWidget D\t450\t520\t600\t680\t2250\nTotal\t4950\t5770\t6600\t7430\t24750"
        "\nNotes: All figures are in USD thousands. Data subject to final audit."
        "\n[Comment: A2 (User): This is our best-selling product line.]"
        "\n[Comment: A8 (User): Remember to update these figures after the quarterly review meeting.]",
        annotated.units[0].text,
    )


def test_legacy_excel_comment_only_sheet() -> None:
    """Read a BIFF4 worksheet with a single NOTE record and no cell values."""
    data = (
        bytes.fromhex("0904 0600 0000 1000 0000 1c00 0b00 0200 1b00 0500")
        + b"Check"
        + bytes.fromhex("0a00 0000")
    )
    (doc,) = sp.read_bytes(data, extension="xls", extract_annotations=True)
    tc.assertEqual(
        [sp.Annotation("comment", "Check", None, "AB3")], list(doc.iter_annotations())
    )
    tc.assertEqual("[Comment: AB3: Check]", doc.full_text)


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
    data = io.BytesIO()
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
