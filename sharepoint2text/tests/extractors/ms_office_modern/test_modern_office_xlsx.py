"""Verify XLSX and XLSM extraction."""

from collections.abc import Iterator, Sequence
from io import BytesIO
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile

import pytest
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.worksheet._read_only import ReadOnlyWorksheet

import sharepoint2text as sp
from sharepoint2text import read_bytes
from sharepoint2text.parsing.exceptions import ExtractionFileEncryptedError
from sharepoint2text.parsing.extractors.ms_modern.xlsx_extractor import read_xlsx
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None


def test_read_xlsx_1() -> None:
    """Verify the country codes and names workbook."""
    path = (
        "sharepoint2text/tests/resources/modern_ms/excel/Country_Codes_and_Names.xlsx"
    )
    xlsx: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path))
    )

    tc.assertEqual("2006-09-16T00:00:00", xlsx.metadata.created)
    tc.assertEqual("2015-05-06T11:46:24", xlsx.metadata.modified)

    tc.assertEqual(3, len(xlsx.units))
    tc.assertEqual(3, len(list(xlsx.iter_tables())))
    tc.assertListEqual(
        sorted(["Sheet1", "Sheet2", "Sheet3"]),
        sorted(sheet.title or "" for sheet in xlsx.units),
    )
    tc.assertListEqual(
        ["AREA", "CODE", "COUNTRY NAME"], list(xlsx.iter_tables())[0].rows[0]
    )
    tc.assertEqual((52, 3), list(xlsx.iter_tables())[0].dimensions)

    # check raw data and table interface
    # check that the first row in the first sheet is the headline
    tc.assertListEqual(
        ["AREA", "CODE", "COUNTRY NAME"], xlsx.units[0].tables[0].rows[0]
    )
    tc.assertListEqual(
        ["AREA", "CODE", "COUNTRY NAME"], xlsx.units[0].tables[0].rows[0]
    )
    tc.assertListEqual(
        ["European Union (EU)", "EU-28 ", "European Union (28 countries)"],
        xlsx.units[0].tables[0].rows[1],
    )

    tc.assertEqual(3, len(list(xlsx.units)))

    tc.assertEqual("Sheet1\nAREA     CODE", xlsx.full_text[:20])

    tc.assertIsNone(xlsx.source.filename)
    tc.assertIsNone(xlsx.source.extension)
    tc.assertIsNone(xlsx.metadata.title)
    tc.assertIsNone(xlsx.metadata.subject)
    tc.assertIsNone(xlsx.metadata.author)
    tc.assertEqual("2006-09-16T00:00:00", xlsx.metadata.created)
    tc.assertEqual("2015-05-06T11:46:24", xlsx.metadata.modified)
    tc.assertListEqual([], xlsx.metadata.keywords)
    tc.assertIsNone(xlsx.metadata.language)
    tc.assertNotIn("xlsx.revision", xlsx.metadata.properties)
    tc.assertEqual(0, len(list(xlsx.iter_images())))


def test_read_xlsx_2() -> None:
    """Verify the rows of a minimal workbook."""
    path = "sharepoint2text/tests/resources/modern_ms/excel/mwe.xlsx"
    xlsx: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path))
    )
    tc.assertEqual(
        "Blatt 1\nTabelle 1 Unnamed: 1\n     ColA       ColB\n        1          2",
        xlsx.full_text,
    )
    tc.assertListEqual([["ColA", "ColB"], [1, 2]], xlsx.units[0].tables[0].rows)
    tc.assertEqual(0, len(list(xlsx.iter_images())))


def test_read_xlsx_3() -> None:
    """Verifies the treatment of empty rows and columns in a sheet

    We want that the list of rows is easily processable with Pandas or Polars to create
    dataframes. This requires that None/Nulls are not accidentally pruned. The rows must have
    the same number of columns for this to work
    """
    path = "sharepoint2text/tests/resources/modern_ms/excel/empty_row_columns.xlsx"

    xlsx: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path))
    )
    tc.assertListEqual(
        [
            [None, "Name", None, "Age"],
            [None, "A", None, 25],
            [None, None, None, None],
            [None, "B", None, 28],
        ],
        xlsx.units[0].tables[0].rows,
    )
    tc.assertEqual(0, len(list(xlsx.iter_images())))
    tc.assertEqual((4, 4), list(xlsx.iter_tables())[0].dimensions)

    #########
    # Units #
    #########
    units = list(xlsx.units)
    tc.assertEqual(1, len(units))
    tc.assertListEqual(
        [
            [None, "Name", None, "Age"],
            [None, "A", None, 25],
            [None, None, None, None],
            [None, "B", None, 28],
        ],
        units[0].tables[0].rows,
    )
    tc.assertEqual(0, len(units[0].images))
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("sheet", units[0].kind)
    tc.assertEqual("Blatt 1", units[0].title)


def test_read_xlsx_4__image_extraction() -> None:
    """Verify images extracted from an Excel workbook."""
    path = "sharepoint2text/tests/resources/modern_ms/excel/image_in_excel.xlsx"

    xlsx: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path))
    )
    tc.assertEqual("Image Sheet", xlsx.units[0].title)
    tc.assertEqual(1, len(xlsx.units[0].images))

    image = xlsx.units[0].images[0]
    tc.assertEqual(7280, len(image.data or b""))
    tc.assertEqual("Image 1", image.caption)
    tc.assertEqual("Picture", image.description)
    tc.assertEqual(600, image.width)
    tc.assertEqual(300, image.height)

    tc.assertEqual(1, len(list(xlsx.iter_images())))
    extracted_image = list(xlsx.iter_images())[0]
    tc.assertEqual(1, extracted_image.number)
    tc.assertEqual(1, extracted_image.properties["xlsx.sheet_index"])
    tc.assertEqual("image/png", extracted_image.media_type)
    tc.assertEqual(600, extracted_image.width)
    tc.assertEqual(300, extracted_image.height)
    tc.assertAlmostEqual(600 / 300, extracted_image.ratio or 0.0)

    #########
    # Units #
    #########
    units = list(xlsx.units)
    tc.assertEqual(1, len(units))
    tc.assertEqual("image/png", units[0].images[0].media_type)
    tc.assertEqual(7280, len(units[0].images[0].data or b""))
    tc.assertEqual("Image 1", list(units[0].images)[0].caption)
    tc.assertEqual("Picture", list(units[0].images)[0].description)


def test_read_macro_enabled_xlsm() -> None:
    """Test .xlsm (macro-enabled Excel) extraction - same structure as .xlsx."""
    path = "sharepoint2text/tests/resources/modern_ms/excel/sample.xlsm"
    result: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path), path=path)
    )
    # Verify it extracts as ExtractedDocument (same as .xlsx)
    tc.assertIsInstance(result, ExtractedDocument)
    tc.assertTrue(len(result.units) > 0)


def test_read_xlsx__image_flag() -> None:
    """Verify that the image flag controls worksheet image extraction."""
    path = "sharepoint2text/tests/resources/modern_ms/excel/excel_images.xlsx"
    result: ExtractedDocument = next(
        read_xlsx(
            file_like=read_file_to_file_like(path=path), path=path, ignore_images=False
        ),
    )
    tc.assertEqual(1, len(result.units[0].images))

    result: ExtractedDocument = next(
        read_xlsx(
            file_like=read_file_to_file_like(path=path), path=path, ignore_images=True
        ),
    )
    tc.assertEqual(0, len(result.units[0].images))


def test_password_protected__xlsx() -> None:
    """Verify that encrypted XLSX input raises the encryption error."""
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/xslx-password-protected-pw123.xlsx"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_xlsx(file_like=read_file_to_file_like(path=path), path=path))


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
    data = BytesIO()
    wb.save(data)
    for enabled in (False, True):
        with tc.subTest(enabled=enabled):
            (doc,) = sp.read_bytes(
                data,
                extension=extension,
                options=sp.ExtractionOptions(
                    annotations_in_text=enabled, include_images=False
                ),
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
