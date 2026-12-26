"""Verify ODS extraction."""

from pathlib import Path
from unittest import TestCase

import sharepoint2text as sp
from sharepoint2text.parsing.exceptions import ExtractionFileEncryptedError
from sharepoint2text.parsing.extractors.open_office.ods_extractor import read_ods
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None

RESOURCES = Path(__file__).parents[2] / "resources"


def test_password_protected__ods() -> None:
    """Verify that encrypted ODS input raises the encryption error."""
    path = "sharepoint2text/tests/resources/open_office/password_protected/ods-password-protected-pw123.ods"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_ods(file_like=read_file_to_file_like(path=path), path=path))


def test_read_open_office__spreadsheet_aoo() -> None:
    """Verify sheet names and cell text in an Apache OpenOffice spreadsheet."""
    path = "sharepoint2text/tests/resources/open_office/apache_oo/aoo_spreadsheet.ods"
    ods: ExtractedDocument = next(
        read_ods(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual("Sheet1\nHey!\nSheet2\nSheet3", ods.full_text)


def test_read_open_office__spreadsheet() -> None:
    """Verify spreadsheet contents and structure."""
    path = "sharepoint2text/tests/resources/open_office/spreadsheet_ods/sample_spreadsheet.ods"
    ods: ExtractedDocument = next(
        read_ods(file_like=read_file_to_file_like(path=path), path=path)
    )

    # File metadata
    tc.assertEqual(".ods", ods.source.extension)
    tc.assertEqual("sample_spreadsheet.ods", ods.source.filename)

    # Document metadata
    tc.assertEqual("ODFPY/1.4.1", ods.metadata.properties["odf.generator"])

    # Sheets
    tc.assertEqual(2, len(ods.units))
    tc.assertEqual(2, len(ods.units))

    # Sheet 1: Sales Data
    tc.assertEqual("Sales Data", ods.units[0].title)
    # Verify data rows exist
    tc.assertEqual(8, len(ods.units[0].tables[0].rows))
    # Verify header row content
    tc.assertIn("Product", ods.units[0].text)
    tc.assertIn("Q1", ods.units[0].text)
    tc.assertIn("Q2", ods.units[0].text)
    tc.assertIn("Q3", ods.units[0].text)
    tc.assertIn("Q4", ods.units[0].text)
    tc.assertIn("Total", ods.units[0].text)
    # Verify product data
    tc.assertIn("Widget A", ods.units[0].text)
    tc.assertIn("Widget B", ods.units[0].text)
    tc.assertIn("Widget C", ods.units[0].text)
    tc.assertIn("Widget D", ods.units[0].text)
    # Verify numeric values (from office:value attribute)
    tc.assertIn("1500", ods.units[0].text)
    tc.assertIn("2200", ods.units[0].text)
    # Annotations on Sales Data sheet - should have 2 annotations
    tc.assertEqual(2, len(ods.units[0].annotations))
    # First annotation: on Widget A cell
    tc.assertEqual("User", ods.units[0].annotations[0].author)
    tc.assertEqual(
        "2025-12-28T12:00:00",
        ods.units[0].annotations[0].properties["ods.date"],
    )
    tc.assertEqual(
        "This is our best-selling product line.", ods.units[0].annotations[0].text
    )
    # Second annotation: on the notes row
    tc.assertEqual("User", ods.units[0].annotations[1].author)
    tc.assertEqual(
        "2025-12-28T14:30:00",
        ods.units[0].annotations[1].properties["ods.date"],
    )
    tc.assertEqual(
        "Remember to update these figures after the quarterly review meeting.",
        ods.units[0].annotations[1].text,
    )
    # No images in this sample
    tc.assertEqual(0, len(ods.units[0].images))

    # Sheet 2: Summary
    tc.assertEqual("Summary", ods.units[1].title)
    tc.assertIn("Metric", ods.units[1].text)
    tc.assertIn("Value", ods.units[1].text)
    tc.assertIn("Total Revenue", ods.units[1].text)
    tc.assertIn("Average per Product", ods.units[1].text)
    # Summary sheet has 1 annotation
    tc.assertEqual(1, len(ods.units[1].annotations))
    tc.assertEqual("User", ods.units[1].annotations[0].author)
    tc.assertEqual(
        "2025-12-28T15:00:00",
        ods.units[1].annotations[0].properties["ods.date"],
    )
    tc.assertEqual(
        "These formulas reference the Sales Data sheet. Update source data to refresh.",
        ods.units[1].annotations[0].text,
    )

    # Iterator yields 2 items (one per sheet)
    tc.assertEqual(2, len(list(ods.units)))
    tc.assertEqual(0, len(list(ods.iter_images())))
    tc.assertEqual(2, len(list(ods.iter_tables())))

    # check length of full text with length of all sheets
    total_length_iteration = sum(len(unit.text) for unit in ods.units)
    # one line break is added
    length_total = len(ods.full_text) - 1
    tc.assertEqual(total_length_iteration, length_total)

    # Full text contains data from both sheets
    full_text = ods.full_text
    tc.assertEqual(
        "Sales Data\n" "Product\tQ1\tQ2\tQ3\tQ4\tTotal\nWidget",
        full_text[:44].strip(),
    )

    #########
    # Units #
    #########
    tc.assertEqual(2, len(list(ods.units)))


def test_read_open_office__spreadsheet_2() -> None:
    """Verifies the treatment of empty rows and columns in a sheet

    We want that the list of rows is easily processable with Pandas or Polars to create
    dataframes. This requires that None/Nulls are not accidentally pruned. The rows must have
    the same number of columns for this to work
    """
    path = "sharepoint2text/tests/resources/open_office/spreadsheet_ods/empty_row_columns.ods"
    ods: ExtractedDocument = next(read_ods(file_like=read_file_to_file_like(path=path)))

    tc.assertEqual(3, len(ods.units))
    expected_rows = [
        [None, "Name", None, "Age"],
        [None, "A", None, 25],
        [None, None, None, None],
        [None, "B", None, 28],
    ]
    tc.assertListEqual(
        expected_rows,
        ods.units[0].tables[0].rows,
    )
    tc.assertListEqual(expected_rows, ods.units[0].tables[0].rows)
    tc.assertEqual(0, len(list(ods.iter_images())))
    tc.assertEqual(3, len(list(ods.iter_tables())))
    tc.assertEqual((4, 4), list(ods.iter_tables())[0].dimensions)

    #########
    # Units #
    #########
    tc.assertEqual(3, len(list(ods.units)))
    units = list(ods.units)
    tc.assertEqual("Sheet1\nName\tAge\nA\t25\nB\t28", units[0].text)
    tc.assertEqual("Sheet1", units[0].title)


def test_open_office__spreadsheet_image_interface() -> None:
    """Verify ODS image content through the canonical image model."""
    path = "sharepoint2text/tests/resources/open_office/spreadsheet_ods/image_extraction.ods"
    ods: ExtractedDocument = next(
        read_ods(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual(3, len(ods.units))
    tc.assertEqual(1, len(ods.units[0].images))
    tc.assertEqual(1, len(list(ods.iter_images())))
    tc.assertEqual(3, len(list(ods.iter_tables())))

    tc.assertEqual(
        None,
        ods.units[0].images[0].caption,
    )
    tc.assertEqual(
        "A description title\nThe description text of the image",
        ods.units[0].images[0].description,
    )


def test_open_office__spreadsheet_image_interface__no_images() -> None:
    """Verify that excluding images leaves canonical ODS image collections empty."""
    path = "sharepoint2text/tests/resources/open_office/spreadsheet_ods/image_extraction.ods"
    ods: ExtractedDocument = next(
        read_ods(
            file_like=read_file_to_file_like(path=path), path=path, ignore_images=True
        )
    )
    tc.assertEqual(0, len(ods.units[0].images))


def test_open_document_comments_keep_cell_data_clean() -> None:
    """Keep original dates, cell addresses and comments out of table values."""
    path = RESOURCES / "open_office/spreadsheet_ods/sample_spreadsheet.ods"
    (doc,) = sp.read_file(path)
    unit = doc.units[0]
    tc.assertEqual("Widget A", unit.tables[0].rows[1][0])
    tc.assertEqual(["A2", "A8"], [note.target for note in unit.annotations])
    (annotated,) = sp.read_file(
        path, options=sp.ExtractionOptions(extract_annotations=True)
    )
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
